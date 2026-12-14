#!/usr/bin/env python3
"""
YMM4 MCP Server
YMM4(ゆっくりMovieMaker4)をMCP経由でClaudeから操作するサーバー

必要なもの:
  1. YMM4にMcpPluginをインストールして起動
  2. このサーバーをClaudeのMCP設定に追加

使い方 (claude_desktop_config.json):
  {
    "mcpServers": {
      "ymm4": {
        "command": "python",
        "args": ["C:/path/to/mcp-server/server.py"]
      }
    }
  }
"""

import asyncio
import asset_qa
import script_guard
import hashlib
import json
import math
import os
import ntpath
import re
import struct
import sys
from datetime import datetime
from typing import Any, Callable
from urllib.parse import quote
import httpx
from ymm4_connection import connection_settings, advanced_enabled
from editing import MAX_FRAME, integer, plan_script, validate_timeline, evaluate_qa_gate, combine_qa_reports, finite_number
from item_verification import read_item_inventory, valid_item_id, validate_expected_items, verify_items
from ripple_planning import plan_ripple_delete
from ripple_verification import snapshot_timeline_id, verify_ripple_result
from ripple_evidence import (RippleEvidenceStore, check_captured_video_settings,
                             project_identity, snapshot_project_error)
from jobs import job_id_ok, is_absolute_media_path, validate_export_request, validate_project_path
import editing
import editplan
import ducking
import scenes
import scene_media
import scene_qa
import quality_guard
import visual_qa
import decoded_media_qa
from mcp.server import Server
from mcp.server.stdio import stdio_server
from mcp.types import (
    Tool,
    TextContent,
    ImageContent,
    CallToolResult,
    ListToolsResult,
)

# Gemini 動画解析モジュール(同フォルダ)
try:
    import gemini_video
except Exception:
    # server.py が別CWDから起動された場合に備えてパスを通す
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import gemini_video  # type: ignore

# YMM4プラグインのHTTP API URL
YMM4_API_BASE = "http://127.0.0.1:8765/api"

from mcp_skills import register_skills

app = Server("ymm4-mcp")
register_skills(app)
_ripple_evidence = RippleEvidenceStore()

# ============================================================
# HTTPクライアント
# ============================================================

HTTP_TIMEOUT_SECONDS = 10.0
PREVIEW_OVERHEAD_SECONDS = 15.0
_http_client: httpx.AsyncClient | None = None


def _get_http_client() -> httpx.AsyncClient:
    """同じイベントループ上でHTTP接続プールを再利用する。"""
    global _http_client
    if _http_client is None or _http_client.is_closed:
        _http_client = httpx.AsyncClient(timeout=HTTP_TIMEOUT_SECONDS, trust_env=False)
    return _http_client


async def close_http_client() -> None:
    """MCPサーバー終了時（別イベントループで再利用する前も）に接続を解放する。"""
    global _http_client
    client, _http_client = _http_client, None
    if client is not None:
        await client.aclose()


async def ymm4_get(path: str) -> dict:
    """YMM4 API GETリクエスト"""
    base, headers = connection_settings()
    res = await _get_http_client().get(f"{base}{path}", headers=headers)
    res.raise_for_status()
    return res.json()


async def ymm4_post(
    path: str, body: dict | None = None, *, timeout: float = HTTP_TIMEOUT_SECONDS
) -> dict:
    """応答待ち時間だけをリクエスト単位で変更し、接続待ちは10秒に保つ。"""
    base, headers = connection_settings()
    res = await _get_http_client().post(
        f"{base}{path}", headers=headers,
        json=body if body is not None else {},
        timeout=httpx.Timeout(HTTP_TIMEOUT_SECONDS, read=timeout),
    )
    res.raise_for_status()
    return res.json()


def _preview_timeout(duration_ms: int, minimum_ms: int) -> float:
    """C#側の録音時間クランプに合わせ、シーク・画像処理用の余裕を加える。"""
    if isinstance(duration_ms, bool) or not isinstance(duration_ms, int):
        raise ValueError("duration_ms は整数で指定してください")
    effective_ms = max(minimum_ms, min(duration_ms, 30000))
    return effective_ms / 1000.0 + PREVIEW_OVERHEAD_SECONDS

# ============================================================
# ツール定義
# ============================================================

TOOLS = [
    Tool(
        name="ymm4_interact",
        description=(
            "validate=タイムライン整合性・期待する配置の検証。verify_items=安定IDで編集後の個別フィールドを読取検証。qa_gate=修正ループの合格・継続・停止判定。add_scriptはdry_runで実行前に確認できます。"
            "plan_edit/apply_edit/reconcile_editで完成状態のEditPlanを差分適用できます。"
            "シーン失敗時は追加分だけrollbackし、完了済みシーンは残します。"
            "YMM4を操作・情報取得するための単一ツール。制作前にymm4://skills/{jikkyou,kaisetsu,chaban,story}の該当リソースを読んでください。"
            "action='get_info'(status/project/items/scenes/media/assets/missing_assets/characters/capabilities/effects_list/effect_metadata/selection/commands/effects/keyframes/jobs/job/edit_state/checkpoints/decoded_export_qa), "
            "'control'(play/stop/save/open/save_as/export/cancel_job/resume_job/checkpoint/rollback/undo/redo/split/align), "
            "'add_item'(video/audio/image/text/voice/tachie/face), "
            "'edit_item'(face_param/property/effect/delete/duration/move/select/resolve_overlaps/shift/keyframe), "
            "'add_script'(複数セリフ一括追加・実音声長で重なり自動回避), "
            "'plan_edit'(宣言的編集のdry-run), 'apply_edit'(差分適用・シーン単位rollback), 'reconcile_edit'(不足分だけ再実行), "
            "'visual_qa'(プレビューの黒画面・静止候補をサンプリング), 'plan_ripple_delete'(読み取り専用カット事前計画), 'verify_ripple_delete'(編集前後の全アイテム整合性検証・読み取り専用), "
            "'create_from_template'(テンプレートを開いて別名保存), 'duck_bgm'(Voice区間のBGM音量制御), "
            "'set_expression'(表情名からFacePathへ安全に変換)、'jump_tachie'/'shake_tachie'(立ち絵のリアクション)を指定する。"
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "action": {
                    "type": "string",
                    "enum": ["get_info", "control", "add_item", "edit_item", "add_script", "validate", "verify_items", "plan_ripple_delete", "verify_ripple_delete", "qa_gate",
                             "plan_edit", "apply_edit", "reconcile_edit", "visual_qa", "create_from_template", "duck_bgm", "set_expression", "jump_tachie", "shake_tachie"],
                    "description": "実行するアクションの種類"
                },
                "sub_action": {
                    "type": "string",
                    "description": (
                        "情報取得(status,project,items,scenes,media,assets,characters,capabilities,effects_list,effect_metadata,selection,commands,effects,keyframes,jobs,job,edit_state,checkpoints)、"
                        "操作(play,stop,save,open,save_as,export,cancel_job,resume_job,checkpoint,rollback,undo,redo,split,align)、"
                        "アイテム追加(video,audio,image,text,voice,tachie,face)、"
                        "編集(face_param,property,effect,delete,duration,move,select,resolve_overlaps,shift,keyframe)のいずれか"
                    )
                },
                "dry_run": {"type": "boolean", "description": "add_script/apply_edit/create_from_template/duck_bgm/set_expression: 検証と予定のみ。duck_bgm/set_expressionの既定はtrue"},
                "check_characters": {"type": "boolean", "description": "add_script dry_run: YMM4の登録キャラ名との一致を読み取り検査する"},
                "append_after_existing": {"type": "boolean", "description": "add_script: 使用するレイヤーの既存アイテム末尾より後にセリフを配置する"},
                "use_project_fps": {"type": "boolean", "description": "add_script: YMM4プロジェクトから検出したFPSで仮尺を算出する。取得不能時は停止"},
                "bgm_item_id": {"type": "string", "description": "duck_bgm: 対象のAudioItemのitem_id"},
                "voice_item_ids": {"type": "array", "minItems": 1, "maxItems": 500,
                                   "items": {"type": "string"}, "description": "duck_bgm: 対象VoiceItemのIDを限定。未指定ならすべてのVoiceItem"},
                "expression": {"type": "string", "description": "set_expression: expression_map 内の表情名"},
                "expression_map": {"type": "object", "description": "set_expression: 表情名からYMM4のFacePathへの明示的な対応表"},
                "duration_frames": {"type": "integer", "minimum": 2, "maximum": 120, "description": "jump_tachie: ジャンプの長さ"},
                "jump_height": {"type": "number", "exclusiveMinimum": 0, "maximum": 500, "description": "jump_tachie: Y座標の上方向の移動量"},
                "shake_distance": {"type": "number", "exclusiveMinimum": 0, "maximum": 500, "description": "shake_tachie: X座標の左右移動量"},
                "voice_item_id": {"type": "string", "description": "jump_tachie/shake_tachie: 発話アイテムの開始を at=0 とする安定ID"},
                "duck_ratio": {"type": "number", "exclusiveMinimum": 0, "exclusiveMaximum": 1, "description": "duck_bgm: 元のVolumeに対する発話中の倍率。既定0.3"},
                "expected_base_volume": {"type": "number", "exclusiveMinimum": 0, "description": "duck_bgm: プレビューのbase_volume。適用時に異なれば編集前に停止"},
                "attack_frames": {"type": "integer", "minimum": 1, "maximum": 300, "description": "duck_bgm: 発話前の音量変化フレーム。既定5"},
                "release_frames": {"type": "integer", "minimum": 1, "maximum": 300, "description": "duck_bgm: 発話後の復帰フレーム。既定10"},
                "template_path": {"type": "string", "description": "create_from_template: YMM4側で開ける既存の .ymmp 絶対パス"},
                "plan": {"type": "object", "description": "plan_edit/apply_edit/reconcile_edit: 完成状態のEditPlan（scenesとitems）"},
                "expected_plan_hash": {"type": "string", "pattern": "^[0-9a-f]{64}$", "description": "apply_edit/reconcile_edit/duck_bgm: プレビューで返したplan_hash。異なる場合は編集前に停止"},
                "expected_snapshot_hash": {"type": "string", "pattern": "^[0-9a-f]{64}$", "description": "apply_edit/reconcile_edit/add_script/duck_bgm: 確認済みタイムラインハッシュ。不一致なら編集前に停止"},
                "atomic_scenes": {"type": "boolean", "description": "apply_edit: シーン途中の失敗でそのシーンの追加分を削除する。既定true"},
                "check_project_settings": {"type": "boolean", "description": "plan_edit/apply_edit: 計画のFPS・解像度が現在のYMM4プロジェクトと一致することを確認する"},
                "checkpoint_id": {"type": "string", "description": "get_info/checkpoints と control/rollback の対象"},
                "reason": {"type": "string", "description": "control/checkpoint: 操作ログに残す理由"},
                "backup": {"type": "boolean", "description": "control/checkpoint: 保存済み.ymmpがあればコピーする"},
                "restore_backup": {"type": "boolean", "description": "control/rollback: 保存済みのバックアップを別プロジェクトとして開く"},
                "confirm_restore_backup": {"type": "boolean", "description": "control/rollback: バックアップを開くことへの明示的な確認。restore_backup=true の場合は必須"},
                "expected": {"type": "array", "maxItems": 1000, "items": {"type": "object"}, "description": "validate: 配置期待値。verify_items: 必須item_idと検証対象revision/frame/layer/length/type/textを1つ以上指定（読み取り専用）"},
                "before_snapshot": {"type": "object", "description": "verify_ripple_delete: 旧方式。呼び出し側提供の編集前スナップショット（真正性は保証されない）"},
                "capture_evidence": {"type": "boolean", "description": "plan_ripple_delete: trueなら検証済みホストスナップショットをサーバー内に10分保存しplan_idを返す（読み取り専用）"},
                "plan_id": {"type": "string", "maxLength": 128, "description": "verify_ripple_delete: capture_evidenceで取得したplan_id。編集前証拠はサーバー内の原本を使用"},
                "expected_revisions": {"type": "object", "additionalProperties": {"type": "string"}, "description": "plan_ripple_delete: 影響する各item_idの現在revisionを必ず指定。変更は実行しない"},
                "duration": {"type": "integer", "minimum": 1, "description": "validate: プロジェクトの上限フレーム（省略可）"},
                "include_gaps": {"type": "boolean", "default": True, "description": "validate: 同一レイヤー内のアイテム間の空白を警告する"},
                "subtitle_layers": {"type": "array", "minItems": 1, "maxItems": 128,
                                    "items": {"type": "integer", "minimum": 0},
                                    "description": "validate: 指定レイヤーのTextItemを字幕として扱い、各VoiceItemとの時間・本文一致を検査（省略時は検査しない）"},
                "scene_ranges": {"type": "array", "minItems": 1, "maxItems": 200,
                                 "items": {"type": "object", "required": ["id", "start_frame", "end_frame"],
                                           "additionalProperties": False,
                                           "properties": {"id": {"type": "string"},
                                                          "start_frame": {"type": "integer", "minimum": 0},
                                                          "end_frame": {"type": "integer", "minimum": 1}}},
                                 "description": "get_info/scenes または visual_qa: 非重複のシーン範囲"},
                "scene_id": {"type": "string", "description": "visual_qa: scene_ranges 内の検査対象ID"},
                "qa_history": {"type": "array", "maxItems": 20, "items": {"type": "object"},
                               "description": "qa_gate: 同じ検査条件で得た過去のvalidate結果。古い順"},
                "scene_check": {"type": "object", "description": "qa_gate: scene_rangesとrequire_visual/require_audio、max_visual_gap_frames/max_audio_gap_framesでシーン内の素材配置の空白を検査"},
                "subtitle_timing_tolerance_frames": {"type": "integer", "minimum": 0, "description": "validate/qa_gate: 字幕が発話区間を覆わない空白の許容フレーム数。既定0"},
                "visual_check": {"type": "object", "description": "qa_gate: visual_qa の設定（end_frame必須）。指定時に現在のプレビューを検査"},
                "audio_check": {"type": "object", "description": "qa_gate: get_info/audio_qa の設定（path必須）。指定時に現在のWAVを検査"},
                "export_check": {"type": "object", "description": "qa_gate: get_info/export_qa の設定（MP4 path必須）。完成動画の尺・FPS・解像度・音声トラックを検査"},
                "decoded_export_check": {"type": "object", "description": "qa_gate: FFmpegによる完成動画の冒頭・末尾サンプル検証、full_decode=trueなら全尺デコード（Python MCP側のパスが必要）"},
                "assets_check": {"type": "object", "description": "qa_gate: {} でタイムライン素材の欠落・参照先不明を検査"},
                "max_repairs": {"type": "integer", "minimum": 0, "maximum": 20, "description": "qa_gate: 最大修正回数。既定3"},
                "repeat_limit": {"type": "integer", "minimum": 2, "maximum": 10, "description": "qa_gate: 同じ問題群が連続したら停止。既定2"},
                "elapsed_seconds": {"type": "number", "minimum": 0, "description": "qa_gate: 呼び出し側で計測した修正ループ経過秒数"},
                "max_seconds": {"type": "number", "exclusiveMinimum": 0, "description": "qa_gate: 経過時間の上限（省略時は無制限）"},
                "api_calls": {"type": "integer", "minimum": 0, "description": "qa_gate: 呼び出し側で数えたAPI回数"},
                "max_api_calls": {"type": "integer", "minimum": 1, "description": "qa_gate: API回数の上限（省略時は無制限）"},
                "min_silence_seconds": {"type": "number", "minimum": 0.1, "maximum": 60, "description": "get_info/audio_qa: 無音とみなす最短秒数。既定2"},
                "end_frame": {"type": "integer", "minimum": 0, "description": "visual_qa: 検査の終了フレーム（含む、必須）"},
                "step_frames": {"type": "integer", "minimum": 1, "description": "visual_qa: サンプリング間隔。既定30、最大40枚"},
                "min_static_frames": {"type": "integer", "minimum": 1, "description": "visual_qa: 静止候補の最短観測区間。既定60フレーム"},
                "black_as_error": {"type": "boolean", "description": "visual_qa: 黒画面候補をerrorにする。既定false"},
                "white_as_error": {"type": "boolean", "description": "visual_qa: 白画面候補をerrorにする。既定false"},
                "path": {"type": "string", "description": "get_info/media/audio_qa/export_qa、video/audio/imageの素材、export/open/save_as、またはcreate_from_templateの保存先絶対パス"},
                "directory": {"type": "string", "description": "get_info/assets: YMM4 がアクセスできる素材フォルダの絶対パス"},
                "query": {"type": "string", "description": "get_info/assets: ファイル名の部分一致検索"},
                "recursive": {"type": "boolean", "description": "get_info/assets: サブフォルダを走査する"},
                "hash": {"type": "boolean", "description": "get_info/assets: 64 MiB 以下の素材の SHA-256 と重複候補を取得"},
                "max_results": {"type": "integer", "minimum": 1, "maximum": 500, "description": "get_info/assets: 返却件数。既定100"},
                "output_path": {"type": "string", "description": "export: 書き出し先の絶対パス（pathの別名）"},
                "expected_duration_seconds": {"type": "number", "exclusiveMinimum": 0, "description": "get_info/export_qa/decoded_export_qa: 期待する動画の長さ"},
                "duration_tolerance_seconds": {"type": "number", "minimum": 0, "maximum": 60, "description": "get_info/export_qa/decoded_export_qa: 尺の許容誤差。既定1秒"},
                "expected_width": {"type": "integer", "minimum": 1, "maximum": 16384, "description": "get_info/export_qa/decoded_export_qa: 期待する出力幅"},
                "expected_height": {"type": "integer", "minimum": 1, "maximum": 16384, "description": "get_info/export_qa/decoded_export_qa: 期待する出力高さ"},
                "expected_fps": {"type": "number", "exclusiveMinimum": 0, "maximum": 240, "description": "get_info/export_qa/decoded_export_qa: 期待する平均FPS"},
                "expected_audio_sample_rate": {"type": "integer", "minimum": 8000, "maximum": 384000, "description": "get_info/export_qa/decoded_export_qa: 期待する音声サンプルレート (Hz)"},
                "expected_audio_channels": {"type": "integer", "minimum": 1, "maximum": 8, "description": "get_info/export_qa/decoded_export_qa: 期待する音声チャンネル数"},
                "expected_video_streams": {"type": "integer", "minimum": 1, "maximum": 16, "description": "decoded_export_qa: 期待する映像ストリーム数（カバー画像を除く）"},
                "expected_audio_streams": {"type": "integer", "minimum": 0, "maximum": 16, "description": "decoded_export_qa: 期待する音声ストリーム数（0の場合require_audio=false）"},
                "fps_tolerance": {"type": "number", "minimum": 0, "maximum": 10, "description": "get_info/export_qa/decoded_export_qa: 平均FPSの許容誤差。既定0.1"},
                "require_audio": {"type": "boolean", "description": "get_info/export_qa/decoded_export_qa: 音声トラックを必須とする"},
                "sample_seconds": {"type": "integer", "minimum": 1, "maximum": 15, "description": "decoded_export_qa: 冒頭・末尾のデコード秒数。既定8秒"},
                "full_decode": {"type": "boolean", "description": "decoded_export_qa: 全尺デコード（最大15分の検証予算）。既定false"},
                "full_signal_scan": {"type": "boolean", "description": "decoded_export_qa: full_decode=true時、全尺で黒画面・フリーズ・無音を検出。既定false（サンプル区間のみ）"},
                "require_tracks_to_end": {"type": "boolean", "description": "decoded_export_qa: 全映像・音声トラックが動画末尾まで続くことを必須とする。既定false（短いBGM等は警告のみ）"},
                "expected_video_codec": {"type": "string", "pattern": "^[a-z0-9_]{1,32}$", "description": "decoded_export_qa: 全映像トラックに期待するFFmpegコーデック名（例h264）"},
                "expected_audio_codec": {"type": "string", "pattern": "^[a-z0-9_]{1,32}$", "description": "decoded_export_qa: 全音声トラックに期待するFFmpegコーデック名（例aac）"},
                "max_black_seconds": {"type": "number", "minimum": 0, "maximum": 900, "description": "decoded_export_qa: 観測された黒画面区間の最大許容秒数"},
                "max_silence_seconds": {"type": "number", "minimum": 0, "maximum": 900, "description": "decoded_export_qa: 観測された無音区間の最大許容秒数"},
                "max_freeze_seconds": {"type": "number", "minimum": 0, "maximum": 900, "description": "decoded_export_qa: 観測された静止区間の最大許容秒数"},
                "require_audio_peak_metrics": {"type": "boolean", "description": "decoded_export_qa: 各音声サンプルに有効なastatsピーク測定を要求する"},
                "expected_video_frames": {"type": "integer", "minimum": 1, "maximum": 1000000000, "description": "decoded_export_qa: 各映像トラックの期待フレーム数"},
                "min_audio_peak_dbfs": {"type": "number", "minimum": -120, "maximum": 12, "description": "decoded_export_qa: 音声サンプルのピーク下限(dBFS)"},
                "max_audio_peak_dbfs": {"type": "number", "minimum": -120, "maximum": 12, "description": "decoded_export_qa: 音声のサンプルピーク上限(dBFS)。full_signal_scan=trueなら全尺を計測"},
                "max_stereo_imbalance_db": {"type": "number", "minimum": 0, "maximum": 120, "description": "decoded_export_qa: ステレオ左右ピーク差の上限(dB)。full_signal_scan=trueなら全尺の左右最大ピークも比較"},
                "min_integrated_lufs": {"type": "number", "minimum": -70, "maximum": 10, "description": "decoded_export_qa: 全音声トラックの統合ラウドネス下限(LUFS)。full_decode必須"},
                "max_integrated_lufs": {"type": "number", "minimum": -70, "maximum": 10, "description": "decoded_export_qa: 全音声トラックの統合ラウドネス上限(LUFS)。full_decode必須"},
                "max_true_peak_dbtp": {"type": "number", "minimum": -60, "maximum": 12, "description": "decoded_export_qa: 全音声トラックのTrue Peak上限(dBTP)。full_decode必須"},
                "format": {"type": "string", "enum": ["mp4", "wav", "avi", "mov", "mkv", "webm"], "description": "export: 出力形式。省略時は拡張子"},
                "overwrite": {"type": "boolean", "description": "export/save_as: 既存ファイルを上書きする"},
                "force": {"type": "boolean", "description": "open: 未保存変更または保存状態不明でもプロジェクトを開く"},
                "timeout_seconds": {"type": "integer", "minimum": 1, "maximum": 7200, "description": "export: 完了待ちの上限秒"},
                "idempotency_key": {"type": "string", "description": "export/apply_edit: 同じキーの再送は既存ジョブまたは既存適用を返す"},
                "job_id": {"type": "string", "description": "get_info/job と cancel_job/resume_job の対象"},
                "from_frame": {"type": "integer", "minimum": 0, "maximum": 2147483647, "description": "shift: このフレーム以降を対象"},
                "delta": {"type": "integer", "minimum": -2147483647, "maximum": 2147483647, "description": "shift: 加算するフレーム数(負で前詰め)。移動後の配置が範囲外なら全件拒否"},
                "gap": {"type": "integer", "minimum": 0, "maximum": 2147483647, "description": "resolve_overlaps: アイテム間の最小すき間フレーム"},
                "filename": {"type": "string", "minLength": 1, "description": "move: 対象アイテムのファイル名(部分一致、空白のみ不可)"},
                "clear": {"type": "boolean", "description": "select: trueで全選択解除"},
                "text": {"type": "string", "description": "表示または発話テキスト"},
                "character": {"type": "string", "description": "キャラクター名"},
                "frame": {"type": "integer", "minimum": -1, "maximum": 2147483647, "description": "通常は0以上。edit_item/deleteの-1だけ省略指定として許可"},
                "layer": {"type": "integer", "minimum": -1, "maximum": 2147483647, "description": "通常は0以上。edit_item/deleteの-1だけ省略指定として許可"},
                "length": {"type": "integer", "minimum": 1, "maximum": 2147483647},
                "item_id": {"type": "string", "description": "items/add_itemで返された安定ID。property/delete/select/keyframeではframe+layerより優先"},
                "expected_revision": {"type": "string", "description": "property/delete/keyframe時の楽観ロック。最新itemsのrevisionと不一致なら変更しない"},
                "expected_timeline_id": {"type": "string", "pattern": "^timeline:[0-9a-f]{32}$", "description": "set_expression/jump_tachie/shake_tachie: プレビューで確認したtimeline_id。不一致なら編集しない"},
                "prop": {"type": "string", "description": "property/keyframe: X, Y, Opacity, Zoom などのプロパティ名"},
                "value": {"description": "propertyでは文字列。keyframeでは数値"},
                "at": {"type": "integer", "minimum": 0, "description": "keyframe: アイテム開始からの相対フレーム"},
                "keyframe_action": {"type": "string", "enum": ["set", "remove", "clear"], "description": "keyframe: set=打刻, remove=1点削除, clear=全削除"},
                "effect": {"type": "string"},
                "name": {"type": "string", "description": "effect_metadata: effects_list の name または fullName"},
                "params": {"type": "object"},
                "frames": {"type": "integer", "minimum": 1, "maximum": 2147483647},
                "layers": {"type": "array", "maxItems": 1000, "items": {"type": "integer", "minimum": 0, "maximum": 2147483647}},
                "lines": {
                    "type": "array",
                    "items": {"type": "object", "properties": {"character": {"type": "string"}, "text": {"type": "string"}, "layer": {"type": "integer"}}}
                },
                "fps": {"type": "integer", "default": 30},
                "chars_per_sec": {"type": "number", "default": 5},
                "start_frame": {"type": "integer", "default": 0, "description": "add_script/visual_qa: 開始フレーム"}
            },
            "required": ["action"]
        }
    ),
    Tool(
        name="ymm4_preview",
        description="YMM4のプレビュー映像・音声を認識するツール。capture=現在フレームを画像取得、seek_capture=指定フレームに移動して画像取得、position=再生位置取得、record=システム音声録音(ループバック)",
        inputSchema={
            "type": "object",
            "properties": {
                "action": {
                    "type": "string",
                    "enum": ["capture", "seek_capture", "position", "record", "watch"],
                    "description": "capture:現在画像取得 / seek_capture:フレーム移動+画像 / position:再生位置 / record:音声録音 / watch:映像+音声同時取得"
                },
                "frame": {"type": "integer", "description": "seek_capture/watchで移動するフレーム番号"},
                "duration_ms": {"type": "integer", "description": "record/watchで録音する時間(ms)、デフォルト3000/5000"},
                "capture_interval_ms": {"type": "integer", "description": "watchでフレームをキャプチャする間隔(ms)、デフォルト1000"},
                "element": {"type": "string", "description": "キャプチャ対象のWPF要素名(省略可)"}
            },
            "required": ["action"]
        }
    ),
    Tool(
        name="ymm4_advanced",
        description=(
            "【YMM4全機能アクセス】個別ツールで未対応のYMM4内部機能に、リフレクション経由で直接アクセスする上級ツール。"
            "YMM4内部の任意のViewModel/Model/Projectのプロパティ取得・設定、任意メソッド呼び出し、任意コマンド実行、"
            "オブジェクト構造の調査(inspect)ができる。"
            "\n\naction一覧:\n"
            "- inspect: 対象オブジェクトのプロパティ・メソッド・コマンド一覧を取得（まず構造を調べる時に使う）\n"
            "- get: 任意プロパティ/フィールドの現在値を取得（path指定で深掘り可: 'ActiveTimeline.Items[0].Item.Length'）\n"
            "- set: 任意プロパティ/フィールドに値を設定\n"
            "- invoke: 任意メソッドを引数付きで呼び出す（戻り値がTaskなら自動await）\n"
            "- command: 任意のICommandを実行（UndoCommand等UIメニュー限定機能を直接トリガー）\n"
            "- list_commands: 利用可能な全コマンドと現在実行可能かを一覧\n"
            "\ntarget一覧: 'Main'(MainViewModel) / 'ActiveTimeline' / 'Player' / 'Project'。"
            "pathで 'A.B[2].C' のようにドット・インデックスで深掘りできる。ReactivePropertyの.Valueは自動展開される。"
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "action": {
                    "type": "string",
                    "enum": ["inspect", "get", "set", "invoke", "command", "list_commands"],
                    "description": "inspect:構造調査 / get:値取得 / set:値設定 / invoke:メソッド呼出 / command:コマンド実行 / list_commands:コマンド一覧"
                },
                "target": {
                    "type": "string",
                    "description": "対象オブジェクト: Main / ActiveTimeline / Player / Project（省略時Main）。任意のプロパティ名も可。"
                },
                "path": {
                    "type": "string",
                    "description": "get/set/inspectでの深掘りパス。例: 'Items[0].Item.Length' や 'Project.Name'（省略可）"
                },
                "name": {"type": "string", "description": "command/list_commandsでのコマンド名（例: UndoCommand）"},
                "method": {"type": "string", "description": "invokeで呼び出すメソッド名"},
                "args": {"type": "array", "description": "invokeのメソッド引数（順序通り）", "items": {}},
                "param": {"description": "commandの実行パラメータ（省略可）"},
                "value": {"description": "setで設定する値"}
            },
            "required": ["action"]
        }
    ),
    Tool(
        name="ymm4_analyze_video",
        description=(
            "【Gemini動画解析】動画を時系列で精密に解析し、何が起きているか(シーン変化/キャラ登場/効果音/"
            "テロップ/動き等)をタイムスタンプ付きで検出する。検出したいイベントは event_instruction で自由にカスタマイズ可能"
            "(未指定なら全イベントを検出)。\n\n"
            "2つのモードがある:\n"
            "- source='preview': YMM4プレビューの指定フレーム区間を連番画像+音声として書き出し、Geminiで解析する。"
            "タイムラインに配置済みの素材の内容を解析したい時に使う。start_frame/end_frame/step_frames を指定。\n"
            "- source='file': 取り込み前の元動画ファイル(mp4等)をGeminiに直接渡して解析する。video_path を指定。\n\n"
            "結果のイベントには time_sec(動画先頭からの秒) と、それを変換した frame(YMM4フレーム番号) が含まれるため、"
            "そのまま add_script のセリフ配置やイベント同期に使える。\n"
            "※ 環境変数 GEMINI_API_KEY が必要。"
        ),
        inputSchema={
            "type": "object",
            "properties": {
                "source": {
                    "type": "string",
                    "enum": ["preview", "file"],
                    "description": "preview:YMM4プレビュー区間を解析 / file:元動画ファイルを解析"
                },
                "event_instruction": {
                    "type": "string",
                    "description": "検出したいイベントの指示(日本語可)。例:'効果音とキャラの登場だけ検出して'。省略時は全イベント検出。"
                },
                "video_path": {"type": "string", "description": "source='file'時: 解析する動画ファイルの絶対パス"},
                "start_frame": {"type": "integer", "description": "source='preview'時: 解析開始フレーム(既定0)"},
                "end_frame": {"type": "integer", "description": "source='preview'時: 解析終了フレーム"},
                "step_frames": {"type": "integer", "description": "source='preview'時: 何フレームおきにキャプチャするか(既定3。細かくするほど精密だが遅い)"},
                "record_audio": {"type": "boolean", "description": "source='preview'時: 区間音声も録音して音響イベント解析に使うか(既定true)"},
                "base_frame": {"type": "integer", "description": "file解析時に time_sec→frame 変換の基準にする開始フレーム(既定0)。検出結果をこのフレーム以降に配置したい時に使う。"},
                "fps": {"type": "integer", "description": "file解析時のFPS(省略時はYMM4から取得、取得不可なら30)"},
                "model": {"type": "string", "description": "使用するGeminiモデル(既定 gemini-2.5-flash。高精度には gemini-2.5-pro)"}
            },
            "required": ["source"]
        }
    )
]

# ============================================================
# ハンドラー
# ============================================================

@app.list_tools()
async def list_tools() -> ListToolsResult:
    return ListToolsResult(tools=[tool for tool in TOOLS if tool.name != "ymm4_advanced" or advanced_enabled()])


@app.call_tool()
async def call_tool(name: str, arguments: dict) -> CallToolResult:
    try:
        if name == "ymm4_preview":
            result = await dispatch_preview(arguments)
            return result
        if name == "ymm4_advanced":
            if not advanced_enabled():
                raise ValueError("高度APIは無効です。YMM4_ENABLE_ADVANCED=1とプラグイン側の許可が必要です")
            result = await dispatch_advanced(arguments)
            return CallToolResult(content=[TextContent(type="text", text=format_result(result))],
                                  isError=isinstance(result, dict) and (result.get("success") is False or "error" in result))
        if name == "ymm4_analyze_video":
            result = await analyze_video(arguments)
            return CallToolResult(content=[TextContent(type="text", text=format_result(result))],
                                  isError=isinstance(result, dict) and (result.get("success") is False or "error" in result))
        if name != "ymm4_interact":
            raise ValueError(f"Unknown tool: {name}")
        result = await dispatch(arguments)
        return CallToolResult(content=[TextContent(type="text", text=format_result(result))],
                                  isError=isinstance(result, dict) and (result.get("success") is False or "error" in result))
    except (httpx.ConnectError, httpx.ConnectTimeout):
        msg = (
            "❌ YMM4プラグインサーバーに接続できません。\n"
            "YMM4を起動し、ツールメニューから「MCP連携サーバー」を開いて「▶ 起動」ボタンを押してください。"
        )
        return CallToolResult(content=[TextContent(type="text", text=msg)], isError=True)
    except httpx.HTTPStatusError as exc:
        status = exc.response.status_code
        try:
            error = exc.response.json()
        except ValueError:
            error = {}
        if isinstance(error, dict) and error.get("error_code"):
            return CallToolResult(content=[TextContent(type="text", text=format_result(error))], isError=True)
        message = {401: "認証失敗。プラグインを再起動し接続情報を確認してください", 403: "APIの利用が許可されていません"}.get(status, f"YMM4 HTTPエラー: {status}")
        return CallToolResult(content=[TextContent(type="text", text=message)], isError=True)
    except httpx.TimeoutException:
        msg = (
            "YMM4プラグインサーバーの処理待ちがタイムアウトしました。\n"
            "録音時間を短くするか、YMM4の処理完了を待って状態を確認してください。"
            "タイムアウト後も処理が続いている可能性があるため、自動再試行はしていません。"
        )
        return CallToolResult(content=[TextContent(type="text", text=msg)], isError=True)
    except Exception as e:
        return CallToolResult(
            content=[TextContent(type="text", text=f"❌ エラー: {str(e)}")],
            isError=True,
        )


def require_edit_target(args: dict, *, item_id_allowed: bool = True, partial: bool = False) -> None:
    """Reject edit requests that would silently target the item at frame 0, layer 0."""
    if "item_id" in args:
        if not item_id_allowed:
            raise ValueError("this edit action requires frame and layer, not item_id")
        if not isinstance(args["item_id"], str) or not args["item_id"].strip():
            raise ValueError("item_id must be a non-empty string")
        return
    if partial:
        if "frame" not in args and "layer" not in args:
            raise ValueError("select requires item_id, frame, layer, or clear=true")
    elif "frame" not in args or "layer" not in args:
        raise ValueError("frame and layer are required when item_id is not specified")


async def _seek_visual_qa_frame(frame: int, timeline_id: str | None, *,
                                expected_current_frame: int | None = None,
                                capture_image: bool = True) -> dict | None:
    payload = {"frame": frame, "verify_frame": True}
    if timeline_id is not None:
        payload["expected_preview_timeline_id"] = timeline_id
    if expected_current_frame is not None:
        payload["expected_current_frame"] = expected_current_frame
    if not capture_image:
        payload["capture_image"] = False
    try:
        capture = await ymm4_post("/preview/seek", payload, timeout=PREVIEW_OVERHEAD_SECONDS)
        if (expected_current_frame is not None and isinstance(capture, dict)
                and capture.get("success") is False):
            if capture.get("error_code") == "PREVIEW_POSITION_CHANGED":
                return capture
            if (capture_image and capture.get("error_code") == "PREVIEW_CAPTURE_FAILED"
                    and capture.get("seek_position_confirmed") is True
                    and capture.get("outcome_unknown", False) is False
                    and timeline_id is not None and capture.get("preview_timeline_id") == timeline_id
                    and type(capture.get("currentFrame")) is int and capture["currentFrame"] == frame):
                return capture
        if not editing.qa_result_confirmed(capture):
            return None
        if timeline_id is not None and (capture.get("preview_timeline_id") != timeline_id
                                        or "currentFrame" not in capture):
            return None
        position = capture
        if "currentFrame" not in capture:
            # Older plugins return the image without a frame acknowledgement.
            position = await ymm4_get("/preview/position")
        if (editing.qa_result_confirmed(position) and
                type(position.get("currentFrame")) is int and position["currentFrame"] == frame):
            return capture
    except (httpx.HTTPError, ValueError):
        return None
    return None


_active_visual_qa: asyncio.Task[dict] | None = None


async def run_visual_qa(args: dict, *, expected_timeline_id: str | None = None) -> dict:
    """Keep another visual QA from sampling or resetting a temporary playhead."""
    global _active_visual_qa
    if _active_visual_qa is not None:
        return {"success": False, "passed": False, "error_code": "VISUAL_QA_IN_PROGRESS",
                "error": "プレビュー検品中です。先に開始した検品の完了後に再試行してください"}
    # Caller cancellation marks this future immediately. The independent
    # worker waits for the sent seek to return, then restores the playhead.
    completion = asyncio.get_running_loop().create_future()

    def finish(finished: asyncio.Task[dict]) -> None:
        global _active_visual_qa
        _active_visual_qa = None
        if finished.cancelled():
            completion.cancel()
            return
        error = finished.exception()
        if completion.done():
            return
        if error is not None:
            completion.set_exception(error)
        else:
            completion.set_result(finished.result())

    worker = asyncio.create_task(_run_visual_qa(args, expected_timeline_id, completion.cancelled))
    _active_visual_qa = worker
    worker.add_done_callback(finish)
    return await completion


async def _run_visual_qa(args: dict, expected_timeline_id: str | None,
                         stop_requested: Callable[[], bool]) -> dict:
    scene_id = args.get("scene_id")
    if scene_id is not None:
        if "start_frame" in args or "end_frame" in args:
            raise ValueError("scene_id cannot be combined with explicit frame bounds")
        scene_ranges = scenes.index([], args.get("scene_ranges"))["scenes"]
        selected = [scene for scene in scene_ranges if scene["id"] == scene_id]
        if len(selected) != 1:
            raise ValueError("scene_id must identify one scene range")
        start, end = selected[0]["start_frame"], selected[0]["end_frame"] - 1
    else:
        start = integer(args.get("start_frame", 0), "start_frame", minimum=0)
        if "end_frame" not in args:
            raise ValueError("visual_qa requires end_frame or scene_id")
        end = integer(args["end_frame"], "end_frame", minimum=0)
    step = integer(args.get("step_frames", 30), "step_frames", minimum=1)
    minimum = integer(args.get("min_static_frames", 60), "min_static_frames", minimum=1)
    black_as_error = args.get("black_as_error", False)
    white_as_error = args.get("white_as_error", False)
    if not isinstance(black_as_error, bool) or not isinstance(white_as_error, bool):
        raise ValueError("black_as_error and white_as_error must be boolean")
    if end < start:
        raise ValueError("visual_qa requires an ordered range")
    count = (end - start) // step + 1 + int((end - start) % step != 0)
    if count > 40:
        raise ValueError("visual_qa requires an ordered range of at most 40 samples")
    frames = list(range(start, end + 1, step))
    if frames[-1] != end:
        frames.append(end)
    try:
        position = await ymm4_get("/preview/position")
    except (httpx.HTTPError, ValueError) as exc:
        return {"success": False, "passed": False, "error": "プレビュー位置を取得できません", "details": str(exc)}
    if not editing.qa_result_confirmed(position):
        return {"success": False, "passed": False, "error": "プレビュー位置を取得できません", "details": position}
    original = position.get("currentFrame")
    total = position.get("totalFrames")
    timeline_id = position.get("preview_timeline_id")
    if ((expected_timeline_id is not None or "preview_timeline_id" in position) and
            (not isinstance(timeline_id, str) or re.fullmatch(r"[0-9a-f]{32}", timeline_id) is None)):
        return {"success": False, "passed": False, "error_code": "QA_PREVIEW_TIMELINE_UNAVAILABLE",
                "error": "プレビューのタイムラインを確認できません"}
    if expected_timeline_id is not None:
        observed_timeline_id = position.get("timeline_id")
        if not editing.valid_live_timeline_id(observed_timeline_id):
            return {"success": False, "passed": False, "error_code": "QA_PREVIEW_TIMELINE_UNAVAILABLE",
                    "error": "タイムライン一覧とプレビューの対応を確認できません"}
        if observed_timeline_id != expected_timeline_id:
            return {"success": False, "passed": False, "error_code": "PREVIEW_TIMELINE_CHANGED",
                    "error": "タイムライン一覧とプレビューの対象が一致しません"}
    if type(original) is not int or not 0 <= original <= editing.MAX_FRAME:
        return {"success": False, "passed": False, "error": "元のプレビュー位置が不明です"}
    if isinstance(total, int) and not isinstance(total, bool) and total > 0 and end >= total:
        raise ValueError("end_frame is outside the preview")
    if stop_requested():
        return {"success": False, "passed": False, "error_code": "VISUAL_QA_CANCELLED"}
    samples = []
    last_confirmed_frame = original if position.get("supports_expected_current_frame") is True else None
    restore_without_capture = (last_confirmed_frame is not None and timeline_id is not None
                               and position.get("supports_seek_without_capture") is True)
    position_changed = False
    failure = None
    restoration = False
    try:
        for frame in frames:
            if stop_requested():
                return {"success": False, "passed": False, "error_code": "VISUAL_QA_CANCELLED"}
            data = await _seek_visual_qa_frame(frame, timeline_id, expected_current_frame=last_confirmed_frame)
            if data is None:
                failure = f"frame {frame}: 指定位置のプレビューを確認できません"
                break
            if data.get("error_code") == "PREVIEW_POSITION_CHANGED":
                position_changed = True
                break
            if last_confirmed_frame is not None:
                last_confirmed_frame = frame
            if data.get("success") is False:
                failure = f"frame {frame}: 指定位置への移動を確認しましたが、画像を取得できません"
                break
            try:
                samples.append((frame, visual_qa.thumbnail(data.get("image"))))
            except ValueError as exc:
                failure = f"frame {frame}: {exc}"
                break
    finally:
        if not position_changed:
            try:
                restored = await _seek_visual_qa_frame(
                    original, timeline_id, expected_current_frame=last_confirmed_frame,
                    capture_image=not restore_without_capture)
                if restored is not None:
                    position_changed = restored.get("error_code") == "PREVIEW_POSITION_CHANGED"
                    restoration = not position_changed
            except Exception:
                restoration = False
    if position_changed:
        return {"success": False, "passed": False, "error_code": "PREVIEW_POSITION_CHANGED",
                "error": "再生位置の変更を検出したため、検品を停止しました",
                "restored_position": False, "sample_count": len(samples)}
    if failure or not restoration:
        return {"success": False, "passed": False, "error": failure or "プレビュー位置を復元できません",
                "restored_position": restoration, "sample_count": len(samples)}
    result = visual_qa.inspect(samples, step_frames=step, min_static_frames=minimum,
                               black_as_error=black_as_error, white_as_error=white_as_error)
    result.update({"start_frame": start, "end_frame": end, "step_frames": step,
                   "restored_position": True,
                   "note": "サンプリング位置の候補です。未検査フレームや意図的な暗転・静止画は判断できません。"})
    if scene_id is not None:
        result["scene_id"] = scene_id
    return result


def _template_receipt_outcome(receipt: object) -> bool | None:
    if (not isinstance(receipt, dict) or type(receipt.get("success")) is not bool or
            receipt.get("outcome_unknown", False) is not False):
        return None
    if receipt["success"] and ("error" in receipt or "error_code" in receipt):
        return None
    return receipt["success"]


def _template_write_outcome(receipt: object, action: str, path: str) -> bool | None:
    outcome = _template_receipt_outcome(receipt)
    if outcome is not True:
        return outcome
    reported = receipt.get("path")
    if (receipt.get("action") != action or not is_absolute_media_path(reported)
            or not _same_project_path(path, reported)):
        return None
    return True


def _template_media_matches(receipt: object, path: str, exists: bool) -> bool:
    if (not isinstance(receipt, dict) or _template_receipt_outcome(receipt) is not True or
            receipt.get("exists") is not exists):
        return False
    reported = receipt.get("path")
    return isinstance(reported, str) and is_absolute_media_path(reported) and _same_project_path(path, reported)


def _template_file_state(receipt: dict, *, require_timestamp: bool = False) -> tuple[int, str | None] | None:
    size = receipt.get("bytes")
    if type(size) is not int or not 0 < size < 1 << 63:
        return None
    if "last_write_utc" not in receipt and not require_timestamp:
        return size, None
    modified = receipt.get("last_write_utc")
    if not isinstance(modified, str) or re.fullmatch(
            r"[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}\.[0-9]{7}Z", modified) is None:
        return None
    try:
        # Validate the calendar date without dropping the final 100 ns digit.
        datetime.fromisoformat(modified[:26])
    except ValueError:
        return None
    return size, modified


def _template_project_is_saved(state: object, path: str | None = None) -> bool:
    return (isinstance(state, dict) and _template_receipt_outcome(state) is True and
            state.get("isSaved") is True and state.get("hasUnsavedChanges", False) is False and
            (path is None or isinstance(state.get("projectPath"), str) and
             _same_project_path(path, state["projectPath"])))


async def _verify_template_destination_project(
        destination: str, video_settings: dict) -> tuple[str | None, dict | None]:
    try:
        verified = await ymm4_get("/project")
    except Exception as exc:
        return None, {"success": False, "error_code": "TEMPLATE_VERIFY_OUTCOME_UNKNOWN",
                "outcome_unknown": True, "error": str(exc), "destination_path": destination}
    if not _template_project_is_saved(verified, destination):
        return None, {"success": False, "error_code": "TEMPLATE_VERIFY_FAILED", "outcome_unknown": True,
                "details": verified, "destination_path": destination}
    mismatches = [field for field, expected in video_settings.items()
                  if type(verified.get(field)) is not int or verified[field] != expected]
    if mismatches:
        return None, {"success": False, "error_code": "TEMPLATE_VERIFY_FAILED", "outcome_unknown": True,
                "check": "video_settings", "mismatched_fields": mismatches,
                "expected_video_settings": video_settings, "details": verified,
                "destination_path": destination}
    timeline_id = verified.get("timeline_id")
    if "timeline_id" in verified and (not isinstance(timeline_id, str) or
                                      re.fullmatch(r"timeline:[0-9a-f]{32}", timeline_id) is None):
        return None, {"success": False, "error_code": "TEMPLATE_VERIFY_FAILED", "outcome_unknown": True,
                      "check": "timeline", "details": verified, "destination_path": destination}
    return timeline_id, None


def _same_project_path(a: str, b: str) -> bool:
    if ntpath.splitdrive(a)[0]:
        return ntpath.normcase(ntpath.normpath(a)) == ntpath.normcase(ntpath.normpath(b))
    return os.path.normpath(a) == os.path.normpath(b)


async def restore_checkpoint_backup(checkpoint_id: str) -> dict:
    unknown = {"success": False, "error_code": "RESTORE_OUTCOME_UNKNOWN",
               "checkpoint_id": checkpoint_id, "outcome_unknown": True}
    try:
        restored = await ymm4_post("/edits/restore-backup", {
            "checkpoint_id": checkpoint_id, "confirm_restore_backup": True})
    except httpx.HTTPStatusError as exc:
        status = exc.response.status_code
        if status in (404, 409):
            try:
                refusal = exc.response.json()
            except ValueError:
                refusal = None
            # Older plugins return this response before dispatching an edit.
            if status == 404 and refusal == {"error": "Not Found", "path": "/api/edits/restore-backup"}:
                return {"success": False, "error_code": "CHECKPOINT_RESTORE_UNAVAILABLE",
                        "checkpoint_id": checkpoint_id, "details": refusal}
            # EDIT_BUSY with an explicit known outcome comes from the host edit
            # gate, before it dispatches the requested restore.
            if (status == 409 and isinstance(refusal, dict) and refusal.get("success") is False
                    and refusal.get("error_code") == "EDIT_BUSY"
                    and refusal.get("outcome_unknown") is False
                    and refusal.get("checkpoint_id", checkpoint_id) == checkpoint_id):
                return {**refusal, "checkpoint_id": checkpoint_id}
        return {**unknown, "error": str(exc)}
    except (httpx.HTTPError, ValueError) as exc:
        return {**unknown, "error": str(exc)}
    if not isinstance(restored, dict):
        return {**unknown, "details": restored}
    if restored.get("success") is False:
        if restored.get("checkpoint_id", checkpoint_id) != checkpoint_id:
            return {**unknown, "details": restored}
        code = restored.get("error_code")
        # A failure reply alone cannot establish that the restore did not run.
        outcome_unknown = restored.get("outcome_unknown")
        if code == "RESTORE_OUTCOME_UNKNOWN":
            return restored if outcome_unknown is True else {**unknown, "details": restored}
        if outcome_unknown is not False or not isinstance(code, str) or not code:
            return {**unknown, "details": restored}
        if code == "NOT_FOUND":
            return {"success": False, "error_code": "CHECKPOINT_RESTORE_UNAVAILABLE",
                    "checkpoint_id": checkpoint_id, "details": restored}
        return restored
    backup = restored.get("backup_path")
    original = restored.get("original_project_path")
    digest = restored.get("backup_sha256")
    size = restored.get("backup_bytes")
    if (restored.get("success") is not True or "error" in restored or "error_code" in restored or
            restored.get("outcome_unknown", False) is not False or
            restored.get("action") != "restore_backup" or restored.get("checkpoint_id") != checkpoint_id or
            not is_absolute_media_path(backup) or not backup.lower().endswith(".ymmp") or
            not is_absolute_media_path(original) or not original.lower().endswith(".ymmp") or
            _same_project_path(backup, original) or
            not isinstance(digest, str) or re.fullmatch(r"[0-9a-fA-F]{64}", digest) is None or
            type(size) is not int or not 0 < size < 1 << 63):
        return {**unknown, "details": restored}
    expected_filename = checkpoint_id + ".ymmp"
    if ntpath.splitdrive(backup)[0]:
        filename_matches = ntpath.normcase(ntpath.basename(backup)) == ntpath.normcase(expected_filename)
    else:
        filename_matches = backup.rsplit("/", 1)[-1] == expected_filename
    if not filename_matches:
        return {**unknown, "details": restored}
    file_unknown = {**unknown, "backup_path": backup, "check": "backup_file"}

    def valid_write_timestamp(value):
        if not isinstance(value, str) or re.fullmatch(
                r"[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}\.[0-9]{7}Z", value) is None:
            return False
        try:
            datetime.fromisoformat(value[:26])
        except ValueError:
            return False
        return True

    verified_modified = restored.get("backup_last_write_utc")
    if "backup_last_write_utc" in restored and not valid_write_timestamp(verified_modified):
        return {**file_unknown, "verification": restored}
    try:
        expected_project = project_identity({"success": True, "projectPath": backup})
    except ValueError as exc:
        return {**file_unknown, "error": str(exc)}

    async def read_backup_file():
        try:
            info = await ymm4_get(f"/media/info?path={quote(backup, safe='')}")
            file_project = project_identity({
                "success": True, "projectPath": info.get("path") if isinstance(info, dict) else None})
        except (httpx.HTTPError, ValueError) as exc:
            return None, {**file_unknown, "error": str(exc)}
        modified = info.get("last_write_utc")
        if (file_project != expected_project or info.get("success") is not True or
                "error" in info or "error_code" in info or
                info.get("outcome_unknown", False) is not False or info.get("exists") is not True or
                type(info.get("bytes")) is not int or info["bytes"] != size or
                ("last_write_utc" in info and not valid_write_timestamp(modified)) or
                (verified_modified is not None and modified != verified_modified)):
            return None, {**file_unknown, "verification": info}
        return info, None

    project_unknown = {**unknown, "backup_path": backup, "check": "active_project"}

    async def read_opened_project():
        try:
            opened = await ymm4_get("/project")
            opened_project = project_identity(opened)
        except (httpx.HTTPError, ValueError) as exc:
            return None, {**project_unknown, "error": str(exc)}
        timeline_id = opened.get("timeline_id")
        if (opened_project != expected_project or opened.get("isSaved") is not True or
                opened.get("hasUnsavedChanges", False) is not False or
                opened.get("outcome_unknown", False) is not False or
                ("timeline_id" in opened and (not isinstance(timeline_id, str) or
                 re.fullmatch(r"timeline:[0-9a-f]{32}", timeline_id) is None))):
            return None, {**project_unknown, "verification": opened,
                          "error": "指定したバックアップが保存済みプロジェクトとして開かれていることを確認できません"}
        return opened, None

    before, error = await read_backup_file()
    if error is not None:
        return error
    opened_before, error = await read_opened_project()
    if error is not None:
        return error
    # A successful project read can overlap a file change. Require valid
    # observations on both sides, even if an older host omits the timestamp.
    after, error = await read_backup_file()
    if error is not None:
        return error
    if before.get("last_write_utc") != after.get("last_write_utc"):
        return {**file_unknown, "verification": after,
                "error": "プロジェクトの確認中にバックアップファイルの更新時刻が変わりました"}
    opened_after, error = await read_opened_project()
    if error is not None:
        return error
    if opened_before.get("timeline_id") != opened_after.get("timeline_id"):
        return {**project_unknown, "verification": opened_after,
                "error": "バックアップを確認している間にタイムラインが変わりました"}
    return restored


async def create_from_template(args: dict) -> dict:
    template = validate_project_path({"path": args.get("template_path")})
    destination = validate_project_path(args)
    if _same_project_path(template, destination):
        raise ValueError("template_path and destination path must differ")
    dry_run = args.get("dry_run", False)
    if not isinstance(dry_run, bool):
        raise ValueError("dry_run must be boolean")
    source = await ymm4_get(f"/media/info?path={quote(template, safe='')}")
    destination_info_path = f"/media/info?path={quote(destination, safe='')}"
    target = await ymm4_get(f"{destination_info_path}&check_save_destination=true")
    if not _template_media_matches(source, template, True):
        return {"success": False, "error_code": "TEMPLATE_NOT_FOUND", "details": source}
    source_file_state = _template_file_state(source, require_timestamp=True)
    if source_file_state is None:
        return {"success": False, "error_code": "TEMPLATE_SOURCE_FILE_UNVERIFIED", "details": source}
    size, modified = source_file_state
    if (not _template_media_matches(target, destination, False) or
            target.get("save_destination_available") is not True):
        return {"success": False, "error_code": "TEMPLATE_DESTINATION_UNAVAILABLE", "details": target}
    current = await ymm4_get("/project")
    if not _template_project_is_saved(current):
        return {"success": False, "error_code": "CURRENT_PROJECT_NOT_SAVED", "details": current}
    current_path = current.get("projectPath")
    if ("projectPath" not in current or
            (current_path is not None and
             (not isinstance(current_path, str) or
              (current_path.strip() and not is_absolute_media_path(current_path))))):
        return {"success": False, "error_code": "TEMPLATE_CURRENT_PROJECT_UNAVAILABLE", "details": current}
    current_path = (current_path.strip() or None) if isinstance(current_path, str) else None
    if dry_run:
        return {"success": True, "dry_run": True, "template_path": template,
                "destination_path": destination, "current_project_path": current_path,
                "steps": ["open_template", "save_as_new_path", "verify_project_path"]}
    capabilities = await ymm4_get("/capabilities")
    features = capabilities.get("features") if isinstance(capabilities, dict) else None
    if (not isinstance(features, dict) or _template_receipt_outcome(capabilities) is not True or
            features.get("guarded_template_save") is not True):
        return {"success": False, "error_code": "TEMPLATE_GUARDED_SAVE_UNAVAILABLE"}
    if features.get("guarded_template_open") is not True:
        return {"success": False, "error_code": "TEMPLATE_GUARDED_OPEN_UNAVAILABLE"}
    if features.get("guarded_template_file_state") is not True:
        return {"success": False, "error_code": "TEMPLATE_SOURCE_FILE_GUARD_UNAVAILABLE"}
    if features.get("guarded_template_save_file_state") is not True:
        return {"success": False, "error_code": "TEMPLATE_SOURCE_FILE_SAVE_GUARD_UNAVAILABLE"}
    expected_template_file = {"bytes": size, "last_write_utc": modified}
    try:
        opened = await ymm4_post("/project/open-template", {
            "path": template, "expected_current_project_path": current_path,
            "expected_template_file": expected_template_file})
    except Exception as exc:
        return {"success": False, "error_code": "TEMPLATE_OPEN_OUTCOME_UNKNOWN",
                "outcome_unknown": True, "error": str(exc)}
    open_outcome = _template_write_outcome(opened, "open", template)
    if open_outcome is None:
        return {"success": False, "error_code": "TEMPLATE_OPEN_OUTCOME_UNKNOWN",
                "outcome_unknown": True, "details": opened}
    if open_outcome is False:
        code = opened.get("error_code")
        if code not in ("TEMPLATE_CURRENT_PROJECT_CHANGED", "TEMPLATE_SOURCE_FILE_CHANGED"):
            code = "TEMPLATE_OPEN_FAILED"
        return {"success": False, "error_code": code, "details": opened}
    opened_state = None
    for attempt in range(20):
        try:
            opened_state = await ymm4_get("/project")
        except Exception as exc:
            return {"success": False, "error_code": "TEMPLATE_OPEN_NOT_VERIFIED",
                    "outcome_unknown": True, "error": str(exc), "opened_template_path": template}
        if _template_project_is_saved(opened_state, template):
            break
        if attempt < 19:
            await asyncio.sleep(0.15)
    else:
        return {"success": False, "error_code": "TEMPLATE_OPEN_NOT_VERIFIED",
                "outcome_unknown": True, "details": opened_state, "opened_template_path": template}
    video_settings = {}
    for field, maximum in (("fps", 240), ("width", 16384), ("height", 16384)):
        value = opened_state.get(field)
        if value is None:
            continue
        if type(value) is not int or not 1 <= value <= maximum:
            return {"success": False, "error_code": "TEMPLATE_SOURCE_SETTINGS_UNVERIFIED",
                    "field": field, "details": opened_state, "opened_template_path": template}
        video_settings[field] = value
    save_request = {"path": destination, "expected_template_path": template,
                    "expected_template_file": expected_template_file}
    if video_settings:
        if features.get("guarded_template_video_settings") is not True:
            return {"success": False, "error_code": "TEMPLATE_SOURCE_SETTINGS_GUARD_UNAVAILABLE",
                    "opened_template_path": template}
        save_request["expected_template_video_settings"] = video_settings
    try:
        saved = await ymm4_post("/project/save-template-as", save_request)
    except Exception as exc:
        return {"success": False, "error_code": "TEMPLATE_SAVE_OUTCOME_UNKNOWN",
                "outcome_unknown": True, "error": str(exc), "opened_template_path": template}
    save_outcome = _template_write_outcome(saved, "save-as", destination)
    if save_outcome is None:
        return {"success": False, "error_code": "TEMPLATE_SAVE_OUTCOME_UNKNOWN",
                "outcome_unknown": True, "details": saved, "opened_template_path": template}
    if save_outcome is False:
        code = saved.get("error_code")
        if code in ("TEMPLATE_SOURCE_CHANGED", "TEMPLATE_SOURCE_SETTINGS_CHANGED",
                    "TEMPLATE_SOURCE_FILE_CHANGED"):
            return {"success": False, "error_code": code, "details": saved,
                    "template_path": template, "destination_path": destination}
        if code in ("DIRECTORY_NOT_FOUND", "FILE_EXISTS", "SAVE_DESTINATION_UNAVAILABLE"):
            return {"success": False, "error_code": "TEMPLATE_DESTINATION_UNAVAILABLE",
                    "details": saved, "opened_template_path": template, "destination_path": destination}
        return {"success": False, "error_code": "TEMPLATE_SAVE_FAILED", "details": saved,
                "opened_template_path": template}
    # A newly written file can be replaced before even the first readback.
    # Use the native save receipt as the first observation when available.
    prior_file_state = None
    if "saved_file" in saved:
        metadata = saved["saved_file"]
        if isinstance(metadata, dict):
            prior_file_state = _template_file_state(metadata, require_timestamp=True)
        if prior_file_state is None:
            return {"success": False, "error_code": "TEMPLATE_SAVE_OUTCOME_UNKNOWN",
                    "outcome_unknown": True, "check": "destination_file",
                    "details": saved, "destination_path": destination}
    # Recheck both observations: the project can switch during the file query,
    # and the file can disappear or change during the project query.
    initial_timeline, failed = await _verify_template_destination_project(destination, video_settings)
    if failed is not None:
        return failed
    for _ in range(2):
        try:
            written = await ymm4_get(destination_info_path)
        except (httpx.HTTPError, ValueError) as exc:
            return {"success": False, "error_code": "TEMPLATE_VERIFY_OUTCOME_UNKNOWN",
                    "outcome_unknown": True, "check": "destination_file",
                    "error": str(exc), "destination_path": destination}
        file_state = (_template_file_state(written)
                      if _template_media_matches(written, destination, True) else None)
        if file_state is None:
            return {"success": False, "error_code": "TEMPLATE_VERIFY_FAILED", "outcome_unknown": True,
                    "check": "destination_file", "details": written, "destination_path": destination}
        if prior_file_state is not None and file_state != prior_file_state:
            return {"success": False, "error_code": "TEMPLATE_VERIFY_FAILED", "outcome_unknown": True,
                    "check": "destination_file", "details": written, "destination_path": destination}
        prior_file_state = file_state
        observed_timeline, failed = await _verify_template_destination_project(destination, video_settings)
        if failed is not None:
            return failed
        if observed_timeline != initial_timeline:
            return {"success": False, "error_code": "TEMPLATE_VERIFY_FAILED", "outcome_unknown": True,
                    "check": "timeline", "expected_timeline_id": initial_timeline,
                    "actual_timeline_id": observed_timeline, "destination_path": destination}
    return {"success": True, "dry_run": False, "template_path": template,
            "destination_path": destination, "verified": True,
            "verified_video_settings": video_settings}


def _bgm_volume_baseline(state: dict, bgm: dict, timeline_id: str | None) -> tuple[float | None, dict | None]:
    if (not isinstance(state, dict) or state.get("success") is not True or
            "error" in state or "error_code" in state or
            state.get("outcome_unknown", False) is not False or
            ("timeline_id" in state and state["timeline_id"] != timeline_id) or
            state.get("revision") != bgm["revision"]):
        return None, {"error_code": "BGM_KEYFRAMES_UNAVAILABLE", "details": state}
    if ("item_id" in state and state["item_id"] != bgm["item_id"]) or any(
            field in state and field in bgm and state[field] != bgm[field]
            for field in ("frame", "layer")):
        return None, {"error_code": "BGM_KEYFRAMES_UNAVAILABLE", "details": state}
    if not isinstance(state.get("animations"), list) or len(state["animations"]) > 256:
        return None, {"error_code": "BGM_VOLUME_UNSUPPORTED"}
    animations = [a for a in state["animations"]
                  if isinstance(a, dict) and a.get("prop") == "Volume"]
    if len(animations) != 1 or not isinstance(animations[0].get("keyframes"), list):
        return None, {"error_code": "BGM_VOLUME_UNSUPPORTED"}
    keys = animations[0]["keyframes"]
    if (len(keys) != 1 or not isinstance(keys[0], dict) or
            type(keys[0].get("at")) is not int or keys[0]["at"] != 0):
        return None, {"error_code": "BGM_HAS_EXISTING_KEYFRAMES"}
    if ("absolute_frame" in keys[0] and
            (type(keys[0]["absolute_frame"]) is not int or
             keys[0]["absolute_frame"] != bgm.get("frame"))):
        return None, {"error_code": "BGM_VOLUME_UNSUPPORTED"}
    baseline = keys[0].get("value")
    if isinstance(baseline, bool) or not isinstance(baseline, (int, float)):
        return None, {"error_code": "BGM_VOLUME_UNSUPPORTED"}
    try:
        baseline = finite_number(baseline, "base_volume")
    except ValueError:
        return None, {"error_code": "BGM_VOLUME_UNSUPPORTED"}
    if baseline <= 0:
        return None, {"error_code": "BGM_VOLUME_UNSUPPORTED"}
    return baseline, None


def _ducking_final_inventory_issue(snapshot, bgm, revision, timeline_id, voice_timing):
    """Check that the verified curve still corresponds to the planned voices."""
    if (quality_guard.timeline_inventory_error(snapshot) is not None or
            snapshot.get("outcome_unknown", False) is not False or
            len(snapshot["items"]) > 10000 or
            any(not isinstance(item, dict) for item in snapshot["items"])):
        return "BGM_DUCKING_VERIFY_UNKNOWN", "timeline"
    if snapshot.get("timeline_id") != timeline_id:
        return "BGM_DUCKING_VERIFY_FAILED", "timeline"
    matches = [item for item in snapshot["items"] if item.get("item_id") == bgm["item_id"]]
    if (len(matches) != 1 or matches[0].get("revision") != revision or
            not scene_media.is_known_item_type(matches[0].get("type"), ("audioitem",)) or
            any(type(matches[0].get(field)) is not int or matches[0][field] != bgm[field]
                for field in ("frame", "length"))):
        return "BGM_DUCKING_VERIFY_FAILED", "bgm"
    try:
        ducking.item_span(matches[0], "bgm")
    except ValueError:
        return "BGM_DUCKING_VERIFY_FAILED", "bgm"

    expected = {voice["item_id"]: (voice["frame"], voice["length"])
                for voice in voice_timing["items"]}
    overlap = voice_timing.get("overlap_range")
    observed = {}
    for item in snapshot["items"]:
        item_id = item.get("item_id")
        planned = isinstance(item_id, str) and item_id in expected
        is_voice = scene_media.is_known_item_type(item.get("type"), ("voiceitem",))
        if planned and not is_voice:
            return "BGM_DUCKING_VERIFY_FAILED", "voice_timing"
        if not is_voice or (not planned and overlap is None):
            continue
        try:
            start, end = ducking.item_span(item, "voice")
        except ValueError:
            return "BGM_DUCKING_VERIFY_FAILED", "voice_timing"
        if overlap is not None and (start >= overlap["end_frame"] or end <= overlap["start_frame"]):
            if planned:
                return "BGM_DUCKING_VERIFY_FAILED", "voice_timing"
            continue
        if not ducking.valid_identifier(item_id) or item_id in observed:
            return "BGM_DUCKING_VERIFY_FAILED", "voice_timing"
        observed[item_id] = (start, end - start)
    if observed != expected:
        return "BGM_DUCKING_VERIFY_FAILED", "voice_timing"
    return None


async def run_bgm_ducking(args: dict) -> dict:
    item_id = args.get("bgm_item_id")
    if not ducking.valid_identifier(item_id):
        raise ValueError("duck_bgm requires a valid bgm_item_id")
    dry_run = args.get("dry_run", True)
    if not isinstance(dry_run, bool):
        raise ValueError("dry_run must be boolean")
    expected_snapshot = args.get("expected_snapshot_hash")
    if expected_snapshot is not None and (not isinstance(expected_snapshot, str) or
            re.fullmatch(r"[0-9a-f]{64}", expected_snapshot) is None):
        raise ValueError("expected_snapshot_hash must be a lowercase SHA-256 hex digest")
    expected_plan = args.get("expected_plan_hash")
    if expected_plan is not None and (not isinstance(expected_plan, str) or
            re.fullmatch(r"[0-9a-f]{64}", expected_plan) is None):
        raise ValueError("expected_plan_hash must be a lowercase SHA-256 hex digest")
    expected_baseline = args.get("expected_base_volume")
    if expected_baseline is not None:
        if isinstance(expected_baseline, bool) or not isinstance(expected_baseline, (int, float)):
            raise ValueError("expected_base_volume must be a positive finite number")
        expected_baseline = finite_number(expected_baseline, "expected_base_volume")
        if expected_baseline <= 0:
            raise ValueError("expected_base_volume must be positive")
    snapshot = await ymm4_get("/items")
    if (not isinstance(snapshot, dict) or
            ("success" in snapshot and snapshot["success"] is not True) or
            "error" in snapshot or "error_code" in snapshot or
            snapshot.get("outcome_unknown", False) is not False or
            not isinstance(snapshot.get("items"), list) or
            len(snapshot["items"]) > 10000):
        return {"success": False, "error_code": "ITEMS_UNAVAILABLE", "details": snapshot}
    if "count" in snapshot and (type(snapshot["count"]) is not int or
                                snapshot["count"] != len(snapshot["items"])):
        return {"success": False, "error_code": "ITEMS_INVENTORY_INCOMPLETE",
                "reported_count": snapshot["count"], "observed_count": len(snapshot["items"])}
    matches = [i for i in snapshot["items"] if isinstance(i, dict) and i.get("item_id") == item_id]
    if len(matches) > 1:
        return {"success": False, "error_code": "ITEM_ID_AMBIGUOUS", "item_id": item_id}
    if len(matches) != 1 or not scene_media.is_known_item_type(matches[0].get("type"), ("audioitem",)):
        return {"success": False, "error_code": "BGM_ITEM_NOT_FOUND"}
    bgm = matches[0]
    revision = bgm.get("revision")
    if not ducking.valid_identifier(revision, max_length=256):
        return {"success": False, "error_code": "BGM_REVISION_UNAVAILABLE"}
    expected_revision = args.get("expected_revision")
    if expected_revision is not None:
        if not ducking.valid_identifier(expected_revision, max_length=256):
            raise ValueError("expected_revision must be a valid revision identifier")
        if expected_revision != revision:
            return {"success": False, "error_code": "REVISION_CONFLICT",
                    "bgm_item_id": item_id}
    voices = [i for i in snapshot["items"] if isinstance(i, dict) and
              scene_media.is_known_item_type(i.get("type"), ("voiceitem",))]
    if any(not ducking.valid_identifier(voice.get("item_id")) for voice in voices):
        return {"success": False, "error_code": "VOICE_ITEM_ID_INVALID"}
    # Duplicate host IDs make an explicit selection ambiguous and can also
    # silently double-count an automatic voice selection.
    voice_ids = [voice.get("item_id") for voice in voices
                 if isinstance(voice.get("item_id"), str) and voice["item_id"].strip()]
    if len(voice_ids) != len(set(voice_ids)):
        return {"success": False, "error_code": "VOICE_ITEM_AMBIGUOUS"}
    selected = args.get("voice_item_ids")
    if selected is not None:
        if (not isinstance(selected, list) or not 1 <= len(selected) <= 500 or
                any(not ducking.valid_identifier(value) for value in selected) or
                len(set(selected)) != len(selected)):
            raise ValueError("voice_item_ids must contain 1..500 distinct nonempty IDs")
        found = {voice.get("item_id") for voice in voices}
        if any(value not in found for value in selected):
            return {"success": False, "error_code": "VOICE_ITEM_NOT_FOUND",
                    "missing_item_ids": [value for value in selected if value not in found]}
        voices = [voice for voice in voices if voice.get("item_id") in selected]
    # A stable ID must identify one item across the *whole* timeline, not
    # merely within the selected VoiceItem/AudioItem type.
    relevant_ids = {item_id, *(voice["item_id"] for voice in voices)}
    seen_ids = set()
    for item in snapshot["items"]:
        if not isinstance(item, dict):
            return {"success": False, "error_code": "ITEMS_UNAVAILABLE"}
        key = item.get("item_id")
        if isinstance(key, str) and key in relevant_ids:
            if key in seen_ids:
                return {"success": False, "error_code": "ITEM_ID_AMBIGUOUS", "item_id": key}
            seen_ids.add(key)
    try:
        bgm_start, bgm_end = ducking.item_span(bgm, "bgm")
        overlapping_voices = []
        outside = []
        for voice in voices:
            start, end = ducking.item_span(voice, "voice")
            if start < bgm_end and end > bgm_start:
                overlapping_voices.append(voice)
            elif selected is not None:
                outside.append(voice["item_id"])
    except ValueError as exc:
        return {"success": False, "error_code": "VOICE_TIMING_UNAVAILABLE", "error": str(exc)}
    if outside:
        return {"success": False, "error_code": "VOICE_OUTSIDE_BGM", "item_ids": outside}
    voices = overlapping_voices
    timeline_id = snapshot.get("timeline_id")
    if not isinstance(timeline_id, str) or re.fullmatch(r"timeline:[0-9a-f]{32}", timeline_id) is None:
        if "timeline_id" in snapshot or (not dry_run and voices):
            return {"success": False, "error_code": "BGM_DUCKING_TIMELINE_ID_UNAVAILABLE", "applied": []}
        timeline_id = None
    try:
        snapshot_hash = editplan.snapshot_hash(snapshot["items"])
        if timeline_id is not None:
            snapshot_hash = hashlib.sha256(f"{timeline_id}:{snapshot_hash}".encode("ascii")).hexdigest()
    except (ValueError, RecursionError) as exc:
        return {"success": False, "error_code": "BGM_DUCKING_SNAPSHOT_UNKNOWN", "error": str(exc)}
    if expected_snapshot is not None and snapshot_hash != expected_snapshot:
        return {"success": False, "error_code": "BGM_DUCKING_SNAPSHOT_CONFLICT",
                "expected_snapshot_hash": expected_snapshot, "actual_snapshot_hash": snapshot_hash,
                "applied": []}
    key_path = f"/items/keyframes?item_id={quote(item_id, safe='')}&prop=Volume"
    initial_volume = await ymm4_get(key_path)
    baseline, error = _bgm_volume_baseline(initial_volume, bgm, timeline_id)
    if error is not None:
        return {"success": False, **error}
    if expected_baseline is not None and baseline != expected_baseline:
        return {"success": False, "error_code": "BGM_DUCKING_VOLUME_CONFLICT",
                "expected_base_volume": expected_baseline, "actual_base_volume": baseline,
                "applied": []}
    points = ducking.plan(bgm, voices, baseline,
                          ratio=args.get("duck_ratio", .3),
                          attack_frames=args.get("attack_frames", 5),
                          release_frames=args.get("release_frames", 10))
    # Bind the exact reviewed curve, the baseline, and which voices the
    # guarded writes track. Different voice selections can yield the same curve.
    plan_data = {"snapshot_hash": snapshot_hash, "bgm_item_id": item_id,
                 "voice_item_ids": None if selected is None else sorted(selected),
                 "base_volume": baseline, "keyframes": points}
    encoded = json.dumps(plan_data, sort_keys=True, separators=(",", ":"), allow_nan=False)
    plan_hash = hashlib.sha256(encoded.encode("utf-8")).hexdigest()
    if expected_plan is not None and expected_plan != plan_hash:
        return {"success": False, "error_code": "BGM_DUCKING_PLAN_CONFLICT",
                "expected_plan_hash": expected_plan, "actual_plan_hash": plan_hash, "applied": []}
    result = {"success": True, "dry_run": dry_run, "bgm_item_id": item_id,
              "voice_count": len(voices), "keyframes": points, "base_volume": baseline,
              "snapshot_hash": snapshot_hash, "plan_hash": plan_hash}
    if dry_run or not points:
        return result
    project = await ymm4_get("/project")
    if (not isinstance(project, dict) or project.get("success") is not True or
            "error" in project or "error_code" in project or
            project.get("outcome_unknown", False) is not False or
            project.get("hasUnsavedChanges", False) is not False or
            project.get("isSaved") is not True):
        return {"success": False, "error_code": "PROJECT_SAVE_REQUIRED", "details": project}
    if "timeline_id" in project and project["timeline_id"] != timeline_id:
        return {"success": False, "error_code": "BGM_DUCKING_PROJECT_CONFLICT", "applied": []}
    try:
        expected_project = project_identity(project)
        volume_project = (project_identity({"success": True, "projectPath": initial_volume["project_path"]})
                          if "project_path" in initial_volume else expected_project)
    except ValueError:
        return {"success": False, "error_code": "BGM_DUCKING_PROJECT_UNAVAILABLE", "applied": []}
    if volume_project != expected_project:
        return {"success": False, "error_code": "BGM_DUCKING_PROJECT_CONFLICT", "applied": []}
    active_path = project["projectPath"]
    try:
        checkpoint = await ymm4_post("/edits/checkpoint", {"backup": True, "reason": "Before BGM ducking"})
    except Exception as exc:
        # A timed-out checkpoint may have created a backup; no keyframes were written.
        return {"success": False, "error_code": "BGM_BACKUP_OUTCOME_UNKNOWN",
                "error": str(exc), "outcome_unknown": True, "applied": []}
    if isinstance(checkpoint, dict) and checkpoint.get("outcome_unknown", False) is not False:
        return {"success": False, "error_code": "BGM_BACKUP_OUTCOME_UNKNOWN",
                "details": checkpoint, "outcome_unknown": True, "applied": []}
    backup = checkpoint.get("backup_path") if isinstance(checkpoint, dict) else None
    if (not isinstance(checkpoint, dict) or checkpoint.get("success") is not True or
            "error" in checkpoint or "error_code" in checkpoint or
            not isinstance(backup, str) or backup != backup.strip() or
            not is_absolute_media_path(backup) or len(backup) > 4096 or
            not backup.lower().endswith(".ymmp")):
        return {"success": False, "error_code": "BGM_BACKUP_REQUIRED", "details": checkpoint}
    # A backup that aliases the active project is not a recoverable copy.
    if _same_project_path(backup, active_path):
        return {"success": False, "error_code": "BGM_BACKUP_REQUIRED",
                "details": checkpoint}
    try:
        backed_up_project = project_identity(
            {"success": True, "projectPath": checkpoint.get("project_path")})
    except ValueError:
        return {"success": False, "error_code": "BGM_DUCKING_PROJECT_UNAVAILABLE",
                "backup_path": backup, "applied": []}
    if expected_project != backed_up_project:
        return {"success": False, "error_code": "BGM_DUCKING_PROJECT_CONFLICT",
                "backup_path": backup, "applied": []}
    try:
        # The initial live ID was required before the backup. Comparison
        # with that ID also rejects a missing or malformed readback ID.
        conflict = await quality_guard.verify_snapshot(
            ymm4_get, snapshot["items"], initial_inventory=snapshot)
    except Exception as exc:
        return {"success": False, "error_code": "BGM_DUCKING_SNAPSHOT_UNKNOWN",
                "error": str(exc), "backup_path": backup, "applied": []}
    if conflict is not None:
        if (not isinstance(conflict, dict) or
                not isinstance(conflict.get("error_code"), str) or
                not conflict["error_code"]):
            return {"success": False, "error_code": "BGM_DUCKING_SNAPSHOT_UNKNOWN",
                    "backup_path": backup, "applied": [], "outcome_unknown": True}
        return {**conflict, "error_code": "BGM_DUCKING_" + conflict["error_code"],
                "applied": [], "backup_path": backup}
    # Manual changes to Volume may leave the timeline item revision unchanged.
    try:
        current_state = await ymm4_get(key_path)
    except Exception as exc:
        return {"success": False, "error_code": "BGM_DUCKING_VOLUME_UNAVAILABLE",
                "error": str(exc), "backup_path": backup, "applied": []}
    current_baseline, error = _bgm_volume_baseline(current_state, bgm, timeline_id)
    if error is not None:
        code = ("BGM_DUCKING_VOLUME_CONFLICT" if error["error_code"] == "BGM_HAS_EXISTING_KEYFRAMES"
                else "BGM_DUCKING_VOLUME_UNAVAILABLE")
        return {"success": False, "error_code": code, "details": error,
                "backup_path": backup, "applied": []}
    if current_baseline != baseline:
        return {"success": False, "error_code": "BGM_DUCKING_VOLUME_CONFLICT",
                "expected_base_volume": baseline, "actual_base_volume": current_baseline,
                "backup_path": backup, "applied": []}
    voice_timing = {"all_voices": selected is None, "items": [
        {field: voice[field] for field in ("item_id", "frame", "length")} for voice in voices]}
    if selected is None:
        voice_timing["overlap_range"] = {"start_frame": bgm_start, "end_frame": bgm_end}
    applied = []
    seen_revisions = {revision}
    volume_revision = None
    for point in points:
        # Old hosts reject this action instead of silently ignoring the guard.
        payload = {"item_id": item_id, "expected_revision": revision,
                   "expected_timeline_id": timeline_id,
                   "prop": "Volume", "action": "set_ducking_checked",
                   "expected_project_path": active_path,
                   "expected_ducking_voices": voice_timing, **point}
        if volume_revision is None:
            payload["expected_base_volume"] = baseline
        else:
            payload["expected_volume_revision"] = volume_revision
        try:
            changed = await ymm4_post("/items/keyframe", payload)
        except Exception as exc:
            return {"success": False, "error_code": "BGM_DUCKING_OUTCOME_UNKNOWN", "error": str(exc),
                    "applied": applied, "backup_path": backup, "outcome_unknown": True}
        if (isinstance(changed, dict) and changed.get("success") is True and
                ("error" in changed or "error_code" in changed or
                 changed.get("outcome_unknown", False) is not False)):
            return {"success": False, "error_code": "BGM_DUCKING_OUTCOME_UNKNOWN",
                    "applied": applied, "details": changed, "backup_path": backup,
                    "outcome_unknown": True}
        if (isinstance(changed, dict) and changed.get("success") is False and
                changed.get("outcome_unknown") is False and
                changed.get("error_code") in ("KEYFRAME_TIMELINE_CHANGED", "BGM_DUCKING_VOICE_CONFLICT",
                    "BGM_DUCKING_PROJECT_CONFLICT", "BGM_DUCKING_VOLUME_CONFLICT",
                    "BGM_DUCKING_GUARD_UNAVAILABLE")):
            return {**changed, "applied": applied, "backup_path": backup}
        # A rejected/ill-formed response does not prove that the host made no
        # change. Never retry or apply another point without a fresh snapshot.
        if (not isinstance(changed, dict) or changed.get("success") is not True or
                not ducking.valid_identifier(changed.get("revision"), max_length=256)):
            return {"success": False, "error_code": "BGM_DUCKING_OUTCOME_UNKNOWN",
                    "applied": applied, "details": changed, "backup_path": backup,
                    "outcome_unknown": True}
        # A matching curve alone cannot identify the item or operation.
        if (changed.get("item_id") != item_id or changed.get("prop") != "Volume" or
                changed.get("action") != "set" or type(changed.get("at")) is not int or
                changed["at"] != point["at"]):
            return {"success": False, "error_code": "BGM_DUCKING_OUTCOME_UNKNOWN",
                    "applied": applied, "details": changed, "backup_path": backup,
                    "outcome_unknown": True}
        # The guarded write returns the complete Volume curve. A revision
        # alone cannot establish that the requested point was stored.
        readback = {**changed, "animations": [{"prop": "Volume", "keyframes": changed.get("keyframes")}]}
        if not ducking.verify_keyframes(readback, changed["revision"], [*applied, point], baseline,
                                        expected_start_frame=bgm_start):
            return {"success": False, "error_code": "BGM_DUCKING_OUTCOME_UNKNOWN",
                    "applied": applied, "details": changed, "backup_path": backup,
                    "outcome_unknown": True}
        next_volume_revision = changed.get("volume_revision")
        if (changed["revision"] in seen_revisions or
                not isinstance(next_volume_revision, str) or
                re.fullmatch(r"[0-9a-f]{64}", next_volume_revision) is None or
                next_volume_revision == volume_revision):
            return {"success": False, "error_code": "BGM_DUCKING_OUTCOME_UNKNOWN",
                    "applied": applied, "details": changed, "backup_path": backup,
                    "outcome_unknown": True}
        seen_revisions.add(changed["revision"])
        applied.append(point)
        revision = changed["revision"]
        volume_revision = next_volume_revision
    try:
        checked = await ymm4_get(key_path + "&include_ducking_inventory=1")
    except Exception as exc:
        return {"success": False, "error_code": "BGM_DUCKING_VERIFY_UNKNOWN",
                "error": str(exc), "applied": applied, "backup_path": backup,
                "outcome_unknown": True}
    if not ducking.verify_keyframes(checked, revision, points, baseline,
                                    expected_item_id=item_id,
                                    expected_start_frame=bgm.get("frame"),
                                    expected_timeline_id=timeline_id):
        return {"success": False, "error_code": "BGM_DUCKING_VERIFY_FAILED",
                "applied": applied, "backup_path": backup, "details": checked, "outcome_unknown": True}
    if "timeline_id" in project or "project_path" in checked:
        try:
            verified_project = project_identity(
                {"success": True, "projectPath": checked.get("project_path")})
        except ValueError:
            return {"success": False, "error_code": "BGM_DUCKING_VERIFY_UNKNOWN", "check": "project",
                    "applied": applied, "backup_path": backup, "outcome_unknown": True}
        if verified_project != expected_project:
            return {"success": False, "error_code": "BGM_DUCKING_VERIFY_FAILED", "check": "project",
                    "applied": applied, "backup_path": backup, "outcome_unknown": True}
    inventory_issue = _ducking_final_inventory_issue(
        checked.get("ducking_inventory"), bgm, revision, timeline_id, voice_timing)
    if inventory_issue is not None:
        code, check = inventory_issue
        return {"success": False, "error_code": code, "check": check, "applied": applied,
                "backup_path": backup, "outcome_unknown": True}
    return {**result, "dry_run": False, "applied": applied, "backup_path": backup, "verified": True}


def _is_live_timeline_id(value: object) -> bool:
    return isinstance(value, str) and re.fullmatch(r"timeline:[0-9a-f]{32}", value) is not None


async def set_expression(args: dict) -> dict:
    """Resolve a caller-supplied expression label to one FaceItem update."""
    item_id = args.get("item_id")
    expression = args.get("expression")
    mapping = args.get("expression_map")
    dry_run = args.get("dry_run", True)
    if not ducking.valid_identifier(item_id):
        raise ValueError("set_expression requires item_id")
    if not isinstance(expression, str) or not 1 <= len(expression) <= 64:
        raise ValueError("expression must be a nonempty label of at most 64 characters")
    if not isinstance(mapping, dict) or not 1 <= len(mapping) <= 50 or any(
            not isinstance(k, str) or not k or len(k) > 64 or
            not isinstance(v, str) or not v.strip() or len(v) > 1024
            for k, v in mapping.items()):
        raise ValueError("expression_map must contain 1..50 valid label-to-FacePath entries")
    if expression not in mapping:
        raise ValueError("expression is not defined in expression_map")
    if not isinstance(dry_run, bool):
        raise ValueError("dry_run must be boolean")
    expected = args.get("expected_revision")
    if expected is not None and not ducking.valid_identifier(expected, max_length=256):
        raise ValueError("expected_revision must be a valid revision identifier")
    expected_timeline = args.get("expected_timeline_id")
    if expected_timeline is not None and not _is_live_timeline_id(expected_timeline):
        raise ValueError("expected_timeline_id must be a valid live timeline identifier")
    snapshot = await ymm4_get("/items")
    if (not isinstance(snapshot, dict) or
            ("success" in snapshot and snapshot["success"] is not True) or
            "error" in snapshot or "error_code" in snapshot or
            snapshot.get("outcome_unknown", False) is not False or
            not isinstance(snapshot.get("items"), list)):
        return {"success": False, "error_code": "ITEMS_UNAVAILABLE", "details": snapshot}
    if "count" in snapshot and (type(snapshot["count"]) is not int or
                                snapshot["count"] != len(snapshot["items"])):
        return {"success": False, "error_code": "ITEMS_INVENTORY_INCOMPLETE",
                "reported_count": snapshot["count"], "observed_count": len(snapshot["items"])}
    matches = [item for item in snapshot["items"] if isinstance(item, dict) and item.get("item_id") == item_id]
    if len(matches) != 1 or not scene_media.is_known_item_type(
            matches[0].get("type"), ("faceitem", "tachiefaceitem")):
        return {"success": False, "error_code": "FACE_ITEM_NOT_FOUND", "item_id": item_id}
    timeline_id = snapshot.get("timeline_id")
    if (("timeline_id" in snapshot or not dry_run or expected_timeline is not None) and
            not _is_live_timeline_id(timeline_id)):
        return {"success": False, "error_code": "FACE_TIMELINE_UNAVAILABLE", "item_id": item_id}
    if expected_timeline is not None and expected_timeline != timeline_id:
        return {"success": False, "error_code": "FACE_TIMELINE_CHANGED", "item_id": item_id}
    revision = matches[0].get("revision")
    if not ducking.valid_identifier(revision, max_length=256):
        return {"success": False, "error_code": "FACE_REVISION_UNAVAILABLE", "item_id": item_id}
    if expected is not None and expected != revision:
        return {"success": False, "error_code": "REVISION_CONFLICT", "item_id": item_id}
    result = {"success": True, "dry_run": dry_run, "item_id": item_id,
              "expression": expression, "face_path": mapping[expression], "revision": revision}
    if timeline_id is not None:
        result["timeline_id"] = timeline_id
    if dry_run:
        return result
    unknown = {"success": False, "error_code": "EXPRESSION_OUTCOME_UNKNOWN",
               "item_id": item_id, "outcome_unknown": True}
    payload = {"item_id": item_id, "expected_revision": revision, "FacePath": mapping[expression],
               "require_face_path_readback": True, "expected_timeline_id": timeline_id}
    try:
        changed = await ymm4_post("/items/face/param", payload)
    except (httpx.HTTPError, ValueError) as exc:
        return {**unknown, "error": str(exc)}
    if (isinstance(changed, dict) and changed.get("success") is False and
            changed.get("outcome_unknown", False) is False and
            (changed.get("changed") is False or
             ("changed" not in changed and changed.get("outcome_unknown") is False))):
        return {"success": False, "error_code": "EXPRESSION_UPDATE_FAILED",
                "item_id": item_id, "details": changed}
    if (not isinstance(changed, dict) or changed.get("success") is not True or
            "error" in changed or changed.get("error_code") is not None or
            changed.get("item_id") != item_id or changed.get("changed") is not True or
            changed.get("outcome_unknown") is not False or
            changed.get("timeline_id") != timeline_id or
            changed.get("face_path") != mapping[expression] or
            changed.get("results") != ["FacePath=OK"] or
            not ducking.valid_identifier(changed.get("revision"), max_length=256) or
            changed["revision"] == revision):
        return {**unknown, "details": changed}
    return {**result, "dry_run": False, "revision": changed["revision"],
            "verified": True, "host_result": changed}


async def jump_tachie(args: dict) -> dict:
    return await _tachie_reaction(args, shake=False)


async def shake_tachie(args: dict) -> dict:
    return await _tachie_reaction(args, shake=True)


def _tachie_axis_keys(report, item_id, revision, prop, timeline_id, item_start, *, require_absolute):
    if (not isinstance(report, dict) or report.get("success") is not True or
            "error" in report or "error_code" in report or
            report.get("outcome_unknown", False) is not False or
            report.get("item_id") != item_id or report.get("revision") != revision or
            report.get("timeline_id") != timeline_id or
            not isinstance(report.get("animations"), list)):
        return None
    animations = [animation for animation in report["animations"]
                  if isinstance(animation, dict) and animation.get("prop") == prop]
    if len(animations) != 1 or not isinstance(animations[0].get("keyframes"), list):
        return None
    keys = animations[0]["keyframes"]
    for key in keys:
        if (not isinstance(key, dict) or type(key.get("at")) is not int or
                not 0 <= key["at"] <= MAX_FRAME - item_start):
            return None
        if require_absolute or "absolute_frame" in key:
            absolute = key.get("absolute_frame")
            if type(absolute) is not int or absolute != item_start + key["at"]:
                return None
    return keys


def _tachie_position_matches(observed: float, requested: float) -> bool:
    if observed == requested:
        return True
    try:
        # A YMM4 position animation can store Single instead of Double.
        return struct.pack("!f", observed) == struct.pack("!f", requested)
    except OverflowError:
        return False


def _tachie_inventory(snapshot):
    if (not isinstance(snapshot, dict) or snapshot.get("success", True) is not True or
            "error" in snapshot or "error_code" in snapshot or
            snapshot.get("outcome_unknown", False) is not False or
            not isinstance(snapshot.get("items"), list)):
        return None
    items = snapshot["items"]
    count = snapshot.get("count", len(items))
    if type(count) is not int or count != len(items) or any(not isinstance(item, dict) for item in items):
        return None
    return items


def _tachie_voice_item(items, voice_id):
    matches = [item for item in items if item.get("item_id") == voice_id]
    if len(matches) == 1 and scene_media.is_known_item_type(matches[0].get("type"), ("voiceitem",)):
        return matches[0]
    return None


async def _tachie_voice_timing_issue(timeline_id, voice_id, voice_frame):
    try:
        snapshot = await ymm4_get("/items")
    except (httpx.HTTPError, ValueError) as exc:
        return {"error_code": "TACHIE_VOICE_TIMING_UNAVAILABLE", "error": str(exc)}
    items = _tachie_inventory(snapshot)
    if items is None or not _is_live_timeline_id(snapshot.get("timeline_id")):
        return {"error_code": "TACHIE_VOICE_TIMING_UNAVAILABLE"}
    if snapshot["timeline_id"] != timeline_id:
        return {"error_code": "TACHIE_TIMELINE_CHANGED"}
    voice = _tachie_voice_item(items, voice_id)
    if voice is None or type(voice.get("frame")) is not int or voice["frame"] != voice_frame:
        return {"error_code": "TACHIE_VOICE_TIMING_CHANGED", "voice_item_id": voice_id}
    return None


async def _tachie_reaction(args: dict, *, shake: bool) -> dict:
    """Plan a bounded reaction on an untouched axis, then verify the applied points."""
    action_name = "shake_tachie" if shake else "jump_tachie"
    prop = "X" if shake else "Y"
    distance_name = "shake_distance" if shake else "jump_height"
    item_id = args.get("item_id")
    if not isinstance(item_id, str) or not item_id.strip():
        raise ValueError(f"{action_name} requires item_id")
    at = integer(args.get("at", 0), "at")
    voice_id = args.get("voice_item_id")
    if voice_id is not None and (not isinstance(voice_id, str) or not voice_id.strip()):
        raise ValueError("voice_item_id must be a nonempty string")
    duration = integer(args.get("duration_frames", 12), "duration_frames", 4 if shake else 2, 120)
    distance = finite_number(args.get(distance_name, 30 if shake else 40), distance_name)
    if not 0 < distance <= 500:
        raise ValueError(f"{distance_name} must be in (0, 500]")
    dry_run = args.get("dry_run", True)
    if not isinstance(dry_run, bool):
        raise ValueError("dry_run must be boolean")
    expected = args.get("expected_revision")
    if expected is not None and (not isinstance(expected, str) or not expected):
        raise ValueError("expected_revision must be a nonempty string")
    expected_timeline = args.get("expected_timeline_id")
    if expected_timeline is not None and not _is_live_timeline_id(expected_timeline):
        raise ValueError("expected_timeline_id must be a valid live timeline identifier")
    snapshot = await ymm4_get("/items")
    items = _tachie_inventory(snapshot)
    if items is None:
        return {"success": False, "error_code": "ITEMS_UNAVAILABLE", "details": snapshot}
    matches = [item for item in items if item.get("item_id") == item_id]
    if len(matches) != 1 or not scene_media.is_known_item_type(matches[0].get("type"), ("tachieitem",)):
        return {"success": False, "error_code": "TACHIE_ITEM_NOT_FOUND"}
    timeline_id = snapshot.get("timeline_id")
    if (("timeline_id" in snapshot or not dry_run or expected_timeline is not None) and
            not _is_live_timeline_id(timeline_id)):
        return {"success": False, "error_code": "TACHIE_TIMELINE_UNAVAILABLE"}
    if expected_timeline is not None and expected_timeline != timeline_id:
        return {"success": False, "error_code": "TACHIE_TIMELINE_CHANGED"}
    item = matches[0]
    item_start = integer(item.get("frame"), "tachie frame")
    voice_frame = None
    if voice_id is not None:
        voice = _tachie_voice_item(items, voice_id)
        if voice is None:
            return {"success": False, "error_code": "VOICE_ITEM_NOT_FOUND"}
        voice_frame = integer(voice.get("frame"), "voice frame")
        at = integer(voice_frame - item_start + at, "reaction at")
    revision = item.get("revision")
    if not isinstance(revision, str) or not revision:
        return {"success": False, "error_code": "TACHIE_REVISION_UNAVAILABLE"}
    if expected is not None and expected != revision:
        return {"success": False, "error_code": "REVISION_CONFLICT"}
    length = integer(item.get("length"), "tachie length", 1)
    if at + duration >= length or item_start + at + duration > MAX_FRAME:
        return {"success": False, "error_code": "JUMP_OUTSIDE_ITEM"}
    key_path = f"/items/keyframes?item_id={quote(item_id, safe='')}&prop={prop}"
    state = await ymm4_get(key_path)
    keys = _tachie_axis_keys(state, item_id, revision, prop, timeline_id, item_start,
                             require_absolute=not dry_run)
    if keys is None:
        return {"success": False, "error_code": "TACHIE_KEYFRAMES_UNAVAILABLE", "details": state}
    if (len(keys) != 1 or not isinstance(keys[0], dict) or
            type(keys[0].get("at")) is not int or keys[0]["at"] != 0):
        return {"success": False, "error_code": f"TACHIE_HAS_EXISTING_{prop}_KEYFRAMES"}
    baseline = finite_number(keys[0].get("value"), f"baseline {prop}")
    if baseline - distance == baseline or (shake and baseline + distance == baseline):
        return {"success": False, "error_code": "TACHIE_REACTION_DISTANCE_UNREPRESENTABLE"}
    points = ([{"at": at, "value": baseline},
               {"at": at + duration // 4, "value": baseline + distance},
               {"at": at + duration // 2, "value": baseline - distance},
               {"at": at + duration * 3 // 4, "value": baseline + distance},
               {"at": at + duration, "value": baseline}]
              if shake else
              [{"at": at, "value": baseline},
               {"at": at + duration // 2, "value": baseline - distance},
               {"at": at + duration, "value": baseline}])
    result = {"success": True, "dry_run": dry_run, "item_id": item_id,
              "voice_item_id": voice_id, "at": at,
              "revision": revision, "keyframes": points}
    if timeline_id is not None:
        result["timeline_id"] = timeline_id
    if dry_run:
        return result
    if state.get("supports_expected_timeline_id") is not True:
        return {"success": False, "error_code": "TACHIE_TIMELINE_GUARD_UNAVAILABLE"}
    if voice_frame is not None and state.get("supports_tachie_voice_anchor") is not True:
        return {"success": False, "error_code": "TACHIE_VOICE_GUARD_UNAVAILABLE"}
    project = await ymm4_get("/project")
    try:
        project_key = project_identity(project)
    except ValueError:
        return {"success": False, "error_code": "PROJECT_SAVE_REQUIRED", "details": project}
    if (project.get("isSaved") is not True or project.get("hasUnsavedChanges", False) is not False or
            project.get("outcome_unknown", False) is not False):
        return {"success": False, "error_code": "PROJECT_SAVE_REQUIRED", "details": project}
    if project.get("timeline_id", timeline_id) != timeline_id:
        return {"success": False, "error_code": "TACHIE_TIMELINE_CHANGED"}
    checkpoint = await ymm4_post("/edits/checkpoint", {"backup": True, "reason": f"Before tachie {'shake' if shake else 'jump'}"})
    backup_failure = {"success": False, "error_code": "TACHIE_BACKUP_REQUIRED", "details": checkpoint}
    if (not isinstance(checkpoint, dict) or "error" in checkpoint or "error_code" in checkpoint or
            checkpoint.get("outcome_unknown", False) is not False):
        return backup_failure
    backup = checkpoint.get("backup_path")
    if not is_absolute_media_path(backup) or not backup.lower().endswith(".ymmp"):
        return backup_failure
    try:
        backup_project = project_identity({"success": checkpoint.get("success"),
                                           "projectPath": checkpoint.get("project_path")})
        backup_key = project_identity({"success": True, "projectPath": backup})
    except ValueError:
        return backup_failure
    if backup_project != project_key or backup_key == project_key:
        return backup_failure
    applied = []
    if voice_frame is not None:
        issue = await _tachie_voice_timing_issue(timeline_id, voice_id, voice_frame)
        if issue is not None:
            return {"success": False, **issue, "applied": applied, "backup_path": backup}
    seen_revisions = {revision}
    for point in points:
        payload = {"item_id": item_id, "expected_revision": revision,
                   "expected_timeline_id": timeline_id, "prop": prop, "action": "set", **point}
        if voice_frame is not None:
            payload.update(action="set_tachie_voice_checked", expected_voice_item_id=voice_id,
                           expected_voice_frame=voice_frame)
        try:
            changed = await ymm4_post("/items/keyframe", payload)
        except (httpx.HTTPError, ValueError) as exc:
            return {"success": False, "error_code": "TACHIE_JUMP_OUTCOME_UNKNOWN", "error": str(exc),
                    "applied": applied, "backup_path": backup, "outcome_unknown": True}
        if (voice_frame is not None and isinstance(changed, dict) and changed.get("success") is False and
                changed.get("error_code") == "TACHIE_VOICE_TIMING_CHANGED" and
                changed.get("outcome_unknown") is False):
            return {**changed, "voice_item_id": voice_id, "applied": applied, "backup_path": backup}
        if (not isinstance(changed, dict) or changed.get("success") is not True or
                "error" in changed or "error_code" in changed or
                changed.get("outcome_unknown", False) is not False or
                changed.get("item_id") != item_id or changed.get("prop") != prop or
                changed.get("action") != "set" or type(changed.get("at")) is not int or
                changed["at"] != point["at"] or
                not ducking.valid_identifier(changed.get("revision"), max_length=256) or
                changed["revision"] in seen_revisions):
            return {"success": False, "error_code": "TACHIE_JUMP_PARTIAL", "details": changed,
                    "applied": applied, "backup_path": backup, "outcome_unknown": True}
        revision = changed["revision"]
        seen_revisions.add(revision)
        applied.append(point)
    try:
        checked = await ymm4_get(key_path)
    except (httpx.HTTPError, ValueError) as exc:
        return {"success": False, "error_code": "TACHIE_JUMP_VERIFY_UNKNOWN", "error": str(exc),
                "applied": applied, "backup_path": backup, "outcome_unknown": True}
    found = _tachie_axis_keys(checked, item_id, revision, prop, timeline_id, item_start,
                              require_absolute=True)
    expected_curve = {0: baseline}
    expected_curve.update((point["at"], point["value"]) for point in points)
    try:
        actual_curve = {key["at"]: finite_number(key.get("value"), f"{prop} value")
                        for key in (found or []) if isinstance(key, dict) and type(key.get("at")) is int}
    except (OverflowError, ValueError):
        actual_curve = {}
    if (found is None or len(found) != len(expected_curve) or actual_curve.keys() != expected_curve.keys() or
            any(not _tachie_position_matches(actual_curve[frame], value)
                or (value < baseline and actual_curve[frame] >= actual_curve[0])
                or (value > baseline and actual_curve[frame] <= actual_curve[0])
                for frame, value in expected_curve.items())):
        return {"success": False, "error_code": "TACHIE_JUMP_VERIFY_FAILED",
                "applied": applied, "backup_path": backup, "details": checked, "outcome_unknown": True}
    if voice_frame is not None:
        issue = await _tachie_voice_timing_issue(timeline_id, voice_id, voice_frame)
        if issue is not None:
            return {"success": False, **issue, "applied": applied,
                    "backup_path": backup, "outcome_unknown": True}
    return {**result, "dry_run": False, "revision": revision, "applied": applied,
            "backup_path": backup, "verified": True}


async def _read_ripple_host_state(path: str) -> dict | None:
    try:
        return await ymm4_get(path)
    except (httpx.HTTPError, ValueError, RecursionError):
        return None


async def dispatch(args: dict) -> Any:
    action = args.get("action")
    sub_action = args.get("sub_action")
    
    match action:
        case "shake_tachie":
            return await shake_tachie(args)
        case "jump_tachie":
            return await jump_tachie(args)
        case "set_expression":
            return await set_expression(args)
        case "duck_bgm":
            return await run_bgm_ducking(args)
        case "create_from_template":
            return await create_from_template(args)
        case "visual_qa":
            return await run_visual_qa(args)
        case "plan_ripple_delete":
            # Never execute a cut: this action only computes a read-only plan.
            start = integer(args.get("start_frame"), "start_frame")
            end = integer(args.get("end_frame"), "end_frame", 1)
            if end <= start:
                raise ValueError("end_frame must be greater than start_frame")
            capture = args.get("capture_evidence", False)
            if type(capture) is not bool:
                raise ValueError("capture_evidence must be boolean")
            layers = args.get("layers")
            revisions = args.get("expected_revisions")
            # A captured plan must be tied to a named project. Read the
            # identity on both sides of the inventory fetch to detect a
            # project switch while planning (best effort, not an atomic read).
            project_before = await _read_ripple_host_state("/project") if capture else None
            if capture:
                try:
                    before_identity = project_identity(project_before)
                except ValueError:
                    return {"success": False, "dry_run": True, "executable": False,
                            "error_code": "RIPPLE_PROJECT_UNAVAILABLE"}
            snapshot = await _read_ripple_host_state("/items")
            # Capturing evidence already requires an explicit count in the store.
            plan = plan_ripple_delete(snapshot, start_frame=start, end_frame=end,
                                      layers=layers, expected_revisions=revisions,
                                      require_count=not capture)
            if not plan["success"]:
                return plan
            if not capture:
                try:
                    snapshot_timeline_id(snapshot)
                except ValueError:
                    return {"success": False, "dry_run": True, "executable": False,
                            "error_code": "RIPPLE_TIMELINE_UNAVAILABLE"}
                return plan
            project_after = await _read_ripple_host_state("/project")
            try:
                after_identity = project_identity(project_after)
            except ValueError:
                return {**plan, "success": False, "executable": False,
                        "error_code": "RIPPLE_PROJECT_UNAVAILABLE"}
            if before_identity != after_identity:
                return {**plan, "success": False, "executable": False,
                        "error_code": "RIPPLE_PROJECT_CHANGED"}
            project_error = snapshot_project_error(project_before, snapshot, project_after)
            if project_error is not None:
                return {**plan, "success": False, "executable": False,
                        "error_code": project_error}
            try:
                evidence = _ripple_evidence.capture(
                    snapshot, project_info=project_after, start_frame=start,
                    end_frame=end, layers=layers, expected_revisions=revisions)
            except (ValueError, TypeError, RecursionError) as exc:
                return {**plan, "success": False, "executable": False,
                        "error_code": "RIPPLE_EVIDENCE_UNAVAILABLE",
                        "message": str(exc)}
            return {**plan, **evidence}
        case "verify_ripple_delete":
            if "plan_id" in args:
                # The original pre-edit snapshot and cut parameters are owned
                # by the server, not supplied by the client at verification.
                if any(key in args for key in (
                        "before_snapshot", "start_frame", "end_frame",
                        "layers", "expected_revisions")):
                    raise ValueError("plan_id cannot override captured evidence")
                record = _ripple_evidence.lookup(args["plan_id"])
                if record is None:
                    return {"success": False, "passed": False,
                            "error_code": "RIPPLE_EVIDENCE_UNAVAILABLE"}
                project_before = await _read_ripple_host_state("/project")
                try:
                    before_identity = project_identity(project_before)
                except ValueError:
                    return {"success": False, "passed": False,
                            "error_code": "RIPPLE_PROJECT_UNAVAILABLE"}
                if before_identity != record.project_path:
                    return {"success": False, "passed": False,
                            "error_code": "RIPPLE_PROJECT_CHANGED"}
                try:
                    active_timeline = snapshot_timeline_id(project_before)
                except ValueError:
                    return {"success": False, "passed": False,
                            "error_code": "RIPPLE_TIMELINE_UNAVAILABLE"}
                if active_timeline != record.timeline_id:
                    return {"success": False, "passed": False,
                            "error_code": ("RIPPLE_TIMELINE_UNAVAILABLE"
                                           if None in (active_timeline, record.timeline_id)
                                           else "RIPPLE_TIMELINE_CHANGED")}
                settings_error = check_captured_video_settings(project_before, record.video_settings)
                if settings_error is not None:
                    return settings_error
                after = await _read_ripple_host_state("/items")
                if after is None:
                    return {"success": False, "passed": False,
                            "error_code": "RIPPLE_AFTER_SNAPSHOT_INVALID"}
                project_after = await _read_ripple_host_state("/project")
                try:
                    after_identity = project_identity(project_after)
                except ValueError:
                    return {"success": False, "passed": False,
                            "error_code": "RIPPLE_PROJECT_UNAVAILABLE"}
                if before_identity != after_identity:
                    return {"success": False, "passed": False,
                            "error_code": "RIPPLE_PROJECT_CHANGED"}
                project_error = snapshot_project_error(project_before, after, project_after)
                if project_error is not None:
                    return {"success": False, "passed": False,
                            "error_code": project_error}
                return _ripple_evidence.verify(record, after, project_info=project_after)
            # Legacy caller-provided inventory remains available but cannot
            # establish the provenance of the before state.
            start = integer(args.get("start_frame"), "start_frame")
            end = integer(args.get("end_frame"), "end_frame", 1)
            if end <= start:
                raise ValueError("end_frame must be greater than start_frame")
            before = args.get("before_snapshot")
            if not isinstance(before, dict):
                raise ValueError("verify_ripple_delete requires before_snapshot or plan_id")
            after = await _read_ripple_host_state("/items")
            return verify_ripple_result(before, after, start_frame=start, end_frame=end,
                                        layers=args.get("layers"),
                                        expected_revisions=args.get("expected_revisions"))
        case "verify_items":
            expected = validate_expected_items(args.get("expected"))
            snapshot = await ymm4_get("/items")
            return verify_items(snapshot, expected)
        case "get_info":
            match sub_action:
                case "status": return await ymm4_get("/status")
                case "characters": return await ymm4_get("/characters")
                case "capabilities": return await ymm4_get("/capabilities")
                case "project": return await ymm4_get("/project")
                case "items": return await ymm4_get("/items")
                case "missing_assets":
                    return await asset_qa.inspect_timeline_assets(await ymm4_get("/items"), ymm4_get)
                case "scenes":
                    ranges = args.get("scene_ranges")
                    # Validate before reading the host snapshot.
                    scenes.index([], ranges)
                    snapshot = await ymm4_get("/items")
                    if not isinstance(snapshot, dict) or snapshot.get("success") is False or "error" in snapshot:
                        return snapshot
                    if not isinstance(snapshot.get("items"), list):
                        return {"success": False, "error_code": "ITEMS_UNAVAILABLE"}
                    return scene_media.with_coverage(scenes.index(snapshot.get("items"), ranges))
                case "audio_qa":
                    path = args.get("path")
                    if not is_absolute_media_path(path):
                        raise ValueError("audio_qa path must be an absolute file path")
                    q = f"/media/audio-qa?path={quote(path.strip(), safe='')}"
                    if "min_silence_seconds" in args:
                        seconds = finite_number(args["min_silence_seconds"], "min_silence_seconds")
                        if not 0.1 <= seconds <= 60:
                            raise ValueError("min_silence_seconds must be in 0.1..60")
                        q += f"&min_silence_seconds={seconds:g}"
                    return await ymm4_get(q)
                case "media":
                    path = args.get("path")
                    if not is_absolute_media_path(path):
                        raise ValueError("media path must be an absolute file path")
                    return await ymm4_get(f"/media/info?path={quote(path.strip(), safe='')}")
                case "assets":
                    directory = args.get("directory")
                    if not is_absolute_media_path(directory):
                        raise ValueError("directory must be an absolute path")
                    params = [f"directory={quote(directory.strip(), safe='')}"]
                    if "query" in args:
                        query = args["query"]
                        if not isinstance(query, str) or len(query) > 256:
                            raise ValueError("query must be a string of at most 256 characters")
                        params.append(f"query={quote(query, safe='')}")
                    for flag in ("recursive", "hash"):
                        if flag in args:
                            if not isinstance(args[flag], bool):
                                raise ValueError(f"{flag} must be boolean")
                            params.append(f"{flag}={str(args[flag]).lower()}")
                    if "max_results" in args:
                        integer(args["max_results"], "max_results", 1, 500)
                        params.append(f"max_results={args['max_results']}")
                    include_usage = args.get("include_usage", False)
                    if not isinstance(include_usage, bool):
                        raise ValueError("include_usage must be boolean")
                    unused_only = args.get("unused_only", False)
                    if not isinstance(unused_only, bool) or (unused_only and not include_usage):
                        raise ValueError("unused_only requires include_usage=true and must be boolean")
                    result = await ymm4_get("/media/assets?" + "&".join(params))
                    if not include_usage or not isinstance(result, dict) or result.get("success") is not True:
                        return result
                    if ("error" in result or "error_code" in result or
                            result.get("outcome_unknown", False) is not False):
                        return {"success": False, "error_code": "ASSETS_UNAVAILABLE", "details": result}
                    snapshot = await ymm4_get("/items")
                    problem = asset_qa.inventory_error(snapshot)
                    if problem is not None:
                        return problem
                    used = {}
                    unknown_media = False
                    for item in snapshot["items"]:
                        path = item.get("source_path")
                        kind = item.get("type")
                        if is_absolute_media_path(path):
                            used.setdefault(asset_qa.source_path_key(path), []).append(item.get("item_id"))
                        elif (not scene_media.is_valid_item_type_name(kind)
                              or scene_media.is_known_item_type(kind, ("videoitem", "audioitem", "imageitem"))):
                            unknown_media = True
                    assets = result.get("assets")
                    if not isinstance(assets, list):
                        return {"success": False, "error_code": "ASSETS_UNAVAILABLE", "details": result}
                    for asset in assets:
                        if not isinstance(asset, dict) or not is_absolute_media_path(asset.get("path")):
                            return {"success": False, "error_code": "ASSETS_UNAVAILABLE", "details": result}
                        asset["used_by_item_ids"] = used.get(asset_qa.source_path_key(asset["path"]), [])
                        asset["in_use"] = True if asset["used_by_item_ids"] else None if unknown_media else False
                    result["usage_complete"] = not unknown_media
                    if unused_only:
                        if unknown_media:
                            return {"success": False, "error_code": "ASSET_USAGE_UNVERIFIED",
                                    "error": "種類または素材パスを確認できない項目があるため、未使用の素材を特定できません"}
                        result["assets"] = [asset for asset in assets if asset["in_use"] is False]
                        result["unused_only"] = True
                    return result
                case "effects_list": return await ymm4_get("/effects/list")
                case "effect_metadata":
                    name = args.get("name")
                    if not isinstance(name, str) or not name.strip():
                        raise ValueError("effect_metadata requires name")
                    return await ymm4_get(f"/effects/describe?name={quote(name.strip(), safe='')}")
                case "selection": return await ymm4_get("/selection")
                case "commands": return await ymm4_get("/commands")
                case "position": return await ymm4_get("/preview/position")
                case "effects":
                    q = []
                    if "item_id" in args: q.append(f"item_id={quote(str(args['item_id']), safe='')}")
                    if "frame" in args: q.append(f"frame={args['frame']}")
                    if "layer" in args: q.append(f"layer={args['layer']}")
                    qs = ("?" + "&".join(q)) if q else ""
                    return await ymm4_get(f"/items/effects{qs}")
                case "keyframes":
                    q = []
                    if "item_id" in args: q.append(f"item_id={quote(str(args['item_id']), safe='')}")
                    if "frame" in args: q.append(f"frame={args['frame']}")
                    if "layer" in args: q.append(f"layer={args['layer']}")
                    if "prop" in args: q.append(f"prop={quote(str(args['prop']), safe='')}")
                    qs = ("?" + "&".join(q)) if q else ""
                    return await ymm4_get(f"/items/keyframes{qs}")
                case "jobs": return await ymm4_get("/jobs")
                case "decoded_export_qa":
                    return await asyncio.to_thread(
                        decoded_media_qa.inspect, args.get("path"),
                        require_audio=args.get("require_audio", True),
                        sample_seconds=args.get("sample_seconds", 8),
                        full_decode=args.get("full_decode", False),
                        **({"full_signal_scan": args["full_signal_scan"]}
                           if "full_signal_scan" in args else {}),
                        **{key: args[key] for key in (
                            "expected_duration_seconds", "duration_tolerance_seconds",
                            "expected_width", "expected_height", "expected_fps",
                            "fps_tolerance", "expected_audio_sample_rate",
                            "expected_audio_channels", "expected_video_streams",
                            "expected_audio_streams", "require_tracks_to_end",
                            "expected_video_codec", "expected_audio_codec",
                            "max_black_seconds", "max_silence_seconds",
                            "max_freeze_seconds", "require_audio_peak_metrics",
                            "expected_video_frames", "min_audio_peak_dbfs",
                            "max_audio_peak_dbfs", "max_stereo_imbalance_db",
                            "min_integrated_lufs", "max_integrated_lufs",
                            "max_true_peak_dbtp")
                           if key in args})
                case "export_qa":
                    path = args.get("path")
                    if not is_absolute_media_path(path) or not path.strip().lower().endswith(".mp4"):
                        raise ValueError("export_qa path must be an absolute .mp4 file path")
                    q = [f"path={quote(path.strip(), safe='')}"]
                    for key, lower, upper, strict in (("expected_duration_seconds", 0, None, True),
                                                      ("duration_tolerance_seconds", 0, 60, False),
                                                      ("expected_fps", 0, 240, True),
                                                      ("fps_tolerance", 0, 10, False)):
                        if key in args:
                            value = finite_number(args[key], key)
                            if (value <= lower if strict else value < lower) or (upper is not None and value > upper):
                                raise ValueError(f"{key} is out of range")
                            q.append(f"{key}={value:g}")
                    for key, lower, upper in (("expected_width", 1, 16384),
                                              ("expected_height", 1, 16384),
                                              ("expected_audio_sample_rate", 8000, 384000),
                                              ("expected_audio_channels", 1, 8)):
                        if key in args:
                            integer(args[key], key, lower, upper)
                            q.append(f"{key}={args[key]}")
                    if "require_audio" in args:
                        if not isinstance(args["require_audio"], bool):
                            raise ValueError("require_audio must be boolean")
                        q.append(f"require_audio={str(args['require_audio']).lower()}")
                    return await ymm4_get("/media/export-qa?" + "&".join(q))
                case "job":
                    job_id = args.get("job_id")
                    if not job_id_ok(job_id):
                        raise ValueError("job_id is invalid")
                    return await ymm4_get(f"/jobs/{job_id}")
                case "edit_state": return await ymm4_get("/edits/state")
                case "checkpoints":
                    checkpoint_id = args.get("checkpoint_id")
                    if checkpoint_id is None:
                        return await ymm4_get("/edits/checkpoints")
                    if not editplan.checkpoint_id_ok(checkpoint_id):
                        raise ValueError("checkpoint_id is invalid")
                    return await ymm4_get(f"/edits/checkpoints/{checkpoint_id}")
                case _: raise ValueError(f"Unknown sub_action for get_info: {sub_action}")

        case "control":
            match sub_action:
                case "play": return await ymm4_post("/playback/play")
                case "stop": return await ymm4_post("/playback/stop")
                case "save": return await ymm4_post("/project/save")
                case "open":
                    body = {"path": validate_project_path(args, must_exist=False)}
                    if "force" in args:
                        if not isinstance(args["force"], bool):
                            raise ValueError("force must be boolean")
                        body["force"] = args["force"]
                    return await ymm4_post("/project/open", body)
                case "save_as":
                    body = {"path": validate_project_path(args, must_exist=False)}
                    if "overwrite" in args:
                        if not isinstance(args["overwrite"], bool):
                            raise ValueError("overwrite must be boolean")
                        body["overwrite"] = args["overwrite"]
                    return await ymm4_post("/project/save-as", body)
                case "export":
                    parsed = validate_export_request(args)
                    body = {
                        "path": parsed["output_path"],
                        "format": parsed["format"],
                        "overwrite": parsed["overwrite"],
                        "timeout_seconds": parsed["timeout_seconds"],
                    }
                    if parsed["idempotency_key"]:
                        body["idempotency_key"] = parsed["idempotency_key"]
                    return await ymm4_post("/project/export", body)
                case "cancel_job":
                    job_id = args.get("job_id")
                    if not job_id_ok(job_id):
                        raise ValueError("job_id is invalid")
                    return await ymm4_post(f"/jobs/{job_id}/cancel")
                case "resume_job":
                    job_id = args.get("job_id")
                    if not job_id_ok(job_id):
                        raise ValueError("job_id is invalid")
                    return await ymm4_post(f"/jobs/{job_id}/resume")
                case "checkpoint":
                    body = {}
                    reason = editplan.parse_reason(args)
                    if reason is not None:
                        body["reason"] = reason
                    if "backup" in args:
                        if not isinstance(args["backup"], bool):
                            raise ValueError("backup must be boolean")
                        body["backup"] = args["backup"]
                    return await ymm4_post("/edits/checkpoint", body)
                case "rollback":
                    checkpoint_id = args.get("checkpoint_id")
                    if not editplan.checkpoint_id_ok(checkpoint_id):
                        raise ValueError("checkpoint_id is invalid")
                    restore_backup = args.get("restore_backup", False)
                    confirmed = args.get("confirm_restore_backup", False)
                    if not isinstance(restore_backup, bool) or not isinstance(confirmed, bool):
                        raise ValueError("restore_backup and confirm_restore_backup must be boolean")
                    if restore_backup:
                        if not confirmed:
                            return {"success": False, "error_code": "RESTORE_CONFIRMATION_REQUIRED"}
                        return await restore_checkpoint_backup(checkpoint_id)
                    if confirmed:
                        raise ValueError("confirm_restore_backup requires restore_backup=true")
                    return await ymm4_post("/edits/rollback", {"checkpoint_id": checkpoint_id})
                # YMM4内部コマンドをトリガー（UIメニュー限定機能を直接実行）
                case "undo": return await ymm4_post("/command", {"name": "UndoCommand"})
                case "redo": return await ymm4_post("/command", {"name": "RedoCommand"})
                case "split": return await ymm4_post("/command", {"name": "SplitItemCommand", "target": "ActiveTimeline"})
                case "align": return await ymm4_post("/command", {"name": "AlignItemsCommand", "target": "ActiveTimeline"})
                case _: raise ValueError(f"Unknown sub_action for control: {sub_action}")

        case "add_item":
            payload = {}
            if "text" in args: payload["text"] = args["text"]
            if "character" in args: payload["character"] = args["character"]
            if "frame" in args: payload["frame"] = args["frame"]
            if "layer" in args: payload["layer"] = args["layer"]
            if "length" in args: payload["length"] = args["length"]
            if "path" in args: payload["path"] = args["path"]
            for key in ("frame", "layer"):
                if key in payload: integer(payload[key], key)
            if "length" in payload: integer(payload["length"], "length", 1)
            if sub_action == "image" and "length" not in payload:
                raise ValueError("image requires length")
            if sub_action in ("video", "audio", "image") and not isinstance(payload.get("path"), str):
                raise ValueError("media requires path")

            match sub_action:
                case "video" | "audio" | "image": return await ymm4_post(f"/items/{sub_action}", payload, timeout=120.0)
                case "text": return await ymm4_post("/items/text", payload)
                case "voice": return await ymm4_post("/items/voice", payload, timeout=120.0)
                case "tachie": return await ymm4_post("/items/tachie", payload)
                case "face": return await ymm4_post("/items/face", payload)
                case _: raise ValueError(f"Unknown sub_action for add_item: {sub_action}")

        case "edit_item":
            # Reject malformed coordinates before a mutating request reaches YMM4.  Delete's
            # historical -1 selector means "not specified", so it remains supported there.
            selector_minimum = -1 if sub_action == "delete" else 0
            for key in ("frame", "layer"):
                if key in args:
                    integer(args[key], key, selector_minimum)
            if "layers" in args:
                if not isinstance(args["layers"], list) or len(args["layers"]) > 1000:
                    raise ValueError("layers must be an array of at most 1000 layer numbers")
                for index, layer in enumerate(args["layers"]):
                    integer(layer, f"layers[{index}]")

            match sub_action:
                case "face_param":
                    if "expected_revision" in args and not args.get("item_id"):
                        raise ValueError("expected_revision を使う場合は item_id も指定してください")
                    require_edit_target(args)
                    params = args.get("params")
                    if not isinstance(params, dict) or not params or len(params) > 50:
                        raise ValueError("params must be an object with 1 to 50 face properties")
                    if any(key in {"frame", "layer", "item_id", "expected_revision"} for key in params):
                        raise ValueError("params cannot contain target selector fields")
                    payload = dict(params)
                    if "frame" in args: payload["frame"] = args["frame"]
                    if "layer" in args: payload["layer"] = args["layer"]
                    if "item_id" in args: payload["item_id"] = args["item_id"]
                    if "expected_revision" in args: payload["expected_revision"] = args["expected_revision"]
                    return await ymm4_post("/items/face/param", payload)
                case "property":
                    if "expected_revision" in args and not args.get("item_id"):
                        raise ValueError("expected_revision を使う場合は item_id も指定してください")
                    require_edit_target(args)
                    payload = {
                        "frame": args.get("frame", 0),
                        "layer": args.get("layer", 0),
                        "prop": args.get("prop", ""),
                        "value": str(args.get("value", "")),
                    }
                    if "item_id" in args: payload["item_id"] = args["item_id"]
                    if "expected_revision" in args: payload["expected_revision"] = args["expected_revision"]
                    return await ymm4_post("/items/prop", payload)
                case "effect":
                    require_edit_target(args, item_id_allowed=False)
                    return await ymm4_post("/items/effect", {
                        "frame": args.get("frame", 0), 
                        "layer": args.get("layer", 0), 
                        "effect": args.get("effect", "")
                    })
                case "delete":
                    if "expected_revision" in args and not args.get("item_id"):
                        raise ValueError("expected_revision を使う場合は item_id も指定してください")
                    payload = {}
                    if "item_id" in args: payload["item_id"] = args["item_id"]
                    if "expected_revision" in args: payload["expected_revision"] = args["expected_revision"]
                    if "frame" in args and args["frame"] != -1: payload["frame"] = args["frame"]
                    if "layer" in args and args["layer"] != -1: payload["layer"] = args["layer"]
                    if "layers" in args: payload["layers"] = args["layers"]
                    return await ymm4_post("/items/delete", payload)
                case "duration":
                    return await ymm4_post("/timeline/duration", {
                        "frames": integer(args.get("frames", 0), "frames", 1),
                    })
                case "move":
                    if not isinstance(args.get("filename"), str) or not args["filename"].strip():
                        raise ValueError("move requires a non-empty filename")
                    payload = {"filename": args.get("filename", ""),
                               "frame": integer(args.get("frame", 0), "frame")}
                    if "length" in args:
                        payload["length"] = integer(args["length"], "length", 1)
                    return await ymm4_post("/items/move", payload)
                case "select":
                    if args.get("clear") is not True:
                        require_edit_target(args, partial=True)
                    payload = {}
                    if "item_id" in args: payload["item_id"] = args["item_id"]
                    if "frame" in args: payload["frame"] = args["frame"]
                    if "layer" in args: payload["layer"] = args["layer"]
                    if args.get("clear"): payload["clear"] = True
                    return await ymm4_post("/items/select", payload)
                case "resolve_overlaps":
                    payload = {}
                    if "gap" in args: payload["gap"] = integer(args["gap"], "gap")
                    if "layers" in args: payload["layers"] = args["layers"]
                    return await ymm4_post("/timeline/resolve-overlaps", payload)
                case "shift":
                    payload = {
                        "fromFrame": integer(args.get("from_frame", 0), "from_frame"),
                        "delta": integer(args.get("delta", 0), "delta", -MAX_FRAME),
                    }
                    if "layers" in args: payload["layers"] = args["layers"]
                    return await ymm4_post("/timeline/shift", payload)
                case "keyframe":
                    if "expected_revision" in args and not args.get("item_id"):
                        raise ValueError("expected_revision を使う場合は item_id も指定してください")
                    require_edit_target(args)
                    payload = {
                        "prop": args.get("prop", ""),
                        "action": args.get("keyframe_action", "set"),
                    }
                    if "item_id" in args: payload["item_id"] = args["item_id"]
                    if "expected_revision" in args: payload["expected_revision"] = args["expected_revision"]
                    if "frame" in args: payload["frame"] = args["frame"]
                    if "layer" in args: payload["layer"] = args["layer"]
                    if "at" in args: payload["at"] = integer(args["at"], "at")
                    elif "keyframe" in args: payload["at"] = integer(args["keyframe"], "keyframe")
                    if payload["action"] == "set":
                        if "value" not in args:
                            raise ValueError("keyframe set には value が必要です")
                        payload["value"] = finite_number(args["value"], "value")
                    return await ymm4_post("/items/keyframe", payload)
                case _: raise ValueError(f"Unknown sub_action for edit_item: {sub_action}")

        case "validate" | "qa_gate":
            snapshot = await ymm4_get("/items")
            inventory_error = quality_guard.timeline_inventory_error(snapshot)
            if inventory_error is not None:
                if isinstance(snapshot, dict) and snapshot.get("success") is False:
                    return {**snapshot, "passed": False}
                return {**inventory_error, "passed": False}
            if snapshot.get("outcome_unknown", False) is not False:
                return {"success": False, "passed": False,
                        "error_code": "ITEMS_UNAVAILABLE", "details": snapshot}
            timeline_id = snapshot.get("timeline_id")
            if "timeline_id" in snapshot and not editing.valid_live_timeline_id(timeline_id):
                return {"success": False, "passed": False,
                        "error_code": "QA_TIMELINE_ID_UNAVAILABLE" if action == "qa_gate"
                                      else "TIMELINE_ID_UNAVAILABLE",
                        "error": "検査対象のタイムラインを確認できません"}
            qa = validate_timeline(snapshot.get("items"), args.get("expected"), args.get("duration"),
                                   args.get("include_gaps", True), args.get("subtitle_layers"),
                                   args.get("subtitle_timing_tolerance_frames", 0))
            if timeline_id is not None:
                qa["timeline_id"] = timeline_id
            if action == "validate":
                return qa
            # Validate the snapshot before it can support a pass or be sent
            # to supplemental checks. Preserve standalone structural failures
            # with their diagnostics even when a reported item is malformed.
            has_supplemental_checks = any(option in args for option in (
                "scene_check", "visual_check", "audio_check", "export_check",
                "assets_check", "decoded_export_check"))
            try:
                if qa["passed"] or has_supplemental_checks:
                    snapshot_hash = quality_guard.validated_snapshot_hash(snapshot["items"])
                else:
                    snapshot_hash = editplan.snapshot_hash(snapshot["items"])
            except (ValueError, RecursionError) as exc:
                return {"success": False, "passed": False,
                        "error_code": "QA_SNAPSHOT_VERIFY_UNKNOWN",
                        "error": str(exc), "details": qa}
            checks, criteria = {}, {}
            if "scene_check" in args:
                checks["scene"] = scene_qa.inspect(snapshot["items"], args["scene_check"])
                criteria["scene"] = args["scene_check"]
            for name, option, task in (("visual", "visual_check", "visual_qa"),
                                       ("audio", "audio_check", "audio_qa"),
                                       ("export", "export_check", "export_qa"),
                                       ("assets", "assets_check", None)):
                if option not in args:
                    continue
                config = args[option]
                allowed = ({"start_frame", "end_frame", "scene_id", "scene_ranges", "step_frames", "min_static_frames", "black_as_error", "white_as_error"}
                           if name == "visual" else {"path", "min_silence_seconds"} if name == "audio" else
                           {"path", "expected_duration_seconds", "duration_tolerance_seconds", "expected_fps",
                            "fps_tolerance", "expected_width", "expected_height", "expected_audio_sample_rate",
                            "expected_audio_channels", "require_audio"} if name == "export" else set())
                if not isinstance(config, dict) or set(config) - allowed or \
                        (("end_frame" not in config and "scene_id" not in config) if name == "visual"
                         else "path" not in config if name in {"audio", "export"} else bool(config)):
                    raise ValueError(f"{option} requires a valid configuration")
                criteria[name] = config
                report = await (asset_qa.inspect_timeline_assets(snapshot, ymm4_get) if name == "assets" else
                                run_visual_qa(config, expected_timeline_id=timeline_id) if name == "visual" else
                                dispatch({"action": "get_info", "sub_action": task, **config}))
                if not editing.qa_result_confirmed(report):
                    return {"success": False, "passed": False, "error_code": "QA_CHECK_FAILED",
                            "check": name, "details": report}
                if name == "assets":
                    report = asset_qa.report(report)
                checks[name] = report
            if "decoded_export_check" in args:
                config = args["decoded_export_check"]
                if not isinstance(config, dict) or "path" not in config or \
                        set(config) - {"path", "require_audio", "sample_seconds", "full_decode",
                                       "full_signal_scan",
                                       "require_tracks_to_end", "expected_duration_seconds", "duration_tolerance_seconds",
                                       "expected_width", "expected_height", "expected_fps",
                                       "fps_tolerance", "expected_audio_sample_rate",
                                       "expected_audio_channels", "expected_video_streams",
                                       "expected_video_codec", "expected_audio_codec",
                                       "max_black_seconds", "max_silence_seconds",
                                       "max_freeze_seconds", "require_audio_peak_metrics",
                                       "expected_video_frames", "min_audio_peak_dbfs",
                                       "max_audio_peak_dbfs", "max_stereo_imbalance_db",
                                       "expected_audio_streams",
                                       "min_integrated_lufs", "max_integrated_lufs",
                                       "max_true_peak_dbtp"}:
                    raise ValueError("decoded_export_check requires path and supported options")
                criteria["decoded_export"] = config
                report = await dispatch({"action": "get_info", "sub_action": "decoded_export_qa", **config})
                if not editing.qa_result_confirmed(report):
                    return {"success": False, "passed": False, "error_code": "QA_CHECK_FAILED",
                            "check": "decoded_export", "details": report}
                checks["decoded_export"] = report
            if checks:
                conflict = await quality_guard.verify_snapshot(ymm4_get, snapshot["items"],
                                                               initial_inventory=snapshot)
                if conflict is not None:
                    return {**conflict, "passed": False,
                            "error_code": "QA_" + conflict["error_code"]}
                qa = combine_qa_reports(qa, checks, criteria)
            qa["snapshot_hash"] = snapshot_hash
            return evaluate_qa_gate(
                qa, args.get("qa_history"), max_repairs=args.get("max_repairs", 3),
                repeat_limit=args.get("repeat_limit", 2), elapsed_seconds=args.get("elapsed_seconds", 0),
                max_seconds=args.get("max_seconds"), api_calls=args.get("api_calls", 0),
                max_api_calls=args.get("max_api_calls"))

        case "add_script":
            return await run_script(args)

        case "plan_edit":
            if args.get("dry_run", True) is not True:
                raise ValueError("plan_edit is always dry_run; use apply_edit to edit")
            return await run_edit_plan(args, dry_run=True)

        case "apply_edit":
            return await run_edit_plan(args, dry_run=bool(args.get("dry_run", False)))

        case "reconcile_edit":
            if args.get("dry_run") is True:
                raise ValueError("reconcile_edit does not support dry_run; use plan_edit to preview")
            return await run_edit_plan(args, dry_run=False)

        case _:
            raise ValueError(f"Unknown action: {action}")


def _script_append_start(plan: dict, args: dict, items: list) -> int | dict:
    frame = args.get("start_frame", 0)
    gap = args.get("gap", 0)
    layers = {line["layer"] for line in plan["details"]}
    try:
        for item in items:
            if not isinstance(item, dict):
                raise ValueError("invalid item")
            if integer(item.get("layer"), "item layer") in layers:
                end = integer(integer(item.get("frame"), "item frame") +
                              integer(item.get("length"), "item length", 1), "item end")
                frame = max(frame, end + gap)
        return integer(frame, "append frame")
    except ValueError as exc:
        return {"success": False, "error_code": "ITEMS_UNAVAILABLE", "error": str(exc)}


_active_script: asyncio.Task[dict] | None = None


async def run_script(args: dict) -> dict:
    """Reserve script placement until the active native write has returned."""
    global _active_script
    if args.get("dry_run") is True:
        return await script_guard.apply(args, ymm4_get, add_script)
    if _active_script is not None or _active_edit_plan is not None:
        return {"success": False, "error_code": "SCRIPT_IN_PROGRESS", "added": 0,
                "error": "台本またはEditPlanを適用中です。先に開始した処理の完了後に再試行してください"}

    # Cancelling a caller awaiting this future marks it cancelled immediately,
    # even if the caller has not resumed. The worker remains independent.
    completion = asyncio.get_running_loop().create_future()

    async def apply_script(script, **guards):
        return await add_script(script, stop_requested=completion.cancelled, **guards)

    def release_reservation(finished: asyncio.Task[dict]) -> None:
        global _active_script
        _active_script = None
        if finished.cancelled():
            completion.cancel()
            return
        error = finished.exception()
        if completion.done():
            return
        if error is not None:
            completion.set_exception(error)
        else:
            completion.set_result(finished.result())

    worker = asyncio.create_task(script_guard.apply(args, ymm4_get, apply_script))
    _active_script = worker
    worker.add_done_callback(release_reservation)
    return await completion


async def add_script(args: dict, *, expected_snapshot: str | None = None,
                     expected_timeline_id: str | None = None,
                     stop_requested: Callable[[], bool] | None = None) -> dict:
    """Validate the entire script first; never continue after failed/unknown synthesis."""
    if "dry_run" in args and not isinstance(args["dry_run"], bool):
        raise ValueError("dry_run must be boolean")
    use_project_fps = args.get("use_project_fps", False)
    if not isinstance(use_project_fps, bool):
        raise ValueError("use_project_fps must be boolean")
    if use_project_fps and "fps" in args:
        raise ValueError("fps and use_project_fps cannot be combined")
    if use_project_fps:
        plan_script({**args, "dry_run": True})  # Validate before accessing the host.
        project = await ymm4_get("/project")
        if (not isinstance(project, dict) or project.get("success") is not True or
                "error" in project or "error_code" in project or
                project.get("outcome_unknown", False) is not False):
            fps = None
        else:
            fps = project.get("fps")
        if type(fps) is not int or not 1 <= fps <= 240:
            return {"success": False, "error_code": "PROJECT_FPS_UNAVAILABLE",
                    "error": "プロジェクトのFPSを確認できません。編集前に設定を確認してください", "details": project}
        if "timeline_id" in project:
            fps_timeline_id = project["timeline_id"]
            if not editing.valid_live_timeline_id(fps_timeline_id):
                return {"success": False, "error_code": "TIMELINE_ID_UNAVAILABLE",
                        "error": "FPSを取得したタイムラインを確認できません", "added": 0}
            if expected_timeline_id is not None and fps_timeline_id != expected_timeline_id:
                return {"success": False, "error_code": "TIMELINE_CHANGED",
                        "error": "確認したタイムラインとFPSの取得先が一致しないため停止しました", "added": 0}
            expected_timeline_id = fps_timeline_id
        plan = plan_script({**args, "fps": fps, "dry_run": True})
        plan["fps_used"] = fps
    else:
        plan = plan_script({**args, "dry_run": True})
    check_characters = args.get("check_characters", False)
    if not isinstance(check_characters, bool):
        raise ValueError("check_characters must be boolean")
    append = args.get("append_after_existing", False)
    if not isinstance(append, bool):
        raise ValueError("append_after_existing must be boolean")
    if append and args.get("dry_run", False):
        snapshot, failure = await script_guard.read_snapshot(
            ymm4_get, expected_snapshot, expected_timeline_id=expected_timeline_id)
        if failure is not None:
            return failure
        start = _script_append_start(plan, args, snapshot["items"])
        if isinstance(start, dict):
            return start
        planning_args = {**args, "start_frame": start}
        if "fps_used" in plan:
            planning_args["fps"] = plan["fps_used"]
        plan = plan_script({**planning_args, "dry_run": True})
        if args.get("use_project_fps"):
            plan["fps_used"] = planning_args["fps"]
        plan["start_frame_used"] = start
        if snapshot.get("timeline_id") is not None:
            plan["snapshot_hash"] = snapshot["snapshot_hash"]
    if args.get("dry_run", False) and not check_characters:
        return plan
    characters = await ymm4_get("/characters")
    if isinstance(characters, dict) and characters.get("success") is False:
        return characters
    entries = characters.get("characters") if isinstance(characters, dict) else None
    if (not isinstance(entries, list)
            or ("success" in characters and characters["success"] is not True)
            or "error" in characters or "error_code" in characters
            or characters.get("outcome_unknown", False) is not False
            or any(not isinstance(entry, dict) or "name" not in entry
                   or (entry["name"] is not None and not isinstance(entry["name"], str)) for entry in entries)):
        return {"success": False, "error_code": "CHARACTERS_UNAVAILABLE",
                "error": "キャラ一覧を確認できません。音声追加を開始していません", "added": 0}
    names = [entry["name"] for entry in entries]
    unknown = sorted({line["character"] for line in plan["details"] if names.count(line["character"]) != 1})
    if args.get("dry_run", False):
        return {**plan, "character_check": {"passed": not unknown, "unknown": unknown,
                                           "available": names}, "passed": not unknown}
    if unknown:
        raise ValueError(f"キャラ名は一覧から一意の完全一致名を指定してください: {unknown[0]}")
    frame = args.get("start_frame", 0)
    gap = args.get("gap", 0)
    snapshot, failure = await script_guard.read_snapshot(
        ymm4_get, expected_snapshot, expected_timeline_id=expected_timeline_id)
    if failure is not None:
        return failure
    timeline_id = snapshot.get("timeline_id")
    items = snapshot["items"]
    existing_item_ids = {item["item_id"] for item in items
                         if isinstance(item, dict) and isinstance(item.get("item_id"), str)}
    seen_item_ids = existing_item_ids.copy()
    if append:
        start = _script_append_start(plan, args, items)
        if isinstance(start, dict):
            return start
        frame = start
    start_frame_used = frame
    results = []
    for index, line in enumerate(plan["details"]):
        if stop_requested is not None and stop_requested():
            return {"success": False, "error_code": "SCRIPT_CANCELLED",
                    "added": len(results), "details": results, "rolled_back": False}
        requested_frame = frame
        payload = {"text": line["text"], "character": line["character"], "frame": frame, "layer": line["layer"]}
        if timeline_id is not None:
            payload["expected_timeline_id"] = timeline_id
        try:
            res = await ymm4_post("/items/voice", payload, timeout=120.0)
        except (httpx.HTTPError, ValueError):
            return {"success": False, "error_code": "SCRIPT_REQUEST_FAILED",
                    "error": "通信失敗。追加された可能性があるためitemsで確認してください。自動再試行なし。",
                    "outcome_unknown": True, "added": len(results), "failed_line": index,
                    "details": results, "rolled_back": False}
        item_id = res.get("item_id") if isinstance(res, dict) else None
        reused_id = isinstance(item_id, str) and item_id in seen_item_ids
        if (not isinstance(res, dict) or res.get("success") is not True or
                "error" in res or "error_code" in res or
                res.get("outcome_unknown", False) is not False or
                res.get("verified", True) is not True or reused_id):
            outcome_unknown = (not isinstance(res, dict) or res.get("success") is not False or
                               res.get("outcome_unknown", False) is not False)
            return {"success": False, "error_code": "SCRIPT_PARTIAL_FAILURE",
                    "error": "セリフ追加に失敗したため停止しました", "failed_line": index,
                    "added": len(results), "details": results, "failure": res,
                    "rolled_back": False, "outcome_unknown": outcome_unknown}
        results.append(res)
        try:
            length = integer(res.get("length"), "actual voice length", 1)
            actual_frame = integer(res.get("frame"), "actual frame")
            actual_layer = integer(res.get("layer"), "actual layer")
            quality_guard.validate_reported_end_frame(res, "added voice")
            frame = integer(actual_frame + length + gap, "next frame")
        except ValueError:
            return {"success": False, "error_code": "VOICE_LENGTH_UNKNOWN",
                    "error": "追加結果の実長を確定できません。推定尺で続行せずitemsで確認してください。",
                    "added": len(results), "failed_line": index, "details": results,
                    "outcome_unknown": True, "rolled_back": False}
        if actual_frame != requested_frame or \
                actual_layer != line["layer"] or \
                not isinstance(item_id, str) or not item_id or \
                not isinstance(res.get("revision"), str) or not res["revision"]:
            return {"success": False, "error_code": "VOICE_PLACEMENT_UNVERIFIED",
                    "error": "追加結果の位置またはIDを確認できません。itemsを確認してください",
                    "added": len(results), "failed_line": index, "details": results,
                    "outcome_unknown": True, "rolled_back": False}
        mismatches = script_guard.voice_content_mismatches(res, line)
        if mismatches:
            return {"success": False, "error_code": "VOICE_CONTENT_UNVERIFIED",
                    "error": "追加したセリフの内容が要求と一致しないため、次の行を追加せず停止しました",
                    "added": len(results), "failed_line": index, "details": results,
                    "content": {"item_id": item_id, "fields": mismatches},
                    "outcome_unknown": True, "rolled_back": False}
        seen_item_ids.add(item_id)
    try:
        snapshot = await ymm4_get("/items")
    except (httpx.HTTPError, json.JSONDecodeError, UnicodeDecodeError) as exc:
        snapshot = {"error": str(exc)}
    if (quality_guard.timeline_inventory_error(snapshot) is not None or
            snapshot.get("outcome_unknown", False) is not False or
            (timeline_id is not None and snapshot.get("timeline_id") != timeline_id)):
        return {"success": False, "error_code": "SCRIPT_VERIFY_FAILED",
                "error": "追加後のタイムラインを確認できません。itemsを確認してから再実行してください",
                "added": len(results), "details": results, "verification": snapshot,
                "outcome_unknown": True, "rolled_back": False}
    failures = script_guard.verify_added_lines(results, plan["details"], snapshot["items"])
    if append and not failures:
        conflict = script_guard.verify_append_placement(
            results, snapshot["items"], existing_item_ids=existing_item_ids, gap=gap)
        if conflict is not None:
            failures.append(conflict)
    if failures:
        return {"success": False, "error_code": "SCRIPT_VERIFY_FAILED",
                "error": "追加結果と現在のタイムラインが一致しません。itemsを確認してください",
                "added": len(results), "details": results, "verification_failures": failures,
                "outcome_unknown": True, "rolled_back": False}
    return {"success": True, "added": len(results), "start_frame_used": start_frame_used,
            "total_frames": frame,
            "details": results, "verified": True, "dry_run": False}


async def _load_edit_binding(key: str | None) -> dict | None:
    if not key:
        return None
    state = await ymm4_get("/edits/state")
    if (not isinstance(state, dict) or ("success" in state and state["success"] is not True)
            or "error" in state or "error_code" in state
            or state.get("outcome_unknown", False) is not False
            or not isinstance(state.get("bindings"), list)):
        raise ValueError("EditPlan bindings are unavailable")
    return editplan.pick_binding(state.get("bindings"), key)


def _valid_timeline_id(value):
    return isinstance(value, str) and re.fullmatch(r"timeline:[0-9a-f]{32}", value) is not None


def _edit_plan_inventory_error(snapshot):
    # A host that reports a live timeline ID also reports a complete count.
    legacy = isinstance(snapshot, dict) and "timeline_id" not in snapshot
    _, error = read_item_inventory(snapshot, max_items=quality_guard.MAX_SNAPSHOT_ITEMS,
                                   allow_missing_count=legacy)
    return error


def _rollback_unverified(item_ids, verification):
    return {"success": False, "error_code": "ROLLBACK_VERIFY_FAILED",
            "error": "ロールバック対象と同じタイムラインで削除結果を確認できませんでした",
            "verification": verification, "outcome_unknown": True, "item_ids": item_ids}


def _edit_receipt_succeeded(receipt):
    return (isinstance(receipt, dict) and receipt.get("success") is True and
            "error" not in receipt and "error_code" not in receipt and
            receipt.get("outcome_unknown", False) is False)


async def _delete_item_ids(item_ids: list[str], timeline_id: str | None, *,
                           expected_revisions: dict[str, str | None],
                           retained_revisions: dict[str, str | None] | None = None) -> dict:
    ids = [item_id for item_id in item_ids if isinstance(item_id, str) and item_id]
    if not ids:
        return {"success": True, "removed": 0, "item_ids": []}
    if not _valid_timeline_id(timeline_id):
        return _rollback_unverified(ids, {"error_code": "ROLLBACK_TIMELINE_UNAVAILABLE"})
    if (set(expected_revisions) != set(ids) or
            any(not isinstance(revision, str) or not revision.strip()
                for revision in expected_revisions.values())):
        return _rollback_unverified(ids, {"error_code": "ROLLBACK_REVISION_UNAVAILABLE"})
    # A separate route ensures older plugins cannot silently ignore revision checks.
    try:
        res = await ymm4_post("/items/rollback", {"item_ids": ids,
                                                 "expected_timeline_id": timeline_id,
                                                 "expected_revisions": expected_revisions})
    except (httpx.HTTPError, ValueError):
        return {"success": False, "error_code": "ROLLBACK_REQUEST_FAILED",
                "error": "ロールバック削除の通信に失敗しました。itemsで確認してください。",
                "outcome_unknown": True, "item_ids": ids}
    if isinstance(res, dict) and res.get("error_code") in (
            "ROLLBACK_TIMELINE_CHANGED", "REVISION_CONFLICT", "ITEMS_UNAVAILABLE"):
        return _rollback_unverified(ids, res)
    if not _edit_receipt_succeeded(res):
        if isinstance(res, dict) and res.get("success") is True:
            return _rollback_unverified(ids, {"error_code": "ROLLBACK_RECEIPT_INVALID"})
        return {"success": False, "error_code": "ROLLBACK_FAILED",
                "error": "失敗シーンの追加分を削除できませんでした",
                "failure": res, "item_ids": ids,
                "outcome_unknown": (not isinstance(res, dict) or res.get("success") is not False or
                                    res.get("outcome_unknown", False) is not False)}
    try:
        snapshot = await ymm4_get("/items")
        inventory, error = read_item_inventory(snapshot,
                                               max_items=quality_guard.MAX_SNAPSHOT_ITEMS)
    except (httpx.HTTPError, ValueError):
        error = {"error_code": "ITEMS_UNAVAILABLE"}
    if error:
        return _rollback_unverified(ids, error)
    observed_id = snapshot.get("timeline_id")
    if observed_id != timeline_id:
        return _rollback_unverified(ids, {"error_code": "ROLLBACK_TIMELINE_CHANGED" if observed_id
                                          else "ROLLBACK_TIMELINE_UNAVAILABLE"})
    remaining = [item_id for item_id in ids if item_id in inventory]
    retained_revisions = retained_revisions or {}
    missing_retained = sorted(retained_revisions.keys() - inventory.keys())
    if missing_retained:
        return {**_rollback_unverified(ids, {"error_code": "ROLLBACK_RETAINED_ITEMS_MISSING",
                                            "missing_item_ids": missing_retained}),
                "remaining_item_ids": remaining}
    # IDs alone do not prove that previous scenes and preexisting items were kept intact.
    changed_retained = sorted(item_id for item_id, revision in retained_revisions.items()
                              if isinstance(revision, str) and revision.strip()
                              and inventory[item_id].get("revision") != revision)
    if changed_retained:
        return {**_rollback_unverified(ids, {"error_code": "ROLLBACK_RETAINED_ITEMS_CHANGED",
                                            "changed_item_ids": changed_retained}),
                "remaining_item_ids": remaining}
    if remaining:
        return {"success": False, "error_code": "ROLLBACK_VERIFY_FAILED",
                "error": "失敗シーンの追加アイテムが削除後も残っています",
                "item_ids": ids, "remaining_item_ids": remaining}
    return {"success": True, "removed": res.get("removed", len(ids)),
            "item_ids": res.get("item_ids", ids), "missing": res.get("missing") or [],
            "verified": True}


async def _persist_edit_bindings(plan: dict, bindings: list[dict]) -> dict | None:
    if not plan.get("idempotency_key") or not bindings:
        return None
    # Partial edits can reach this path without the final item readback.
    # A binding with no usable revision cannot be verified on the next apply.
    invalid_revision_ids = []
    for binding in bindings:
        revision = binding.get("revision")
        if not isinstance(revision, str) or not revision.strip():
            invalid_revision_ids.append(binding["id"])
    if invalid_revision_ids:
        return {"error_code": "BINDINGS_NOT_SAVED", "invalid_revision_ids": invalid_revision_ids}
    key = plan["idempotency_key"]
    plan_hash = plan.get("stored_binding_hash") or editplan.plan_hash(plan)
    try:
        saved = await ymm4_post("/edits/bindings", {
            "idempotency_key": key,
            "plan_hash": plan_hash,
            "items": bindings,
        })
    except (httpx.HTTPError, ValueError) as exc:
        return {"error_code": "BINDINGS_NOT_SAVED", "error": str(exc)}
    if isinstance(saved, dict):
        if saved.get("success") is True and "error" not in saved and "error_code" not in saved:
            expected = {"idempotency_key": key, "plan_hash": plan_hash,
                        "item_count": len(bindings), "outcome_unknown": False}
            # Older hosts may return only success. Any supplied receipt field
            # must still describe this write, including an actual integer count.
            mismatches = [field for field, value in expected.items() if field in saved and
                          (type(saved[field]) is not type(value) or saved[field] != value)]
            if not mismatches:
                return None
            return {"error_code": "BINDINGS_NOT_SAVED", "mismatched_fields": mismatches, "response": saved}
        if saved.get("success") is False:
            return saved
    return {"error_code": "BINDINGS_NOT_SAVED", "response": saved}


async def _partial_edit_result(plan, *, error_code, error, failed_id, failed_index, failed_scene,
                               added, details, bindings, committed, scenes, scene_added_ids,
                               atomic, timeline_id, initial_items, scene_details=None,
                               scene_bindings=None, extra=None,
                               outcome_unknown=False, timeline_changed=False):
    rollback = None
    rolled_back = False
    removed_ids = set()
    remaining_details = list(details)
    binding_timeline_error = "TIMELINE_CHANGED" if timeline_changed else None
    if atomic and scene_added_ids and not outcome_unknown:
        retained_revisions = {item_id: item.get("revision") for item_id, item in initial_items.items()}
        retained_revisions.update({row["item_id"]: row.get("revision") for row in bindings})
        rollback_targets = set(scene_added_ids)
        added_revisions = {row["item_id"]: row["revision"] for row in scene_bindings
                           if row["item_id"] in rollback_targets}
        rollback = await _delete_item_ids(scene_added_ids, timeline_id,
                                          expected_revisions=added_revisions,
                                          retained_revisions=retained_revisions)
        rolled_back = rollback.get("success") is True
        outcome_unknown = rollback.get("outcome_unknown") is True
        timeline_error = rollback.get("verification", {}).get("error_code")
        if timeline_error == "ROLLBACK_TIMELINE_CHANGED":
            binding_timeline_error = "TIMELINE_CHANGED"
        elif timeline_error in ("REVISION_CONFLICT", "ROLLBACK_REVISION_UNAVAILABLE",
                                "ROLLBACK_RETAINED_ITEMS_MISSING", "ROLLBACK_RETAINED_ITEMS_CHANGED"):
            binding_timeline_error = timeline_error
        elif outcome_unknown and timeline_id is not None:
            # Binding writes target the currently open project. An uncertain rollback
            # cannot establish that it is still the project that owns these bindings.
            binding_timeline_error = "TIMELINE_UNAVAILABLE"
        if rolled_back:
            removed_ids.update(scene_added_ids)
        elif "remaining_item_ids" in rollback:
            removed_ids = set(scene_added_ids).difference(rollback["remaining_item_ids"])
    if not rolled_back and scene_details:
        remaining_details.extend(row for row in scene_details
                                 if not isinstance(row["item_id"], str) or row["item_id"] not in removed_ids)
    persist = list(bindings)
    if not rolled_back and scene_bindings and not (rollback and outcome_unknown):
        persist.extend(row for row in scene_bindings
                       if not isinstance(row["item_id"], str) or row["item_id"] not in removed_ids)
    if binding_timeline_error:
        binding_error = {"error_code": binding_timeline_error} if persist and plan.get("idempotency_key") else None
    else:
        binding_error = await _persist_edit_bindings(plan, persist)
    scenes = list(scenes)
    scenes.append({
        "id": failed_scene, "status": "rolled_back" if rolled_back else "partial",
        "added": len(scene_added_ids) - len(removed_ids),
        "failed_id": failed_id,
    })
    result = {
        "success": False, "error_code": error_code, "error": error,
        "failed_id": failed_id, "failed_index": failed_index, "failed_scene": failed_scene,
        "added": max(0, added - len(removed_ids)), "details": remaining_details, "committed_scenes": committed,
        "scenes": scenes, "rolled_back": rolled_back, "atomic_scenes": atomic,
        "plan_hash": editplan.plan_hash(plan), "idempotency_key": plan.get("idempotency_key"),
        "item_count": plan["item_count"],
        "note": ("Failed scene additions were removed; committed scenes were kept."
                 if rolled_back else
                 "Failed scene was not rolled back. Inspect items, then reconcile_edit."),
    }
    if extra:
        result.update(extra)
    if outcome_unknown:
        result["outcome_unknown"] = True
    if rollback is not None:
        result["rollback"] = rollback
    if binding_error:
        result["warning"] = "BINDINGS_NOT_SAVED"
        result["binding_error"] = binding_error
    return result


async def _edit_plan_project_problem(expected: dict, expected_timeline_id: str | None) -> dict | None:
    try:
        project = await ymm4_get("/project")
    except (httpx.HTTPError, ValueError):
        project = None
    actual = {key: project.get(key) for key in expected} if isinstance(project, dict) else {}
    if (isinstance(project, dict) and project.get("success") is True and
            "error" not in project and "error_code" not in project and
            project.get("outcome_unknown", False) is False and
            all(type(value) is int and value == expected[key] for key, value in actual.items())):
        timeline_id = project.get("timeline_id")
        if (expected_timeline_id is not None or "timeline_id" in project) and (
                not isinstance(timeline_id, str) or re.fullmatch(r"timeline:[0-9a-f]{32}", timeline_id) is None
                or timeline_id != expected_timeline_id):
            return {"code": "PROJECT_TIMELINE_MISMATCH", "severity": "error",
                    "expected_timeline_id": expected_timeline_id, "actual_timeline_id": timeline_id,
                    "message": "プロジェクト設定を取得したタイムラインが編集対象と一致しません"}
        return None
    return {"code": "PROJECT_SETTINGS_MISMATCH", "severity": "error",
            "expected": expected, "actual": actual,
            "message": "EditPlanのFPS・解像度とYMM4の現在の設定が一致しないか、確認できません"}


_active_edit_plan: asyncio.Task[dict] | None = None


async def run_edit_plan(args: dict, dry_run: bool) -> dict:
    """Keep EditPlan and script writes from overlapping in this MCP server."""
    global _active_edit_plan
    plan = editplan.parse_plan(args)
    key = plan.get("idempotency_key")
    if dry_run:
        return await _run_edit_plan(args, plan, dry_run)
    # Distinct requests may reconcile against the same native items. Reserve
    # the write path before reading the snapshot and keep it through binding save.
    if _active_edit_plan is not None or _active_script is not None:
        return {"success": False, "error_code": "EDIT_PLAN_IN_PROGRESS", "idempotency_key": key,
                "error": "台本またはEditPlanを適用中です。先に開始した処理の完了後に再試行してください",
                "added": 0, "rolled_back": False}

    write_phase = asyncio.Event()
    # Cancellation marks the awaited future before either coroutine resumes.
    # A completed preflight read cannot outrun that signal into a native write.
    completion = asyncio.get_running_loop().create_future()
    worker = asyncio.create_task(_run_edit_plan(
        args, plan, dry_run, write_phase=write_phase, stop_requested=completion.cancelled))
    _active_edit_plan = worker

    def release_reservation(finished: asyncio.Task[dict]) -> None:
        global _active_edit_plan
        _active_edit_plan = None
        if finished.cancelled():
            completion.cancel()
            return
        error = finished.exception()
        if completion.done():
            return
        if error is not None:
            completion.set_exception(error)
        else:
            completion.set_result(finished.result())

    worker.add_done_callback(release_reservation)
    try:
        return await completion
    except asyncio.CancelledError:
        if not write_phase.is_set():
            worker.cancel()
            await asyncio.gather(worker, return_exceptions=True)
        # Once a write might have reached YMM4, let the worker verify the
        # timeline and save bindings before another apply can start.
        raise


async def _run_edit_plan(
    args: dict, plan: dict, dry_run: bool, *, write_phase: asyncio.Event | None = None,
    stop_requested: Callable[[], bool] | None = None,
) -> dict:
    """Replay an applied plan or add the items that are still missing."""
    expected_hash = args.get("expected_plan_hash")
    if expected_hash is not None:
        if not isinstance(expected_hash, str) or re.fullmatch(r"[0-9a-f]{64}", expected_hash) is None:
            raise ValueError("expected_plan_hash must be a lowercase SHA-256 hex digest")
        actual_hash = editplan.plan_hash(plan)
        if expected_hash != actual_hash:
            return {"success": False, "error_code": "PLAN_HASH_MISMATCH",
                    "expected_plan_hash": expected_hash, "actual_plan_hash": actual_hash,
                    "rolled_back": False}
    expected_snapshot = args.get("expected_snapshot_hash")
    if expected_snapshot is not None and (not isinstance(expected_snapshot, str) or
            re.fullmatch(r"[0-9a-f]{64}", expected_snapshot) is None):
        raise ValueError("expected_snapshot_hash must be a lowercase SHA-256 hex digest")
    check_project = args.get("check_project_settings", False)
    if not isinstance(check_project, bool):
        raise ValueError("check_project_settings must be boolean")
    characters = await ymm4_get("/characters")
    names = None
    if isinstance(characters, dict) and characters.get("success") is not False and "error" not in characters:
        names = [c["name"] for c in characters.get("characters", []) if isinstance(c, dict) and "name" in c]
    snapshot = await ymm4_get("/items")
    if not isinstance(snapshot, dict) or not isinstance(snapshot.get("items"), list):
        if isinstance(snapshot, dict) and snapshot.get("success") is False:
            return snapshot
        return {"success": False, "error_code": "ITEMS_UNAVAILABLE",
                "error": "タイムラインの状態を取得できません。編集せず停止しました"}
    inventory_error = _edit_plan_inventory_error(snapshot)
    if inventory_error is not None:
        return {**inventory_error, "rolled_back": False}
    items = snapshot["items"]
    timeline_id = snapshot.get("timeline_id")
    if not dry_run and "timeline_id" in snapshot and not _valid_timeline_id(timeline_id):
        return {"success": False, "error_code": "TIMELINE_UNAVAILABLE",
                "error": "編集対象のタイムラインを識別できなかったため停止しました", "rolled_back": False}
    current_snapshot_hash = editplan.snapshot_hash(items)
    current_snapshot_hash = editplan.bind_snapshot_hash(current_snapshot_hash, snapshot.get("timeline_id"))
    if expected_snapshot is not None and expected_snapshot != current_snapshot_hash:
        return {"success": False, "error_code": "SNAPSHOT_HASH_MISMATCH",
                "expected_snapshot_hash": expected_snapshot, "actual_snapshot_hash": current_snapshot_hash,
                "rolled_back": False}
    try:
        record = await _load_edit_binding(plan.get("idempotency_key"))
    except (httpx.HTTPError, ValueError):
        return {"success": False, "error_code": "BINDINGS_UNAVAILABLE",
                "error": "再適用情報を確認できません。編集せず停止しました", "rolled_back": False}
    conflict = editplan.binding_conflict(plan, items, record)
    if conflict:
        return conflict
    if record is not None:
        # YMM4 requires the original digest when updating an existing binding.
        plan = {**plan, "stored_binding_hash": record["plan_hash"]}
    if not dry_run:
        replay = editplan.replay_record(plan, items, record)
        if replay:
            if replay["success"] and check_project:
                problem = await _edit_plan_project_problem(plan["project"], snapshot.get("timeline_id"))
                if problem is not None:
                    return {"success": False, "error_code": problem["code"], "details": problem,
                            "rolled_back": False}
            return replay
    preview = editplan.diff_plan(plan, items, record, names)
    preview["snapshot_hash"] = current_snapshot_hash
    media = {op["id"]: op["source"] for op in preview["ops"]
             if op["op"] == "add" and op["kind"] in {"video", "audio", "image"}}
    for logical_id, source in media.items():
        try:
            info = await ymm4_get(f"/media/info?path={quote(source, safe='')}")
        except (httpx.HTTPError, ValueError):
            info = None
        preview["warnings"] = [w for w in preview["warnings"]
                               if not (w.get("id") == logical_id and w.get("code") == "SOURCE_UNVERIFIED")]
        exists = None
        if (isinstance(info, dict) and info.get("success") is True and
                "error" not in info and "error_code" not in info and
                info.get("outcome_unknown", False) is False and type(info.get("exists")) is bool):
            # Older responses can omit path. Reject inconsistent evidence when supplied.
            reported_path = info.get("path", source)
            if (is_absolute_media_path(reported_path) and
                    editplan.media_path_identity(reported_path) == editplan.media_path_identity(source)):
                exists = info["exists"]
        if exists is True:
            continue
        preview["warnings"].append({"code": "SOURCE_MISSING" if exists is False else "SOURCE_CHECK_UNAVAILABLE",
                                    "severity": "error" if exists is False else "warning",
                                    "id": logical_id, "source": source,
                                    "message": "YMM4側で素材ファイルの存在を確認できません"})
    preview["passed"] = not any(w.get("severity") == "error" for w in preview["warnings"])
    if check_project:
        problem = await _edit_plan_project_problem(plan["project"], snapshot.get("timeline_id"))
        if problem is not None:
            preview["warnings"].append(problem)
            preview["passed"] = False
            if not dry_run:
                return {"success": False, "error_code": problem["code"], "details": problem,
                        "rolled_back": False}
    if dry_run:
        if names is None:
            preview.setdefault("warnings", []).append({
                "code": "CHARACTERS_UNAVAILABLE", "severity": "warning",
                "message": characters.get("error") if isinstance(characters, dict) else "characters unavailable",
            })
        preview["dry_run"] = True
        return preview
    if names is None:
        return characters if isinstance(characters, dict) else {
            "success": False, "error_code": "CHARACTERS_UNAVAILABLE", "error": "キャラ一覧を取得できません"}
    source_problem = next((w for w in preview["warnings"]
                           if w.get("code") in {"SOURCE_MISSING", "SOURCE_CHECK_UNAVAILABLE"}), None)
    if source_problem:
        return {"success": False, "error_code": source_problem["code"],
                "error": source_problem["message"], "details": source_problem,
                "rolled_back": False}
    unknown = next((w for w in preview["warnings"] if w.get("code") == "CHARACTER_UNKNOWN"), None)
    if unknown:
        raise ValueError(f"キャラ名は一覧から一意の完全一致名を指定してください: {unknown.get('character')}")
    content_conflicts = [w for w in preview["warnings"] if w.get("code") == "CONTENT_STATE_CONFLICT"]
    if content_conflicts:
        return {"success": False, "error_code": "EDIT_STATE_CONFLICT",
                "error": "同じ内容の既存アイテムを計画に一意に対応付けられません",
                "conflicts": content_conflicts, "rolled_back": False}

    if expected_snapshot is not None and any(op["op"] == "add" for op in preview["ops"]):
        # Binding, media and project lookups may have taken long enough for
        # the reviewed timeline to change since the first inventory read.
        conflict = await quality_guard.verify_snapshot(ymm4_get, items, initial_inventory=snapshot)
        if conflict is not None:
            if conflict["error_code"] == "SNAPSHOT_CONFLICT":
                conflict["error_code"] = "SNAPSHOT_HASH_MISMATCH"
                conflict["expected_snapshot_hash"] = current_snapshot_hash
                conflict["actual_snapshot_hash"] = editplan.bind_snapshot_hash(
                    conflict["actual_snapshot_hash"], snapshot.get("timeline_id"))
            return {**conflict, "rolled_back": False}

    current_by_id = {item.get("item_id"): item for item in items if isinstance(item, dict)}
    created_item_ids = set()
    gap = plan["gap"]
    cursor = {scene["id"]: scene["start_frame"] for scene in plan["scenes"]}
    atomic = bool(plan.get("atomic_scenes", True))
    bindings = []
    details = []
    committed = []
    scene_reports = []
    added = 0
    explicit_ends = editplan.explicit_scene_ends(plan)
    op_index = -1
    previous_scene_id = None
    planned_starts = {scene["id"]: scene["start_frame"] for scene in plan["scenes"]}
    if stop_requested is not None and stop_requested():
        return {"success": False, "error_code": "EDIT_PLAN_CANCELLED",
                "idempotency_key": plan.get("idempotency_key"), "added": 0, "rolled_back": False}
    if write_phase is not None:
        write_phase.set()
    for scene in editplan.group_ops_by_scene(preview["ops"]):
        scene_id = scene["id"]
        if previous_scene_id is not None and cursor[previous_scene_id] > planned_starts[scene_id]:
            binding_error = await _persist_edit_bindings(plan, bindings)
            result = {"success": False, "error_code": "SCENE_BOUNDARY_CONFLICT",
                      "error": "前のシーンの実尺が次のシーンの開始位置を越えました。次のシーンは追加していません",
                      "previous_scene": previous_scene_id, "next_scene": scene_id,
                      "actual_end_frame": cursor[previous_scene_id],
                      "next_start_frame": planned_starts[scene_id], "added": added,
                      "details": details, "committed_scenes": committed,
                      "scenes": scene_reports, "rolled_back": False}
            if binding_error:
                result["binding_error"] = binding_error
            return result
        scene_added_ids = []
        scene_bindings = []
        scene_details = []
        scene_added = 0
        scene_kept = 0
        for op in scene["ops"]:
            if scene_id in explicit_ends and scene_details:
                previous = scene_details[-1]
                if previous["op"] == "add" and editplan.scene_duration_overrun(
                        previous["result"], explicit_ends[scene_id], gap) is not None:
                    # Let the scene failure path below roll back the confirmed additions.
                    break
            op_index += 1
            if op["op"] == "keep":
                current = current_by_id[op["item_id"]]
                next_frame = editplan.observed_next_frame(current, gap)
                cursor[scene_id] = max(cursor[scene_id], next_frame)
                row = {"id": op["id"], "op": "keep", "item_id": op.get("item_id"),
                       "revision": op.get("revision"), "scene_id": scene_id, "kind": op["kind"],
                       "frame": current["frame"], "layer": current["layer"], "length": current["length"]}
                if "source" in op:
                    row["requested_source_path"] = op["source"]
                if "text" in op:
                    row["requested_text"] = op["text"]
                if op["kind"] == "voice":
                    row["requested_character"] = op["character"]
                scene_bindings.append({"id": op["id"], "item_id": op.get("item_id"), "revision": op.get("revision")})
                scene_details.append(row)
                scene_kept += 1
                continue
            payload = dict(op["payload"])
            if op.get("frame_source") == "sequential":
                payload["frame"] = cursor.get(scene_id, payload.get("frame", 0))
            if timeline_id is not None:
                payload["expected_timeline_id"] = timeline_id
            try:
                res = await ymm4_post(f"/items/{op['kind']}", payload, timeout=120.0)
            except (httpx.HTTPError, ValueError):
                return await _partial_edit_result(
                    plan, error_code="EDIT_REQUEST_FAILED",
                    error="追加結果を取得できませんでした。追加された可能性があるためitemsで確認してください。自動再試行なし。",
                    failed_id=op["id"], failed_index=op_index, failed_scene=scene_id,
                    added=added, details=details, bindings=bindings, committed=committed,
                    scenes=scene_reports, scene_added_ids=scene_added_ids, atomic=atomic, timeline_id=timeline_id,
                    initial_items=current_by_id,
                    scene_details=scene_details, scene_bindings=scene_bindings, outcome_unknown=True)
            if not _edit_receipt_succeeded(res):
                timeline_changed = isinstance(res, dict) and res.get("error_code") == "TIMELINE_CHANGED"
                outcome_unknown = (timeline_changed or not isinstance(res, dict) or res.get("success") is not False
                                   or res.get("outcome_unknown", False) is not False)
                return await _partial_edit_result(
                    plan, error_code="EDIT_PARTIAL_FAILURE",
                    error="EditPlanの適用に失敗したため停止しました",
                    failed_id=op["id"], failed_index=op_index, failed_scene=scene_id,
                    added=added, details=details, bindings=bindings, committed=committed,
                    scenes=scene_reports, scene_added_ids=scene_added_ids, atomic=atomic, timeline_id=timeline_id,
                    initial_items=current_by_id,
                    scene_details=scene_details, scene_bindings=scene_bindings, extra={"failure": res},
                    outcome_unknown=outcome_unknown, timeline_changed=timeline_changed)
            item_id = res.get("item_id")
            id_valid = valid_item_id(item_id)
            if not id_valid or item_id in current_by_id or item_id in created_item_ids:
                # The write may have happened, but its receipt cannot identify
                # what to roll back or what to persist for a retry.
                verification = ({"error_code": "ITEM_ID_REUSED", "item_id": item_id} if id_valid
                                else {"error_code": "ITEM_ID_INVALID"})
                return await _partial_edit_result(
                    plan, error_code="EDIT_ADD_ID_UNVERIFIED",
                    error="追加アイテムを一意に特定できません。追加・削除を続けずitemsで確認してください。",
                    failed_id=op["id"], failed_index=op_index, failed_scene=scene_id,
                    added=added, details=details, bindings=[], committed=committed,
                    scenes=scene_reports, scene_added_ids=scene_added_ids, atomic=atomic, timeline_id=timeline_id,
                    initial_items=current_by_id,
                    scene_details=scene_details, extra={"verification": verification}, outcome_unknown=True)
            added += 1
            scene_added += 1
            created_item_ids.add(item_id)
            scene_added_ids.append(item_id)
            scene_details.append({"id": op["id"], "op": "add", "item_id": item_id,
                                  "revision": res.get("revision"), "kind": op["kind"],
                                  "scene_id": scene_id, "result": res})
            mismatches = [field for field in ("frame", "layer", "length")
                          if field in payload and (field in res or "verified" in res) and
                          (type(res.get(field)) is not int or res[field] != payload[field])]
            mismatches.extend(editplan.inconsistent_item_end_fields(res))
            try:
                next_frame = editplan.observed_next_frame(res, gap)
            except ValueError:
                next_frame = None
                if op["length_source"] == "deferred" and not mismatches:
                    mismatches.append("timing")
            if res.get("verified", True) is not True:
                mismatches.append("verified")
            content_mismatches = editplan.item_content_mismatches(
                op["kind"], op.get("text"), res,
                expected_character=op.get("character")) if "verified" in res else []
            if content_mismatches:
                mismatches.extend(content_mismatches)
            if mismatches:
                # A new item may exist, but this response cannot confirm that
                # it fulfills the plan. Leave the current scene for inspection.
                return {
                    "success": False,
                    "error_code": ("EDIT_ADD_CONTENT_UNVERIFIED" if content_mismatches
                                   else "EDIT_ADD_PLACEMENT_UNVERIFIED"),
                    "error": "追加結果を確認できません。後続の編集やバインディング保存をせず停止しました",
                    "failed_id": op["id"], "failed_index": op_index, "failed_scene": scene_id,
                    "added": added, "details": details + scene_details,
                    "committed_scenes": committed, "rolled_back": False,
                    "outcome_unknown": True, "atomic_scenes": atomic,
                    "scenes": [*scene_reports, {"id": scene_id, "status": "partial",
                                               "added": scene_added, "failed_id": op["id"]}],
                    ("content" if content_mismatches else "placement"): {"fields": mismatches, "requested": {
                        field: payload[field] for field in mismatches if field in payload},
                        "observed": {field: res.get(field) for field in mismatches}},
                }
            scene_bindings.append({"id": op["id"], "item_id": item_id, "revision": res.get("revision")})
            if next_frame is None:
                if op["kind"] == "voice":
                    return await _partial_edit_result(
                        plan, error_code="VOICE_LENGTH_UNKNOWN",
                        error="追加結果の実長を確定できません。推定尺で続行せずitemsで確認してください。",
                        failed_id=op["id"], failed_index=op_index, failed_scene=scene_id,
                        added=added, details=details, bindings=bindings, committed=committed,
                        scenes=scene_reports, scene_added_ids=scene_added_ids, atomic=atomic, timeline_id=timeline_id,
                        initial_items=current_by_id,
                        scene_details=scene_details, scene_bindings=scene_bindings)
                next_frame = payload.get("frame", 0) + op.get("length", 1) + gap
            # Explicit overlays can end before an earlier operation in the same scene.
            cursor[scene_id] = max(cursor[scene_id], next_frame)
            if op["id"] in media:
                scene_details[-1]["requested_source_path"] = media[op["id"]]
            if "text" in op:
                scene_details[-1]["requested_text"] = op["text"]
            if op["kind"] == "voice":
                scene_details[-1]["requested_character"] = op["character"]
        bindings.extend(scene_bindings)
        if scene_id in explicit_ends:
            for index, detail in enumerate(scene_details):
                item = detail["result"] if detail["op"] == "add" else current_by_id[detail["item_id"]]
                overrun = editplan.scene_duration_overrun(item, explicit_ends[scene_id], gap)
                if overrun is not None:
                    return await _partial_edit_result(
                        plan, error_code="SCENE_DURATION_EXCEEDED",
                        error="アイテムの実尺が指定されたシーン尺を超えたため適用を停止しました",
                        failed_id=detail["id"], failed_index=op_index - len(scene_details) + index + 1,
                        failed_scene=scene_id, added=added, details=details,
                        bindings=bindings[:len(bindings) - len(scene_bindings)],
                        committed=committed, scenes=scene_reports, scene_added_ids=scene_added_ids,
                        atomic=atomic, timeline_id=timeline_id, initial_items=current_by_id,
                        scene_details=scene_details, scene_bindings=scene_bindings, extra=overrun)
        details.extend(scene_details)
        committed.append(scene_id)
        scene_reports.append({
            "id": scene_id, "status": "committed", "added": scene_added, "kept": scene_kept,
        })
        previous_scene_id = scene_id

    try:
        verified_snapshot = await ymm4_get("/items")
    except (httpx.HTTPError, ValueError) as exc:
        verified_snapshot = {"error": str(exc)}
    inventory_error = _edit_plan_inventory_error(verified_snapshot)
    if inventory_error is not None or (
            isinstance(verified_snapshot, dict) and verified_snapshot.get("timeline_id") != timeline_id):
        return {"success": False, "error_code": "EDIT_VERIFY_FAILED",
                "error": "適用後のタイムラインを確認できません。itemsを確認してから再実行してください",
                "added": added, "details": details, "outcome_unknown": True, "rolled_back": False,
                "atomic_scenes": atomic, "committed_scenes": committed, "scenes": scene_reports,
                "verification": inventory_error if inventory_error is not None else verified_snapshot}
    verification_failures = editplan.verify_applied_items(details, verified_snapshot["items"])
    if verification_failures:
        return {"success": False, "error_code": "EDIT_VERIFY_FAILED",
                "error": "追加・再利用したアイテムを現在のタイムラインで確認できません。itemsを確認してください",
                "added": added, "details": details, "verification_failures": verification_failures,
                "outcome_unknown": True, "rolled_back": False, "atomic_scenes": atomic,
                "committed_scenes": committed, "scenes": scene_reports}

    binding_error = await _persist_edit_bindings(plan, bindings)
    if binding_error is not None:
        return {"success": False, "error_code": binding_error.get("error_code") or "BINDINGS_NOT_SAVED",
                "error": "EditPlanは適用されましたが、再適用情報を保存できませんでした",
                "added": added, "details": details, "binding_error": binding_error,
                "rolled_back": False, "atomic_scenes": atomic,
                "committed_scenes": committed, "scenes": scene_reports}
    result = {
        "success": True, "replayed": False, "dry_run": False, "added": added,
        "kept": sum(d["op"] == "keep" for d in details), "details": details,
        "plan_hash": editplan.plan_hash(plan), "idempotency_key": plan.get("idempotency_key"),
        "total_frames": max(cursor.values()) if cursor else plan["total_frames"],
        "item_count": plan["item_count"], "rolled_back": False, "atomic_scenes": atomic,
        "committed_scenes": committed, "scenes": scene_reports,
        "note": "Each scene is a transaction: a failed scene rolls back its own additions only.",
    }
    return result


async def dispatch_advanced(args: dict) -> Any:
    """
    全機能アクセス用の上級ツール。
    YMM4内部の任意のオブジェクトに対してリフレクション経由でアクセスする。
    """
    action = args.get("action")
    target = args.get("target", "Main")

    match action:
        case "inspect":
            q = [f"target={quote(target, safe='')}"]
            if args.get("path"):
                q.append(f"path={quote(args['path'], safe='')}")
            return await ymm4_get("/reflect/inspect?" + "&".join(q))

        case "get":
            return await ymm4_post("/reflect/get", {
                "target": target,
                "path": args.get("path", ""),
            })

        case "set":
            payload = {"target": target, "path": args.get("path", ""), "value": args.get("value")}
            return await ymm4_post("/reflect/set", payload)

        case "invoke":
            return await ymm4_post("/reflect/invoke", {
                "target": target,
                "method": args.get("method", ""),
                "args": args.get("args", []),
            })

        case "command":
            payload = {"name": args.get("name", ""), "target": target}
            if "param" in args:
                payload["param"] = args["param"]
            return await ymm4_post("/command", payload)

        case "list_commands":
            return await ymm4_get("/commands")

        case _:
            raise ValueError(f"Unknown action for ymm4_advanced: {action}")


# ============================================================
# Gemini 動画解析
# ============================================================

async def ymm4_post_long(path: str, body: dict, timeout: float = 600.0) -> dict:
    """長時間処理(クリップ書き出し等)用のPOST。タイムアウトを長めに取る。"""
    return await ymm4_post(path, body, timeout=timeout)


def _sec_to_frame(time_sec: Any, fps: int, base_frame: int) -> Any:
    """Convert seconds to a bounded YMM4 frame without trusting model output."""
    if (type(time_sec) not in (int, float) or type(fps) is not int or
            type(base_frame) is not int or not 1 <= fps <= 240 or
            not 0 <= base_frame <= MAX_FRAME):
        return None
    try:
        seconds = float(time_sec)
        if not math.isfinite(seconds) or seconds < 0:
            return None
        frame = base_frame + round(seconds * fps)
        return frame if 0 <= frame <= MAX_FRAME else None
    except (TypeError, ValueError, OverflowError):
        return None


def _attach_frames(result: dict, fps: int, base_frame: int) -> dict:
    """Geminiが返したeventsの time_sec/end_sec をフレーム番号に変換して付加する。"""
    events = result.get("events")
    if isinstance(events, list):
        for ev in events:
            if not isinstance(ev, dict):
                continue
            if "time_sec" in ev:
                ev["frame"] = _sec_to_frame(ev.get("time_sec"), fps, base_frame)
            if "end_sec" in ev and ev.get("end_sec") is not None:
                ev["end_frame"] = _sec_to_frame(ev.get("end_sec"), fps, base_frame)
    result["fps_used"] = fps
    result["base_frame"] = base_frame
    return result


async def _get_fps_from_ymm4(default: int = 30) -> int:
    """YMM4プラグインからFPSを取得する。取れなければdefault。"""
    try:
        data = await ymm4_get("/project/fps")
        fps = data.get("fps")
        if type(fps) is int and 1 <= fps <= 240:
            return fps
    except Exception:
        pass
    return default


async def analyze_video(args: dict) -> dict:
    """
    動画をGeminiで解析し、タイムスタンプ+YMM4フレーム番号付きのイベントを返す。

    source='preview': C#の /api/preview/export-clip で区間を連番PNG+WAVに書き出し、
                      gemini_video.analyze_frames_dir で解析する。
    source='file'   : gemini_video.analyze_video_file で元動画を直接解析する。
    """
    # Geminiが使えるか先にチェック
    ok, msg = gemini_video.is_available()
    if not ok:
        return {
            "success": False,
            "error": msg,
            "hint": "Google AI Studioでキーを発行し、Claude Desktop設定のenvで GEMINI_API_KEY を渡すか、"
                    "サーバー起動環境で環境変数を設定してください。`pip install google-genai` も必要です。",
        }

    source = args.get("source")
    instruction = args.get("event_instruction")  # Noneなら全イベント
    model = args.get("model") or gemini_video.DEFAULT_MODEL

    if source == "file":
        video_path = args.get("video_path", "")
        if not video_path:
            return {"success": False, "error": "source='file'にはvideo_pathが必要です"}
        base_frame = integer(args.get("base_frame", 0), "base_frame")
        fps = args.get("fps")
        fps = (integer(fps, "fps", 1, 240) if fps is not None
               else await _get_fps_from_ymm4(30))

        # Gemini呼び出しはブロッキングなので別スレッドで
        result = await asyncio.to_thread(
            gemini_video.analyze_video_file, video_path, instruction, model
        )
        if result.get("success"):
            result = _attach_frames(result, fps, base_frame)
        return result

    elif source == "preview":
        start_frame = int(args.get("start_frame", 0))
        end_frame = int(args.get("end_frame", start_frame + 300))
        step_frames = int(args.get("step_frames", 3))
        record_audio = args.get("record_audio", True)

        # 1) C#でプレビュー区間を連番PNG+WAVに書き出す(長時間)
        try:
            clip = await ymm4_post_long("/preview/export-clip", {
                "startFrame": start_frame,
                "endFrame": end_frame,
                "stepFrames": step_frames,
                "recordAudio": record_audio,
            })
        except (httpx.ConnectError, httpx.TimeoutException):
            raise
        except Exception as e:
            return {"success": False, "error": f"クリップ書き出し失敗: {e}"}

        if not clip.get("success"):
            return {"success": False, "error": clip.get("error", "export-clip失敗"), "detail": clip}

        frames_dir = clip.get("outputDir")
        frames_meta = clip.get("frames", [])
        audio_path = clip.get("audioFile")
        fps = clip.get("fps", 30)

        # 2) GeminiでフレームフォルダをN解析(ブロッキング→別スレッド)
        result = await asyncio.to_thread(
            gemini_video.analyze_frames_dir,
            frames_dir, frames_meta, audio_path, instruction, model,
        )
        if result.get("success"):
            # time_sec はクリップ先頭=0 基準なので、base_frame=start_frame で実フレームに戻す
            result = _attach_frames(result, fps, start_frame)
            result["clip"] = {
                "outputDir": frames_dir,
                "frameCount": clip.get("frameCount"),
                "audioFile": audio_path,
                "hasAudio": clip.get("hasAudio"),
            }
        return result

    else:
        return {"success": False, "error": f"不明なsource: {source} (preview または file)"}


def format_result(data: Any) -> str:
    return json.dumps(data, ensure_ascii=False, indent=2)


async def dispatch_preview(args: dict) -> CallToolResult:
    """プレビュー系ツールのディスパッチ。画像はImageContentで返しClaudeが直接認識できる。"""
    action = args.get("action")

    match action:
        case "capture":
            params = ""
            if "element" in args:
                params = f"?element={args['element']}"
            data = await ymm4_get(f"/preview/capture{params}")
            return _preview_result(data)

        case "seek_capture":
            frame = args.get("frame", 0)
            data = await ymm4_post(
                "/preview/seek", {"frame": frame}, timeout=PREVIEW_OVERHEAD_SECONDS
            )
            return _preview_result(data)

        case "position":
            data = await ymm4_get("/preview/position")
            return CallToolResult(content=[TextContent(type="text", text=format_result(data))])

        case "record":
            duration_ms = args.get("duration_ms", 3000)
            data = await ymm4_post(
                "/preview/record", {"duration_ms": duration_ms},
                timeout=_preview_timeout(duration_ms, 500),
            )
            if data.get("success") is False or "error" in data:
                return CallToolResult(content=[TextContent(type="text", text=format_result(data))], isError=True)
            audio_b64 = data.get("audio")
            summary = format_result({key: value for key, value in data.items() if key != "audio"})
            contents: list = [TextContent(type="text", text=summary)]
            if audio_b64:
                import tempfile, base64, binascii
                if not isinstance(audio_b64, str) or len(audio_b64) > 42_000_000:
                    return CallToolResult(content=[TextContent(type="text", text="録音データが大きすぎます")], isError=True)
                try:
                    wav_bytes = base64.b64decode(audio_b64, validate=True)
                except (ValueError, binascii.Error):
                    return CallToolResult(content=[TextContent(type="text", text="録音データの形式が不正です")], isError=True)
                if len(wav_bytes) > 30_000_000 or wav_bytes[:4] != b"RIFF" or wav_bytes[8:12] != b"WAVE":
                    return CallToolResult(content=[TextContent(type="text", text="録音データは30MB以下のWAVが必要です")], isError=True)
                # 並行した録音結果を上書きしないよう、一意のファイルに保存する。
                with tempfile.NamedTemporaryFile(prefix="ymm4-record-", suffix=".wav", delete=False) as output:
                    output.write(wav_bytes)
                    wav_path = output.name
                has_audio = data.get("has_audio", False)
                rms = data.get("rms_level", 0)
                contents.append(TextContent(
                    type="text",
                    text=(
                        f"\n🎵 録音完了: {wav_path}\n"
                        f"   RMSレベル: {rms} ({'音声あり ✅' if has_audio else '無音またはほぼ無音 ⚠️'})\n"
                        f"   サイズ: {len(wav_bytes):,} bytes"
                    )
                ))
            return CallToolResult(content=contents)

        case "watch":
            # 映像＋音声を同時取得
            frame = args.get("frame", 0)
            duration_ms = args.get("duration_ms", 5000)
            interval_ms = args.get("capture_interval_ms", 1000)
            data = await ymm4_post("/preview/watch", {
                "frame": frame,
                "duration_ms": duration_ms,
                "capture_interval_ms": interval_ms
            }, timeout=_preview_timeout(duration_ms, 1000))
            if not data.get("success"):
                return CallToolResult(
                    content=[TextContent(type="text", text=f"❌ {data.get('error', 'unknown error')}")],
                    isError=True
                )
            contents: list = []
            # 音声情報
            audio = data.get("audio", {})
            rms = audio.get("rms_level", 0)
            has_audio = audio.get("has_audio", False)
            contents.append(TextContent(
                type="text",
                text=(
                    f"🎬 watch: frame={data.get('start_frame')} duration={data.get('duration_ms')}ms\n"
                    f"🎵 音声: RMS={rms} {'✅' if has_audio else '⚠️無音'}"
                )
            ))
            # 音声WAVを保存
            audio_b64 = audio.get("data")
            if audio_b64:
                import base64, binascii, tempfile
                if not isinstance(audio_b64, str) or len(audio_b64) > 42_000_000:
                    return CallToolResult(content=[TextContent(type="text", text="watch録音データが大きすぎます")], isError=True)
                try:
                    wav_bytes = base64.b64decode(audio_b64, validate=True)
                except (ValueError, binascii.Error):
                    return CallToolResult(content=[TextContent(type="text", text="watch録音データの形式が不正です")], isError=True)
                if len(wav_bytes) > 30_000_000 or wav_bytes[:4] != b"RIFF" or wav_bytes[8:12] != b"WAVE":
                    return CallToolResult(content=[TextContent(type="text", text="watch録音は30MB以下のWAVが必要です")], isError=True)
                with tempfile.NamedTemporaryFile(prefix="ymm4-watch-", suffix=".wav", delete=False) as output:
                    output.write(wav_bytes)
                    wav_path = output.name
                contents.append(TextContent(type="text", text=f"💾 音声保存: {wav_path}"))
            # 各フレーム画像
            for frame_data in data.get("frames", []):
                img_b64 = frame_data.get("image")
                t = frame_data.get("time_ms", 0)
                if img_b64:
                    contents.append(TextContent(type="text", text=f"📸 t={t}ms"))
                    contents.append(ImageContent(
                        type="image",
                        data=img_b64,
                        mimeType="image/png"
                    ))
            return CallToolResult(content=contents)

        case _:
            raise ValueError(f"Unknown preview action: {action}")


def _preview_result(data: dict) -> CallToolResult:
    """C#から返った {success, image(base64 PNG), ...} をImageContentに変換"""
    if not data.get("success", False):
        return CallToolResult(
            content=[TextContent(type="text", text=f"❌ {data.get('error', 'unknown error')}")],
            isError=True
        )
    image_b64 = data.get("image")
    if not image_b64:
        return CallToolResult(
            content=[TextContent(type="text", text=format_result(data))],
            isError=True
        )
    meta = {k: v for k, v in data.items() if k != "image"}
    return CallToolResult(content=[
        ImageContent(type="image", data=image_b64, mimeType="image/png"),
        TextContent(type="text", text=f"📸 {meta}")
    ])


# ============================================================
# エントリーポイント
# ============================================================

async def main():
    try:
        async with stdio_server() as (read_stream, write_stream):
            await app.run(read_stream, write_stream, app.create_initialization_options())
    finally:
        await close_http_client()


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="YMM4 MCP server")
    parser.add_argument("--transport", choices=("stdio", "streamable-http"), default="stdio")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8766)
    parser.add_argument("--tls-cert")
    parser.add_argument("--tls-key")
    options = parser.parse_args()
    if options.transport == "stdio":
        asyncio.run(main())
    else:
        from http_transport import run_http
        asyncio.run(run_http(app, close_http_client, options))
