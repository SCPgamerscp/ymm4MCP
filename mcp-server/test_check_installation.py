"""Read-only installation acceptance tests; no real YMM4 required."""
import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch

import check_installation
from check_installation import InstallationError, inspect_installation


class InstallationAcceptanceTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.local = self.root / "Local"
        self.appdata = self.root / "Roaming"
        self.server = self.local / "YMM4MCP" / "mcp-server"
        self.python = self.server / ".venv" / "Scripts" / "python.exe"
        self.venv_config = self.server / ".venv" / "pyvenv.cfg"
        for file in (self.python, self.venv_config, self.server / "server.py", self.server / "requirements.txt"):
            file.parent.mkdir(parents=True, exist_ok=True)
            file.write_text("test")
        self.classic = self.appdata / "Claude" / "claude_desktop_config.json"
        self.store = (self.local / "Packages" / "Claude_Test" / "LocalCache"
                      / "Roaming" / "Claude" / "claude_desktop_config.json")
        self.status = Mock(return_value={"status": "running", "port": 8765})
        self.mcp = Mock(side_effect=lambda _python, _server, *, env, expected_port:
                        {"tool_count": 4, "status_port": expected_port})
        self.write_config(self.classic)

    def write_config(self, path, *, command=None, args=None, env=None):
        path.parent.mkdir(parents=True, exist_ok=True)
        entry = {"command": str(self.python) if command is None else command,
                 "args": [str(self.server / "server.py")] if args is None else args}
        if env is not None:
            entry["env"] = env
        path.write_text(json.dumps({"mcpServers": {"ymm4": entry}}), encoding="utf-8")

    def inspect(self, **options):
        return inspect_installation(self.local, self.appdata,
                                    status_check=self.status, mcp_probe=self.mcp, **options)

    def test_real_install_and_authenticated_status(self):
        self.write_config(self.store, env={"YMM4_API_BASE": "http://127.0.0.1:8765/api"})
        report = self.inspect()
        self.assertTrue(report["success"])
        self.assertEqual(report["claude_profiles_checked"], 2)
        self.assertEqual(report["mcp_profiles_checked"], 2)
        self.assertEqual([call.kwargs["expected_port"] for call in self.mcp.call_args_list],
                         [8765, 8765])
        self.assertEqual(report["mcp_stdio"], "ready")
        self.assertEqual(report["mcp_status"], "running")
        self.assertEqual(self.mcp.call_count, 2)
        self.assertEqual(self.status.call_count, 2)
        self.assertNotIn("token", json.dumps(report).lower())

    def test_second_profile_auth_failure_is_not_masked_by_first(self):
        self.write_config(self.classic, env={"YMM4_API_TOKEN": "valid-test-token"})
        self.write_config(self.store, env={"YMM4_API_TOKEN": "bad-test-token"})
        seen = []
        def authenticate():
            token = __import__("os").environ.get("YMM4_API_TOKEN")
            seen.append(token)
            if token == "bad-test-token":
                raise InstallationError("Authenticated YMM4 status check failed")
            return {"status": "running", "port": 8765}
        self.status.side_effect = authenticate
        with self.assertRaisesRegex(InstallationError, "Authenticated"):
            self.inspect()
        self.assertEqual(seen, ["valid-test-token", "bad-test-token"])
        self.mcp.assert_not_called()

    def test_missing_profile_base_cannot_hide_different_descriptor_port(self):
        self.write_config(self.classic, env={
            "YMM4_API_BASE": "http://127.0.0.1:8765/api"})
        self.write_config(self.store)
        def authenticate():
            base = __import__("os").environ.get("YMM4_API_BASE")
            return {"status": "running", "port": 8765 if base else 8766}
        self.status.side_effect = authenticate
        with self.assertRaisesRegex(InstallationError, "disagree on the running port"):
            self.inspect()
        self.assertEqual(self.status.call_count, 2)
        self.mcp.assert_not_called()

    def test_ambient_terminal_token_and_descriptor_are_not_trusted(self):
        from unittest.mock import patch
        with patch.dict("os.environ", {
            "YMM4_API_TOKEN": "ambient-wrong-token",
            "YMM4_CONNECTION_FILE": "C:/unrelated/connection.json",
            "YMM4_API_BASE": "http://127.0.0.1:9999/api",
        }):
            def authenticate():
                for key in ("YMM4_API_TOKEN", "YMM4_CONNECTION_FILE", "YMM4_API_BASE"):
                    self.assertNotIn(key, __import__("os").environ)
                return {"status": "running", "port": 8765}
            self.status.side_effect = authenticate
            self.inspect()
            child_env = self.mcp.call_args.kwargs["env"]
            for key in ("YMM4_API_TOKEN", "YMM4_CONNECTION_FILE", "YMM4_API_BASE"):
                self.assertNotIn(key, child_env)
            self.assertEqual(__import__("os").environ["YMM4_API_TOKEN"],
                             "ambient-wrong-token")
            self.assertEqual(__import__("os").environ["YMM4_CONNECTION_FILE"],
                             "C:/unrelated/connection.json")

    def test_each_profile_uses_its_own_authentication_token(self):
        self.write_config(self.classic, env={"YMM4_API_TOKEN": "classic-token"})
        self.write_config(self.store, env={"YMM4_API_TOKEN": "store-token"})
        seen = []
        def authenticate():
            seen.append(__import__("os").environ.get("YMM4_API_TOKEN"))
            return {"status": "running", "port": 8765}
        self.status.side_effect = authenticate
        self.inspect()
        self.assertEqual(seen, ["classic-token", "store-token"])
        self.assertEqual(self.mcp.call_count, 2)
        self.assertEqual(self.mcp.call_args.kwargs["env"]["YMM4_API_TOKEN"],
                         "store-token")

    def test_missing_persistent_server_refuses_to_check_status(self):
        (self.server / "server.py").unlink()
        with self.assertRaisesRegex(InstallationError, "Missing persistent"):
            self.inspect()
        self.status.assert_not_called()

    def test_uninstall_during_stdio_probe_invalidates_accepted_installation(self):
        def probe(_python, server, *, env, expected_port):
            server.unlink()
            return {"tool_count": 4, "status_port": expected_port}

        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "Installation files changed"):
            self.inspect()

    def test_missing_venv_configuration_blocks_acceptance_before_probing(self):
        self.venv_config.unlink()
        with self.assertRaisesRegex(InstallationError, r"Missing persistent.*pyvenv\.cfg"):
            self.inspect()
        self.status.assert_not_called()
        self.mcp.assert_not_called()

    def test_venv_configuration_change_during_probe_blocks_acceptance(self):
        def probe(_python, _server, *, env, expected_port):
            self.venv_config.write_text("home = another-python", encoding="utf-8")
            return {"tool_count": 4, "status_port": expected_port}

        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, r"Installation files changed.*pyvenv\.cfg"):
            self.inspect()

    def test_server_configuration_change_during_probe_blocks_acceptance(self):
        config = self.server / "config.json"
        for before, after in ((None, "{}"), ("{}", '{"model": "new"}'), ("{}", None)):
            with self.subTest(before=before, after=after):
                config.unlink(missing_ok=True)
                if before is not None:
                    config.write_text(before, encoding="utf-8")

                def probe(_python, _server, *, env, expected_port):
                    if after is None:
                        config.unlink()
                    else:
                        config.write_text(after, encoding="utf-8")
                    return {"tool_count": 4, "status_port": expected_port}

                self.mcp.side_effect = probe
                with self.assertRaisesRegex(InstallationError, r"Installation files changed.*config\.json"):
                    self.inspect()

    def test_imported_source_change_during_stdio_probe_invalidates_acceptance(self):
        module = self.server / "ymm4_connection.py"
        module.write_text("old module")
        original = module.stat()

        def probe(_python, _server, *, env, expected_port):
            module.write_text("new module")
            os.utime(module, ns=(original.st_atime_ns, original.st_mtime_ns))
            return {"tool_count": 4, "status_port": expected_port}

        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "Installation files changed.*ymm4_connection.py"):
            self.inspect()

    def test_python_module_added_or_removed_during_stdio_probe_invalidates_acceptance(self):
        module = self.server / "typing.py"

        def probe(_python, _server, *, env, expected_port):
            if module.exists():
                module.unlink()
            else:
                module.write_text("# newly installed module")
            return {"tool_count": 4, "status_port": expected_port}

        self.mcp.side_effect = probe
        for started_present in (False, True):
            with self.subTest(started_present=started_present):
                self.assertEqual(module.exists(), started_present)
                with self.assertRaisesRegex(InstallationError, "Installation (files|Python modules) changed"):
                    self.inspect()

    def test_same_size_file_change_with_unchanged_metadata_is_detected(self):
        descriptor = self.server.parent / "connection.json"
        descriptor.write_text("test")
        real_stat = Path.stat
        for target, error in (
                (self.server / "server.py", "Installation files changed"),
                (descriptor, "Connection descriptor changed")):
            with self.subTest(path=target.name):
                original = target.stat()

                def probe(_python, _script, *, env, expected_port):
                    target.write_text("edit")
                    return {"tool_count": 4, "status_port": expected_port}

                def stat_with_stable_metadata(path, **options):
                    return original if path == target else real_stat(path, **options)

                self.mcp.side_effect = probe
                with patch.object(Path, "stat", stat_with_stable_metadata):
                    with self.assertRaisesRegex(InstallationError, error):
                        self.inspect()

    def test_replacement_with_same_size_and_mtime_invalidates_accepted_installation(self):
        def probe(python, _server, *, env, expected_port):
            original = python.stat()
            replacement = python.with_suffix(".tmp")
            replacement.write_bytes(python.read_bytes())
            os.utime(replacement, ns=(original.st_atime_ns, original.st_mtime_ns))
            replacement.replace(python)
            return {"tool_count": 4, "status_port": expected_port}

        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "Installation files changed"):
            self.inspect()

    def test_stale_store_profile_fails_even_if_classic_is_valid(self):
        self.write_config(self.store, command="C:/old/removed/python.exe")
        with self.assertRaisesRegex(InstallationError, "persistent Python"):
            self.inspect()
        self.status.assert_not_called()

    def test_wrong_script_path_fails(self):
        self.write_config(self.classic, args=["C:/temporary/server.py"])
        with self.assertRaisesRegex(InstallationError, "persistent server"):
            self.inspect()

    def test_relative_profile_paths_do_not_depend_on_probe_working_directory(self):
        previous = Path.cwd()
        try:
            os.chdir(self.server)
            for field, value, error in (
                ("command", str(self.python.relative_to(self.server)), "persistent Python"),
                ("args", ["server.py"], "persistent server"),
            ):
                with self.subTest(field=field):
                    self.write_config(self.classic, **{field: value})
                    with self.assertRaisesRegex(InstallationError, error):
                        self.inspect()
        finally:
            os.chdir(previous)
        self.status.assert_not_called()

    def test_configured_port_is_used_for_live_probe_and_restored(self):
        self.write_config(self.classic, env={"YMM4_API_BASE": "http://127.0.0.1:8765/api"})
        with patch.dict("os.environ", {"YMM4_API_BASE": "http://127.0.0.1:9999/api"}):
            self.status.side_effect = lambda: (
                self.assertEqual(__import__("os").environ["YMM4_API_BASE"],
                                 "http://127.0.0.1:8765/api") or
                {"status": "running", "port": 8765})
            self.inspect()
            self.assertEqual(__import__("os").environ["YMM4_API_BASE"],
                             "http://127.0.0.1:9999/api")

    def test_conflicting_claude_profiles_fail_before_network(self):
        self.write_config(self.classic, env={"YMM4_API_BASE": "http://127.0.0.1:8765/api"})
        self.write_config(self.store, env={"YMM4_API_BASE": "http://127.0.0.1:8766/api"})
        with self.assertRaisesRegex(InstallationError, "disagree"):
            self.inspect()
        self.status.assert_not_called()

    def test_profiles_with_loopback_aliases_agree_on_port(self):
        self.write_config(self.classic, env={"YMM4_API_BASE": "http://localhost:8765/api"})
        self.write_config(self.store, env={"YMM4_API_BASE": "http://127.0.0.1:8765/api/"})
        self.assertEqual(self.inspect()["port"], 8765)
        self.assertEqual(self.status.call_count, 2)
        self.assertEqual(self.mcp.call_count, 2)

    def test_port_mismatch_fails(self):
        self.write_config(self.classic, env={"YMM4_API_BASE": "http://127.0.0.1:9000/api"})
        with self.assertRaisesRegex(InstallationError, "port differs"):
            self.inspect()

    def test_expected_port_rejects_stale_configuration_or_live_status(self):
        self.write_config(self.classic, env={"YMM4_API_BASE": "http://127.0.0.1:8765/api"})
        with self.assertRaisesRegex(InstallationError, "configured port differs"):
            self.inspect(expected_port=8766)
        self.status.assert_not_called()
        self.write_config(self.classic)
        (self.server.parent / "connection.json").write_text("{}", encoding="utf-8")
        with self.assertRaisesRegex(InstallationError, "Running YMM4 port differs"):
            self.inspect(expected_port=8766)
        self.status.assert_called_once()
        self.mcp.assert_not_called()

    def test_expected_port_bounds_fail_before_probing(self):
        for port in (True, 1023, 65536, "8766"):
            with self.subTest(port=port), self.assertRaisesRegex(InstallationError, "1024..65535"):
                self.inspect(expected_port=port)
        self.status.assert_not_called()
        self.mcp.assert_not_called()

    def test_expected_port_requires_default_descriptor_even_with_profile_overrides(self):
        self.write_config(self.classic, env={"YMM4_API_BASE": "http://127.0.0.1:8766/api",
                                            "YMM4_API_TOKEN": "profile-token"})
        descriptor = self.local / "YMM4MCP" / "connection.json"
        descriptor.write_text("{}", encoding="utf-8")
        with patch.dict(os.environ, {"YMM4_CONNECTION_FILE": "unrelated.json",
                                     "YMM4_API_BASE": "http://127.0.0.1:9999/api",
                                     "YMM4_API_TOKEN": "terminal-token"}):
            for descriptor_port in (8765, 8766):
                with self.subTest(descriptor_port=descriptor_port):
                    def authenticate():
                        if os.environ.get("YMM4_CONNECTION_FILE") == str(descriptor):
                            self.assertNotIn("YMM4_API_BASE", os.environ)
                            self.assertNotIn("YMM4_API_TOKEN", os.environ)
                            return {"status": "running", "port": descriptor_port}
                        self.assertEqual(os.environ["YMM4_API_TOKEN"], "profile-token")
                        return {"status": "running", "port": 8766}

                    self.status.reset_mock()
                    self.status.side_effect = authenticate
                    if descriptor_port == 8765:
                        with self.assertRaisesRegex(InstallationError, "descriptor differs"):
                            self.inspect(expected_port=8766)
                    else:
                        self.assertEqual(self.inspect(expected_port=8766)["port"], 8766)
                    self.assertEqual(self.status.call_count, 2)
                    self.assertEqual(os.environ["YMM4_CONNECTION_FILE"], "unrelated.json")

    def test_default_descriptor_change_during_port_check_is_not_accepted(self):
        descriptor = self.local / "YMM4MCP" / "connection.json"
        for remove in (False, True):
            with self.subTest(remove=remove):
                descriptor.write_text('{"port":8765}', encoding="utf-8")

                def authenticate():
                    if os.environ.get("YMM4_CONNECTION_FILE") == str(descriptor):
                        if remove:
                            descriptor.unlink()
                        else:
                            original = descriptor.stat()
                            replacement = descriptor.with_suffix(".new")
                            replacement.write_text('{"port":8766}', encoding="utf-8")
                            os.utime(replacement, ns=(original.st_atime_ns, original.st_mtime_ns))
                            replacement.replace(descriptor)
                    return {"status": "running", "port": 8765}

                self.status.side_effect = authenticate
                with self.assertRaisesRegex(InstallationError, "changed.*connection.json"):
                    self.inspect(expected_port=8765)

    def test_default_descriptor_change_during_profile_probe_is_not_accepted(self):
        descriptor = self.server.parent / "connection.json"
        descriptor.write_text('{"port":8765}', encoding="utf-8")

        def probe(_python, _server, *, env, expected_port):
            replacement = descriptor.with_suffix(".new")
            replacement.write_text('{"port":8765}', encoding="utf-8")
            replacement.replace(descriptor)
            return {"tool_count": 4, "status_port": expected_port}

        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "changed.*connection.json"):
            self.inspect(expected_port=8765)

    def test_default_profile_descriptor_change_is_detected_without_a_port_override(self):
        descriptor = self.server.parent / "connection.json"
        descriptor.write_text('{"port":8765}', encoding="utf-8")

        def probe(_python, _server, *, env, expected_port):
            descriptor.unlink()
            return {"tool_count": 4, "status_port": expected_port}

        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "Connection descriptor changed"):
            self.inspect()

    def test_custom_profile_descriptor_creation_invalidates_acceptance(self):
        descriptor = self.root / "alternate.json"
        self.write_config(self.classic, env={"YMM4_CONNECTION_FILE": str(descriptor),
                                            "YMM4_API_TOKEN": "test-token",
                                            "YMM4_API_BASE": "http://127.0.0.1:8765/api"})

        def probe(_python, _server, *, env, expected_port):
            self.assertEqual(env["YMM4_CONNECTION_FILE"], str(descriptor))
            descriptor.write_text('{"port":8765}', encoding="utf-8")
            return {"tool_count": 4, "status_port": expected_port}

        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "Connection descriptor changed"):
            self.inspect()

    def test_profile_local_appdata_is_used_for_both_probes(self):
        alternate = self.root / "AlternativeLocal"
        descriptor = alternate / "YMM4MCP" / "connection.json"
        descriptor.parent.mkdir(parents=True)
        descriptor.write_text('{"port":8765}', encoding="utf-8")
        self.write_config(self.classic, env={"LOCALAPPDATA": str(alternate)})

        def authenticate():
            self.assertEqual(os.environ["LOCALAPPDATA"], str(alternate))
            return {"status": "running", "port": 8765}

        self.status.side_effect = authenticate
        with patch.dict(os.environ, {"LOCALAPPDATA": str(self.local)}):
            self.assertTrue(self.inspect()["success"])
            self.assertEqual(os.environ["LOCALAPPDATA"], str(self.local))
        self.assertEqual(self.mcp.call_args.kwargs["env"]["LOCALAPPDATA"], str(alternate))

    def test_relative_profile_descriptor_is_not_verified_from_probe_directory(self):
        self.write_config(self.classic, env={"YMM4_CONNECTION_FILE": "connection.json"})
        with self.assertRaisesRegex(InstallationError, "YMM4_CONNECTION_FILE must be an absolute path"):
            self.inspect()
        self.status.assert_not_called()

    def test_external_api_url_rejected_before_network(self):
        self.write_config(self.classic, env={"YMM4_API_BASE": "http://example.org:8765/api"})
        with self.assertRaisesRegex(InstallationError, "loopback"):
            self.inspect()
        self.status.assert_not_called()

    def test_duplicate_json_keys_rejected(self):
        self.classic.write_text('{"mcpServers":{"ymm4":{},"ymm4":{}}}')
        with self.assertRaisesRegex(InstallationError, "Invalid Claude Desktop"):
            self.inspect()

    def test_missing_claude_config_fails(self):
        self.classic.unlink()
        self.classic.parent.rmdir()
        with self.assertRaisesRegex(InstallationError, "No initialized"):
            self.inspect()

    def test_initialized_profile_without_config_fails_even_if_other_profile_is_valid(self):
        self.store.parent.mkdir(parents=True)
        with self.assertRaisesRegex(InstallationError, "Missing Claude Desktop configuration"):
            self.inspect()
        self.status.assert_not_called()
        self.mcp.assert_not_called()

        self.write_config(self.store)
        self.classic.unlink()
        with self.assertRaisesRegex(InstallationError, "Missing Claude Desktop configuration"):
            self.inspect()
        self.status.assert_not_called()
        self.mcp.assert_not_called()

    def test_uninitialized_store_package_does_not_require_configuration(self):
        (self.local / "Packages" / "Claude_Test").mkdir(parents=True)
        self.assertEqual(self.inspect()["claude_profiles_checked"], 1)

    def test_invalid_authenticated_status_fails(self):
        self.status.return_value = {"status": "stopped", "port": 8765}
        with self.assertRaisesRegex(InstallationError, "Authenticated"):
            self.inspect()


    def test_ambient_terminal_port_is_not_used_for_unconfigured_profile(self):
        # Claude's entry has no YMM4_API_BASE; use the installed connection
        # descriptor/default instead of an unrelated terminal override.
        with patch.dict("os.environ", {"YMM4_API_BASE": "http://127.0.0.1:9999/api"}):
            def probe():
                self.assertNotIn("YMM4_API_BASE", __import__("os").environ)
                return {"status": "running", "port": 8765}
            self.status.side_effect = probe
            self.assertTrue(self.inspect()["success"])
            self.assertEqual(__import__("os").environ["YMM4_API_BASE"],
                             "http://127.0.0.1:9999/api")

    def test_concurrent_config_replacement_is_not_accepted(self):
        def probe():
            # Simulate a second installer changing the command after the
            # first validation, while authenticated status still succeeds.
            self.write_config(self.classic, command="C:/old/python.exe")
            return {"status": "running", "port": 8765}
        self.status.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "changed during"):
            self.inspect()
        self.status.assert_called_once()

    def test_concurrent_config_removal_is_not_accepted(self):
        def probe():
            self.classic.unlink()
            return {"status": "running", "port": 8765}
        self.status.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "changed during"):
            self.inspect()

    def test_oversized_claude_config_fails_before_network(self):
        # Large settings files must not be read without a memory bound.
        self.classic.write_text('{"padding":"' + "x" * (1024 * 1024) + '"}')
        with self.assertRaises(InstallationError):
            self.inspect()
        self.status.assert_not_called()

    def test_stable_config_with_explicit_port_still_passes(self):
        self.write_config(self.classic, env={
            "YMM4_API_BASE": "http://127.0.0.1:8765/api"})
        self.assertEqual(self.inspect()["port"], 8765)


    def test_broken_stdio_server_blocks_acceptance(self):
        self.mcp.side_effect = RuntimeError("MCP server failed to start")
        with self.assertRaises(RuntimeError):
            self.inspect()
        self.status.assert_called_once()

    def test_stdio_missing_required_tools_blocks_acceptance(self):
        self.mcp.side_effect = None
        self.mcp.return_value = {"tool_count": 0}
        with self.assertRaisesRegex(InstallationError, "tool discovery failed"):
            self.inspect()

    def test_stdio_status_failure_cannot_be_hidden_by_direct_http_success(self):
        self.mcp.side_effect = [
            {"tool_count": 4, "status_port": 8765},
            {"tool_count": 4, "status_port": 8766},
        ]
        self.write_config(self.store)
        with self.assertRaisesRegex(InstallationError, "status port was not verified"):
            self.inspect()
        self.assertEqual(self.status.call_count, 2)

    def test_stdio_and_http_must_observe_the_same_plugin_version(self):
        self.status.return_value = {"status": "running", "port": 8765, "version": "1.5.0"}
        for version in ("1.4.9", None, "1.5.0"):
            with self.subTest(version=version):
                self.mcp.side_effect = None
                self.mcp.return_value = {"tool_count": 4, "status_port": 8765,
                                         "status_version": version}
                if version == "1.5.0":
                    self.assertEqual(self.inspect()["version"], version)
                else:
                    with self.assertRaisesRegex(InstallationError, "status version"):
                        self.inspect()

    def test_expected_release_version_rejects_stale_or_missing_version(self):
        (self.server.parent / "connection.json").write_text("{}")
        for version in ("1.4.9", None):
            with self.subTest(version=version):
                self.status.return_value = {"status": "running", "port": 8765, "version": version}
                self.mcp.side_effect = None
                self.mcp.return_value = {"tool_count": 4, "status_port": 8765,
                                         "status_version": version}
                with self.assertRaisesRegex(InstallationError, "expected release version"):
                    self.inspect(expected_version="1.5.0")
                self.mcp.assert_not_called()

    def test_expected_release_version_matches_all_profiles_and_stdio(self):
        self.write_config(self.store)
        (self.server.parent / "connection.json").write_text("{}")
        self.status.return_value = {"status": "running", "port": 8765, "version": "1.5.0"}
        self.mcp.side_effect = None
        self.mcp.return_value = {"tool_count": 4, "status_port": 8765, "status_version": "1.5.0"}
        self.assertEqual(self.inspect(expected_version="1.5.0")["version"], "1.5.0")
        self.assertEqual(self.status.call_count, 3)
        self.assertEqual(self.mcp.call_count, 2)

    def test_version_check_requires_default_descriptor_despite_a_healthy_profile_override(self):
        custom = self.root / "custom-connection.json"
        custom.write_text("{}")
        self.write_config(self.classic, env={"YMM4_CONNECTION_FILE": str(custom)})
        self.status.return_value = {"status": "running", "port": 8765, "version": "1.5.0"}
        self.mcp.side_effect = None
        self.mcp.return_value = {"tool_count": 4, "status_port": 8765, "status_version": "1.5.0"}
        with self.assertRaisesRegex(InstallationError, "descriptor is unavailable"):
            self.inspect(expected_version="1.5.0")
        self.status.assert_not_called()
        self.mcp.assert_not_called()

    def test_version_check_rejects_a_default_connection_hidden_by_profile_overrides(self):
        descriptor = self.server.parent / "connection.json"
        descriptor.write_text("{}")
        self.write_config(self.classic, env={"YMM4_API_TOKEN": "profile-test-only",
                                           "YMM4_API_BASE": "http://127.0.0.1:8765/api"})
        self.mcp.side_effect = None
        self.mcp.return_value = {"tool_count": 4, "status_port": 8765, "status_version": "1.5.0"}

        for port, version, error in ((8766, "1.5.0", "descriptor differs from the expected port"),
                                     (8765, "1.4.9", "descriptor version"),
                                     (8765, "1.5.0", None)):
            with self.subTest(port=port, version=version):
                looked_up = []

                def authenticate():
                    looked_up.append(os.environ.get("YMM4_CONNECTION_FILE"))
                    if looked_up[-1] == str(descriptor):
                        self.assertNotIn("YMM4_API_BASE", os.environ)
                        self.assertNotIn("YMM4_API_TOKEN", os.environ)
                        return {"status": "running", "port": port, "version": version}
                    return {"status": "running", "port": 8765, "version": "1.5.0"}

                self.status.side_effect = authenticate
                if error is None:
                    self.assertTrue(self.inspect(expected_version="1.5.0")["success"])
                else:
                    with self.assertRaisesRegex(InstallationError, error):
                        self.inspect(expected_version="1.5.0")
                self.assertEqual(looked_up, [None, str(descriptor)])

    def test_invalid_expected_version_fails_before_probing(self):
        for version in ("v1.5.0", "1.5", "1.5.0\n", 150):
            with self.subTest(version=version):
                with self.assertRaisesRegex(InstallationError, "MAJOR.MINOR.PATCH"):
                    self.inspect(expected_version=version)
        self.status.assert_not_called()
        self.mcp.assert_not_called()

    def test_command_line_passes_expected_version_to_inspection(self):
        with (patch.object(check_installation.sys, "platform", "win32"),
              patch.dict(os.environ, LOCALAPPDATA=str(self.local), APPDATA=str(self.appdata)),
              patch.object(check_installation, "inspect_installation", return_value={"success": True}) as inspect,
              patch("builtins.print")):
            self.assertEqual(check_installation.main(["--expected-version", "1.5.0"]), 0)
        inspect.assert_called_once_with(self.local, self.appdata, expected_port=None, expected_version="1.5.0")

    def test_profiles_cannot_pass_with_different_versions_on_the_same_port(self):
        self.write_config(self.store)
        self.status.side_effect = [
            {"status": "running", "port": 8765, "version": "1.5.0"},
            {"status": "running", "port": 8765, "version": "1.4.9"},
        ]
        with self.assertRaisesRegex(InstallationError, "disagree on the running version"):
            self.inspect()
        self.mcp.assert_not_called()

    def test_default_descriptor_must_reach_the_same_version_on_the_expected_port(self):
        descriptor = self.server.parent / "connection.json"
        descriptor.write_text("{}")
        self.status.side_effect = [
            {"status": "running", "port": 8765, "version": "1.5.0"},
            {"status": "running", "port": 8765, "version": "1.4.9"},
        ]
        self.mcp.side_effect = None
        self.mcp.return_value = {"tool_count": 4, "status_port": 8765,
                                 "status_version": "1.5.0"}
        with self.assertRaisesRegex(InstallationError, "descriptor version"):
            self.inspect(expected_port=8765)

    def test_claude_profile_environment_is_used_for_stdio(self):
        self.write_config(self.classic, env={
            "YMM4_API_BASE": "http://127.0.0.1:8765/api",
            "GEMINI_API_KEY": "dummy-test-only"})
        self.inspect()
        child_env = self.mcp.call_args.kwargs["env"]
        self.assertEqual(child_env["YMM4_API_BASE"], "http://127.0.0.1:8765/api")
        self.assertEqual(child_env["GEMINI_API_KEY"], "dummy-test-only")

    def test_windows_profile_env_names_are_case_insensitive(self):
        descriptor = self.root / "custom-connection.json"
        descriptor.write_text("{}")
        base = "http://127.0.0.1:8765/api"
        self.write_config(self.classic, env={
            "ymm4_api_base": base,
            "Ymm4_Api_Token": "classic-token",
            "Ymm4_Connection_File": str(descriptor),
        })

        def authenticate():
            self.assertEqual(os.environ.get("YMM4_API_BASE"), base)
            self.assertEqual(os.environ.get("YMM4_API_TOKEN"), "classic-token")
            self.assertEqual(os.environ.get("YMM4_CONNECTION_FILE"), str(descriptor))
            return {"status": "running", "port": 8765}

        def probe(_python, _server, *, env, expected_port):
            self.assertEqual(env.get("YMM4_API_BASE"), base)
            self.assertEqual(env.get("YMM4_API_TOKEN"), "classic-token")
            self.assertEqual(env.get("YMM4_CONNECTION_FILE"), str(descriptor))
            descriptor.write_text('{"changed":true}')
            return {"tool_count": 4, "status_port": expected_port}

        self.status.side_effect = authenticate
        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "Connection descriptor changed"):
            self.inspect()
        self.status.assert_called_once()
        self.mcp.assert_called_once()

    def test_windows_profile_rejects_case_variants_of_the_same_env_name(self):
        self.write_config(self.classic, env={
            "YMM4_API_BASE": "http://127.0.0.1:8765/api",
            "ymm4_api_base": "http://127.0.0.1:8766/api",
        })
        with self.assertRaisesRegex(InstallationError, "Duplicate Claude Desktop environment name"):
            self.inspect()
        self.status.assert_not_called()
        self.mcp.assert_not_called()

    def test_terminal_port_is_not_inherited_by_stdio(self):
        with patch.dict("os.environ", {"YMM4_API_BASE": "http://127.0.0.1:9999/api"}):
            self.inspect()
            self.assertNotIn("YMM4_API_BASE", self.mcp.call_args.kwargs["env"])

    def test_profile_change_during_stdio_blocks_acceptance(self):
        def probe(_python, _server, *, env, expected_port):
            self.write_config(self.classic, command="C:/old/python.exe")
            return {"tool_count": 4, "status_port": expected_port}
        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "changed during"):
            self.inspect()

    def test_store_profile_initialized_during_stdio_blocks_acceptance(self):
        def probe(_python, _server, *, env, expected_port):
            self.write_config(self.store, env={"YMM4_API_BASE": "http://127.0.0.1:8766/api"})
            return {"tool_count": 4, "status_port": expected_port}
        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "profiles changed during"):
            self.inspect()
        self.assertEqual(self.mcp.call_count, 1)
        self.assertEqual(self.status.call_count, 1)

        # The subsequent run sees the new profile and rejects its old port.
        with self.assertRaisesRegex(InstallationError, "differs from the running"):
            self.inspect()

    def test_new_store_profile_directory_without_config_blocks_acceptance(self):
        def probe(_python, _server, *, env, expected_port):
            self.store.parent.mkdir(parents=True)
            return {"tool_count": 4, "status_port": expected_port}

        self.mcp.side_effect = probe
        with self.assertRaisesRegex(InstallationError, "profiles changed during"):
            self.inspect()
        self.assertEqual(self.mcp.call_count, 1)

    def test_non_string_claude_env_rejected_before_network(self):
        self.write_config(self.classic, env={"GEMINI_API_KEY": 123})
        with self.assertRaisesRegex(InstallationError, "env is malformed"):
            self.inspect()
        self.status.assert_not_called()
        self.mcp.assert_not_called()


if __name__ == "__main__":
    unittest.main()
