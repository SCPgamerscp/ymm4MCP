using YMM4McpPlugin;

static void Check(bool value, string message)
{
    if (!value) throw new Exception(message);
}

Check(await ExportTaskDeadline.WaitForCompletion(
    Task.CompletedTask, DateTime.UtcNow.AddSeconds(2), CancellationToken.None) == ExportTaskOutcome.Completed,
    "A completed native export must succeed");

Check(await ExportTaskDeadline.WaitForCompletion(
    Task.FromResult(true), DateTime.UtcNow.AddSeconds(2), CancellationToken.None) == ExportTaskOutcome.Completed,
    "A positive native result must allow output verification");
Check(await ExportTaskDeadline.WaitForCompletion(
    Task.FromResult(false), DateTime.UtcNow.AddSeconds(2), CancellationToken.None) == ExportTaskOutcome.Failed,
    "A false native result must prevent output verification");
Check(await ExportTaskDeadline.WaitForCompletion(
    new ValueTask<bool>(false).AsTask(), DateTime.UtcNow.AddSeconds(2), CancellationToken.None) == ExportTaskOutcome.Failed,
    "A false result from a converted ValueTask must also prevent output verification");

var never = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
Check(await ExportTaskDeadline.WaitForCompletion(
    never.Task, DateTime.UtcNow.AddMilliseconds(-1), CancellationToken.None) == ExportTaskOutcome.TimedOut,
    "An already-expired deadline must not await the native task");
Check(await ExportTaskDeadline.WaitForCompletion(
    never.Task, DateTime.UtcNow.AddMilliseconds(50), CancellationToken.None) == ExportTaskOutcome.TimedOut,
    "A hung native export must time out");

var nativeDeadline = new DateTime(2026, 11, 1, 0, 0, 1, DateTimeKind.Utc);
foreach (bool nativeResult in new[] { true, false })
{
    var nativeCompletion = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
    var clock = nativeDeadline.AddSeconds(-1);
    var wait = ExportTaskDeadline.WaitForCompletion(nativeCompletion.Task, nativeDeadline,
        CancellationToken.None, () => clock);
    // Advance the job's clock without waiting for the timer to be scheduled.
    clock = nativeDeadline;
    nativeCompletion.SetResult(nativeResult);
    Check(await wait == ExportTaskOutcome.TimedOut,
        "A native result first observed at the deadline must time out, regardless of its value");
}

bool failed = false;
try
{
    await ExportTaskDeadline.WaitForCompletion(
        Task.FromException(new InvalidOperationException("native encoder failed")),
        DateTime.UtcNow.AddSeconds(2), CancellationToken.None);
}
catch (InvalidOperationException) { failed = true; }
Check(failed, "Native exporter failures must be propagated");

using var nativeCancellation = new CancellationTokenSource();
nativeCancellation.Cancel();
foreach (Task native in new[] {
    Task.FromCanceled(nativeCancellation.Token),
    Task.FromException(new OperationCanceledException("YMM4 stopped its own encoder")) })
{
    Check(await ExportTaskDeadline.WaitForCompletion(
        native, DateTime.UtcNow.AddSeconds(2), CancellationToken.None) == ExportTaskOutcome.Failed,
        "A native cancellation without an MCP cancel request must be reported as an export failure");
}

var inspectionTime = new DateTime(2026, 11, 1, 0, 0, 0, DateTimeKind.Utc);
var inspectionDeadline = inspectionTime.AddSeconds(1);
var lateInspection = ExportTaskDeadline.TryInspectOutput(() =>
{
    inspectionTime = inspectionDeadline;
    return "valid output";
}, inspectionDeadline, CancellationToken.None, out var lateResult, () => inspectionTime);
Check(!lateInspection && lateResult == null,
    "A valid file inspected at or after the deadline must not be published");

Check(!ExportTaskDeadline.TryInspectOutput<string>(
    () => throw new Exception("An expired job must not read its output"),
    inspectionDeadline, CancellationToken.None, out _, () => inspectionTime),
    "Verification must not start after its deadline");
inspectionTime = inspectionDeadline.AddMilliseconds(-1);
Check(ExportTaskDeadline.TryInspectOutput(() => "valid output", inspectionDeadline,
    CancellationToken.None, out var onTimeResult, () => inspectionTime) && onTimeResult == "valid output",
    "An on-time inspection must publish its result");

using var cancelledInspection = new CancellationTokenSource();
try
{
    ExportTaskDeadline.TryInspectOutput(() =>
    {
        cancelledInspection.Cancel();
        return "valid output";
    }, inspectionDeadline, cancelledInspection.Token, out _, () => inspectionTime);
    throw new Exception("A cancellation during inspection must prevent publication");
}
catch (OperationCanceledException) { }

using var cancellation = new CancellationTokenSource();
cancellation.CancelAfter(20);
bool cancelled = false;
try
{
    await ExportTaskDeadline.WaitForCompletion(
        never.Task, DateTime.UtcNow.AddSeconds(2), cancellation.Token);
}
catch (OperationCanceledException) { cancelled = true; }
Check(cancelled, "Cancellation must interrupt the native export wait");

var tracker = new NativeExportTaskTracker();
var active = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
int invocations = 0;

(bool invoked, string method, string target, Task? task) Start(Task? task)
{
    invocations++;
    return (true, "OutputAsync", "Project", task);
}

using var cancelledDuringPreparation = new CancellationTokenSource();
cancelledDuringPreparation.Token.ThrowIfCancellationRequested();
cancelledDuringPreparation.Cancel();
cancelled = false;
try
{
    tracker.TryStart(() => Start(active.Task), Task.CompletedTask, cancelledDuringPreparation.Token);
}
catch (OperationCanceledException) { cancelled = true; }
Check(cancelled && invocations == 0 && !tracker.CompletionUnknown,
    "Cancellation after preparation starts must prevent the native call");

var verification = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
var first = tracker.TryStart(() =>
{
    Check(tracker.TryStart(() => Start(null), Task.CompletedTask) is null,
        "A reentrant dispatcher call must not start another exporter during invocation");
    return Start(active.Task);
}, verification.Task);
Check(first?.task == active.Task,
    "The first native export must start and expose its Task");
Check(await ExportTaskDeadline.WaitForCompletion(
    active.Task, DateTime.UtcNow.AddMilliseconds(-1), CancellationToken.None) == ExportTaskOutcome.TimedOut,
    "The MCP job may time out even while the native export is running");
Check(tracker.TryStart(() => Start(null), Task.CompletedTask) is null && invocations == 1,
    "A timed-out wait must not allow another native export while the encoder runs");

using var stopped = new CancellationTokenSource();
stopped.Cancel();
cancelled = false;
try
{
    await ExportTaskDeadline.WaitForCompletion(
        active.Task, DateTime.UtcNow.AddSeconds(2), stopped.Token);
}
catch (OperationCanceledException) { cancelled = true; }
Check(cancelled && tracker.TryStart(() => Start(null), Task.CompletedTask) is null && invocations == 1,
    "A cancelled wait must also leave the native exporter protected");

active.SetResult(true);
Check(tracker.TryStart(() => Start(Task.CompletedTask), Task.CompletedTask) is null && invocations == 1,
    "Native completion must not release the exporter while the job is verifying its output");
verification.SetResult();
var fault = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
Check(tracker.TryStart(() => Start(fault.Task), Task.CompletedTask)?.task == fault.Task && invocations == 2,
    "A verified export must release the exporter for another job");
fault.SetException(new InvalidOperationException("encoder failed after the wait ended"));
Check(tracker.TryStart(() => (false, "", "", null), never.Task)?.invoked == false,
    "Discovery without invoking an exporter must not reserve it");
Check(tracker.TryStart(() => Start(Task.CompletedTask), Task.CompletedTask)?.invoked == true && invocations == 3,
    "A faulted native task must release the exporter, including after unsuccessful discovery");
Check(tracker.TryStart(() => Start(null), Task.CompletedTask)?.invoked == true && invocations == 4 &&
      tracker.CompletionUnknown, "An invoked exporter that does not return a Task has an unknown outcome");
Check(tracker.TryStart(() => Start(Task.CompletedTask), Task.CompletedTask) is null && invocations == 4,
    "An unknown native outcome must not allow a second export");

var throwingTracker = new NativeExportTaskTracker();
try
{
    throwingTracker.TryStart(() => throw new System.Reflection.TargetInvocationException(
        new InvalidOperationException("started host then threw")), Task.CompletedTask);
    throw new Exception("A synchronous host failure should reach the job handler");
}
catch (System.Reflection.TargetInvocationException) { }
Check(throwingTracker.CompletionUnknown &&
      throwingTracker.TryStart(() => Start(Task.CompletedTask), Task.CompletedTask) is null,
    "A host call that throws before returning its Task must not allow a second export");

Console.WriteLine("Export task deadline regression tests passed");
