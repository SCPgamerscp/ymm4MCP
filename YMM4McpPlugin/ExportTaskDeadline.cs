using System;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;

namespace YMM4McpPlugin
{
    internal enum ExportTaskOutcome
    {
        Completed,
        TimedOut,
        Failed
    }

    internal static class ExportTaskDeadline
    {
        // Output inspection can block in a file read. Check the deadline
        // again before accepting its result, even if the read succeeded.
        internal static bool TryInspectOutput<T>(Func<T> inspect, DateTime deadlineUtc,
            CancellationToken cancellationToken, out T result, Func<DateTime>? utcNow = null)
        {
            utcNow ??= static () => DateTime.UtcNow;
            result = default!;
            cancellationToken.ThrowIfCancellationRequested();
            if (utcNow() >= deadlineUtc) return false;

            var observed = inspect();
            cancellationToken.ThrowIfCancellationRequested();
            if (utcNow() >= deadlineUtc) return false;
            result = observed;
            return true;
        }

        // The native export Task may never complete. Cancellation and timeout
        // must both interrupt the MCP job's wait without blocking the edit lock.
        internal static async Task<ExportTaskOutcome> WaitForCompletion(
            Task nativeTask, DateTime deadlineUtc, CancellationToken cancellationToken,
            Func<DateTime>? utcNow = null)
        {
            ArgumentNullException.ThrowIfNull(nativeTask);
            utcNow ??= static () => DateTime.UtcNow;
            cancellationToken.ThrowIfCancellationRequested();
            var remaining = deadlineUtc - utcNow();
            if (remaining <= TimeSpan.Zero) return ExportTaskOutcome.TimedOut;

            using var timerCancellation = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            var timer = Task.Delay(remaining, timerCancellation.Token);
            var completed = await Task.WhenAny(nativeTask, timer);
            cancellationToken.ThrowIfCancellationRequested();
            if (completed != nativeTask) return ExportTaskOutcome.TimedOut;

            timerCancellation.Cancel();
            // A delayed timer and a native completion can both become ready
            // after the deadline. Winning WhenAny alone does not prove timeliness.
            if (utcNow() >= deadlineUtc) return ExportTaskOutcome.TimedOut;
            try
            {
                await nativeTask; // Propagate other native exporter errors to the job handler.
            }
            catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
            {
                // YMM4 stopped the encoder independently of the MCP cancel request.
                return ExportTaskOutcome.Failed;
            }
            if (nativeTask is Task<bool> result && !await result)
                return ExportTaskOutcome.Failed;
            return ExportTaskOutcome.Completed;
        }
    }

    // Accessed on the YMM4 dispatcher. Cancelling the MCP wait does not
    // cancel the encoder Task, which may still be using the native exporter.
    internal sealed class NativeExportTaskTracker
    {
        private Task? pending;
        private Task? jobFinished;
        private bool starting;
        internal bool CompletionUnknown { get; private set; }

        internal (bool invoked, string method, string target, Task? task)? TryStart(
            Func<(bool invoked, string method, string target, Task? task)> start,
            Task finished,
            CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (starting || CompletionUnknown || pending is { IsCompleted: false } ||
                jobFinished is { IsCompleted: false })
                return null;

            pending = null;
            jobFinished = null;
            // A native call can pump the dispatcher before returning a Task.
            starting = true;
            try
            {
                var invocation = start();
                pending = invocation.task;
                // Hold the exporter through file verification so another MCP job
                // cannot overwrite the result before this job records its outcome.
                if (invocation.invoked)
                    jobFinished = finished;
                CompletionUnknown = invocation.invoked && pending == null;

                // A failure may arrive after the MCP job stopped waiting.
                if (pending is { } task)
                    _ = task.ContinueWith(static completed => { _ = completed.Exception; },
                        CancellationToken.None,
                        TaskContinuationOptions.OnlyOnFaulted | TaskContinuationOptions.ExecuteSynchronously,
                        TaskScheduler.Default);

                return invocation;
            }
            catch (TargetInvocationException)
            {
                // The host was entered and may have launched work before throwing.
                CompletionUnknown = true;
                throw;
            }
            finally { starting = false; }
        }
    }
}
