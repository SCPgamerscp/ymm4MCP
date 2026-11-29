using System;
using System.Linq;
using System.Reflection;

namespace YMM4McpPlugin
{
    internal static class FacePathMutation
    {
        private const BindingFlags ItemProperties = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance;

        internal static PropertyInfo? FindFaceParameter(object item) =>
            item.GetType().GetProperties(ItemProperties)
                .FirstOrDefault(p => p.Name.Contains("FaceParameter") || p.Name.Contains("FaceParam"));

        internal static string? ReadCurrentPath(object item)
        {
            if (!item.GetType().Name.Contains("Face", StringComparison.OrdinalIgnoreCase))
                return null;
            try
            {
                var direct = item.GetType().GetProperty("FacePath", ItemProperties);
                if (direct != null)
                    return direct.GetValue(item) as string;
                var parameters = FindFaceParameter(item)?.GetValue(item);
                return parameters?.GetType().GetProperty("FacePath", ItemProperties)
                    ?.GetValue(parameters) as string;
            }
            catch (Exception)
            {
                // A transient host getter failure must not break timeline listing.
                return null;
            }
        }

        internal static string SetAndVerify(string expected, Action set, Func<object?> read)
        {
            set();
            if (read() is string observed && string.Equals(observed, expected, StringComparison.Ordinal))
                return observed;
            throw new InvalidOperationException("FacePath readback did not match the requested value");
        }
    }
}
