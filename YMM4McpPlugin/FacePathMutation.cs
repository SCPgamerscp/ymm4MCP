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

        internal static string? AddToRevisionState(object item, string state, out string? facePath)
        {
            facePath = null;
            if (!item.GetType().Name.Contains("Face", StringComparison.OrdinalIgnoreCase))
                return state;
            try
            {
                var property = item.GetType().GetProperty("FacePath", ItemProperties);
                object? owner = item;
                if (property == null)
                {
                    owner = FindFaceParameter(item)?.GetValue(item);
                    property = owner?.GetType().GetProperty("FacePath", ItemProperties);
                }
                if (property == null || owner == null)
                    return null;
                var value = property.GetValue(owner);
                if (value is string path)
                {
                    facePath = path;
                    return state + "\u001f" + path;
                }
                // A readable property may have no expression selected.
                return value == null ? state : null;
            }
            catch (Exception)
            {
                // The item can still be listed, but its revision is unavailable.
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
