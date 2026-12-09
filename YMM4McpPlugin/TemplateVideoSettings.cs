using System;
using System.Text.Json;

namespace YMM4McpPlugin
{
    internal readonly record struct TemplateVideoSettings(int? Fps, int? Width, int? Height)
    {
        internal static TemplateVideoSettings Parse(JsonElement value)
        {
            if (value.ValueKind != JsonValueKind.Object)
                throw new ArgumentException("expected_template_video_settings must be an object");

            int? fps = null, width = null, height = null;
            foreach (var field in value.EnumerateObject())
            {
                if (field.Value.ValueKind != JsonValueKind.Number ||
                    !field.Value.TryGetInt32(out int number) || number < 1)
                    throw new ArgumentException("Expected template video settings must be positive integers");
                switch (field.Name)
                {
                    case "fps" when fps == null && number <= 240:
                        fps = number;
                        break;
                    case "width" when width == null && number <= 16384:
                        width = number;
                        break;
                    case "height" when height == null && number <= 16384:
                        height = number;
                        break;
                    default:
                        throw new ArgumentException("Unexpected, duplicate, or out-of-range template video setting");
                }
            }
            if (fps == null && width == null && height == null)
                throw new ArgumentException("At least one expected template video setting is required");
            return new(fps, width, height);
        }

        internal bool Matches((int? fps, int? width, int? height) observed) =>
            (Fps == null || observed.fps == Fps) &&
            (Width == null || observed.width == Width) &&
            (Height == null || observed.height == Height);
    }
}
