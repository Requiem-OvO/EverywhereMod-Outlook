using System.Text.Json.Serialization;

namespace Outlook.Configuration;

/// <summary>
/// Mod-owned serialization context. Never touch the global <see cref="System.Text.Json.JsonSerializerOptions.Default"/>
/// so that mod types are not cached in host reflection caches (required for collectible hot unload).
/// </summary>
// Property names are intentionally NOT renamed: the host settings engine addresses properties by their
// CLR name (PascalCase), so a camelCase naming policy would make every write land on a different key
// than the one the engine patches, producing duplicated properties on disk.
[JsonSourceGenerationOptions(
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    WriteIndented = true)]
[JsonSerializable(typeof(OutlookSettings))]
[JsonSerializable(typeof(OutlookAccountSettings))]
public sealed partial class OutlookSettingsJsonContext : JsonSerializerContext;