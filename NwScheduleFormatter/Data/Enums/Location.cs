using System.ComponentModel;

namespace NwScheduleFormatter.Data.Enums;

/// <summary>
/// Represents the physical location/room where a designation is assigned.
/// </summary>
public enum Location : byte
{
    /// <summary>
    /// Main Hall (Salão Principal).
    /// </summary>
    [Description("Salão Principal")]
    MainHall = 1,

    /// <summary>
    /// Room B (Sala B).
    /// </summary>
    [Description("Sala B")]
    RoomB = 2,

    /// <summary>
    /// Room C (Sala C).
    /// </summary>
    [Description("Sala C")]
    RoomC = 3
}
