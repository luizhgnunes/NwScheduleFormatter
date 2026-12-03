using NwScheduleFormatter.Data.Enums;

namespace NwScheduleFormatter.Models;

public class Presentation : Speech
{
    public string Assistant { get; set; }
    public Location Location { get; set; }
}
