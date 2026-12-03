using System.ComponentModel;
using System.Reflection;

namespace NwScheduleFormatter.Data.Enums;

/// <summary>
/// Provides extension methods for enum types.
/// </summary>
public static class EnumExtensions
{
    /// <summary>
    /// Gets the description of an enum value from its DescriptionAttribute.
    /// If no DescriptionAttribute is found, returns the enum value's name.
    /// </summary>
    /// <typeparam name="T">The enum type.</typeparam>
    /// <param name="value">The enum value.</param>
    /// <returns>The description or the enum value's name if no description is found.</returns>
    public static string GetDescription<T>(this T value) where T : Enum
    {
        var field = value.GetType()
            .GetField(value.ToString());

        if (field is null)
        {
            return value.ToString();
        }

        var descriptionAttribute = field
            .GetCustomAttribute<DescriptionAttribute>();

        return descriptionAttribute?.Description ?? value.ToString();
    }
}
