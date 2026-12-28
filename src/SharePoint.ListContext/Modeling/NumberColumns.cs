using System.Globalization;

namespace SharePoint.Lists.Modeling;

/// <summary>What a Number or Currency column keeps of a number, and which it cannot hold, whatever its settings.</summary>
internal static class NumberColumns
{
    /// <summary>How many digits of a number SharePoint gives back (verified on a tenant).</summary>
    public const int Digits = 15;

    /// <summary>The first whole number with more digits than that.</summary>
    private const decimal TooLong = 1_000_000_000_000_000;

    /// <summary>
    /// A number that was read, with the digits that SharePoint keeps. .NET's own conversion depends on its version: it rounds to 15 digits before .NET 11, and not at all
    /// since, which gives the digits that a <c>double</c> has beside those of the number it stands for.
    /// </summary>
    /// <exception cref="OverflowException">It is too large for a <c>decimal</c>.</exception>
    public static decimal DecimalOf(double read)
    {
        var number = decimal.Parse(read.ToString($"G{Digits}", CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture);

        // The nought of a number that is too small for a decimal has a sign, or many decimals, which would be shown.
        return number == 0 ? 0 : number;
    }

    /// <summary>A number as a property of text has it, such as one that a formula gives.</summary>
    public static string TextOf(double read) => read.ToString(CultureInfo.InvariantCulture);

    /// <summary>Whether a value is NaN or an infinity.</summary>
    public static bool IsNotFinite(object value) =>
        value switch
        {
            double number => !double.IsFinite(number),
            float number => !float.IsFinite(number),
            _ => false,
        };

    /// <summary>
    /// Whether a value is a whole number with more digits than a column keeps, not counting the zeros at its end. A number with a fraction is not one, since what C# makes of
    /// <c>1m / 3</c> is only as good as its digits anyway, nor is a <c>double</c>, which holds no more than the column does.
    /// </summary>
    public static bool IsTooLong(object? value)
    {
        decimal? whole = value switch
        {
            long number => number,
            ulong number => number,
            decimal number when decimal.IsInteger(number) => number,
            _ => null,
        };
        if (whole is not { } left)
        {
            return false;
        }

        while (left != 0 && left % 10 == 0)
        {
            left /= 10;
        }

        return Math.Abs(left) >= TooLong;
    }
}
