namespace SharePoint.Lists.Modeling;

/// <summary>Which numbers a Number or Currency column cannot hold, whatever its settings.</summary>
internal static class NumberColumns
{
    /// <summary>How many digits of a number SharePoint gives back (verified on a tenant).</summary>
    public const int Digits = 15;

    /// <summary>The first whole number with more digits than that.</summary>
    private const decimal TooLong = 1_000_000_000_000_000;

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
