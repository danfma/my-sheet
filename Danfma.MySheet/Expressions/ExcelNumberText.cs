using System.Globalization;

namespace Danfma.MySheet.Expressions;

/// <summary>
/// Parses Excel formula number text using the invariant grammar measured against Aspose.Cells 26.7.0.
/// Leading/trailing ASCII spaces are ignored (tabs are not). One leading <c>$</c> or <c>€</c> may precede
/// accounting parentheses, while euro may also occur immediately before or after their closing parenthesis.
/// A sign may combine with currency but not parentheses. Parentheses, including an unmatched opening one,
/// negate the value. With one comma, the final group has 2-5 digits without a decimal suffix and exactly 3
/// with one; with multiple commas, the first group has 1-4 digits and every later group has exactly 3.
/// Exponent notation is limited to -308..307; subnormal results at or below 1e-308 flush to zero, while
/// smaller nonzero text is rejected. One trailing percent, inside or outside parentheses, divides by 100;
/// currency and percent cannot be combined. Date, time, fraction and Boolean text remain dedicated concerns.
/// </summary>
internal static class ExcelNumberText
{
    public static bool TryParse(string text, out double number)
    {
        var span = text.AsSpan();
        while (!span.IsEmpty && span[0] == ' ')
            span = span[1..];
        while (!span.IsEmpty && span[^1] == ' ')
            span = span[..^1];

        if (span.IsEmpty)
        {
            number = 0;
            return false;
        }

        var sign = 1;
        var hasSign = false;
        if (span[0] is '+' or '-')
        {
            hasSign = true;
            sign = span[0] == '-' ? -1 : 1;
            span = span[1..];
        }

        var currency = false;
        if (!span.IsEmpty && span[0] is '$' or '€')
        {
            currency = true;
            span = span[1..];
            while (!span.IsEmpty && span[0] == ' ')
                span = span[1..];
            if (!span.IsEmpty && span[0] is '+' or '-')
            {
                hasSign = true;
                sign *= span[0] == '-' ? -1 : 1;
                span = span[1..];
            }
        }

        var negativeParentheses = !span.IsEmpty && span[0] == '(';
        if (negativeParentheses)
        {
            if (hasSign)
            {
                number = 0;
                return false;
            }
            span = span[1..];
            if (!span.IsEmpty && span[0] is '$' or '€')
            {
                currency = true;
                span = span[1..];
            }
        }

        var percent = false;
        var closedParentheses = negativeParentheses && !span.IsEmpty && span[^1] == ')';
        if (closedParentheses)
            span = span[..^1];

        if (negativeParentheses && !closedParentheses && span.Length >= 2 && span[^2] == ')')
        {
            var outerAdornment = span[^1];
            span = span[..^1];
            if (outerAdornment == '%')
                percent = true;
            else if (outerAdornment == '€')
                currency = true;
            else
            {
                number = 0;
                return false;
            }
            span = span[..^1];
            closedParentheses = true;
        }

        while (negativeParentheses && !span.IsEmpty && span[^1] == ' ')
            span = span[..^1];

        if (!span.IsEmpty && span[^1] is '%' or '€')
        {
            var innerAdornment = span[^1];
            span = span[..^1];
            if (innerAdornment == '%')
                percent = true;
            else
                currency = true;
        }

        if (!negativeParentheses && !span.IsEmpty && span[^1] is '%' or '€')
        {
            var adornment = span[^1];
            span = span[..^1];
            if (adornment == '%')
                percent = true;
            else
                currency = true;
        }

        while (!span.IsEmpty && span[^1] == ' ')
            span = span[..^1];

        if ((currency && percent) || span.IsEmpty || span.IndexOfAny("$€%()") >= 0)
        {
            number = 0;
            return false;
        }

        var exponent = span.IndexOfAny('e', 'E');
        var mantissa = exponent >= 0 ? span[..exponent] : span;
        if (exponent >= 0)
        {
            var exponentPart = span[(exponent + 1)..];
            if (
                !IsDigitsWithOptionalSign(exponentPart)
                || span[(exponent + 1)..].IndexOfAny('e', 'E') >= 0
            )
            {
                number = 0;
                return false;
            }
            if (
                !int.TryParse(
                    exponentPart,
                    NumberStyles.AllowLeadingSign,
                    CultureInfo.InvariantCulture,
                    out var exponentValue
                ) || exponentValue is < -308 or > 307
            )
            {
                number = 0;
                return false;
            }
        }

        var decimalPoint = mantissa.IndexOf('.');
        if (decimalPoint >= 0 && mantissa[(decimalPoint + 1)..].IndexOf('.') >= 0)
        {
            number = 0;
            return false;
        }

        var integer = decimalPoint >= 0 ? mantissa[..decimalPoint] : mantissa;
        var fraction = decimalPoint >= 0 ? mantissa[(decimalPoint + 1)..] : default;
        if ((integer.IsEmpty && fraction.IsEmpty) || !AllDigits(fraction))
        {
            number = 0;
            return false;
        }

        if (!ValidInteger(integer, decimalPoint >= 0))
        {
            number = 0;
            return false;
        }

        Span<char> normalized =
            span.Length <= 256 ? stackalloc char[span.Length] : new char[span.Length];
        var length = 0;
        foreach (var c in span)
            if (c != ',')
                normalized[length++] = c;

        if (
            !double.TryParse(
                normalized[..length],
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out number
            )
        )
            return false;

        if (!double.IsFinite(number))
            return false;

        if (number is > 0 and <= 1e-308)
            number = number == 1e-308 ? 0 : double.NaN;
        if (double.IsNaN(number))
            return false;

        number *= sign * (negativeParentheses ? -1 : 1);
        if (percent)
            number /= 100;
        return true;
    }

    private static bool ValidInteger(ReadOnlySpan<char> integer, bool hasDecimal)
    {
        if (integer.IsEmpty)
            return true;

        var comma = integer.IndexOf(',');
        if (comma < 0)
            return AllDigits(integer);
        if (comma < 1 || !AllDigits(integer[..comma]) || IsAllZero(integer[..comma]))
            return false;

        var remaining = integer[(comma + 1)..];
        var hasMultipleCommas = remaining.IndexOf(',') >= 0;
        while (true)
        {
            var next = remaining.IndexOf(',');
            var group = next < 0 ? remaining : remaining[..next];
            var isLast = next < 0;
            if (
                !AllDigits(group)
                || (hasMultipleCommas && (comma > 4 || group.Length != 3))
                || (
                    !hasMultipleCommas
                    && (group.Length is < 2 or > 5 || (hasDecimal && group.Length != 3))
                )
            )
                return false;
            if (isLast)
                return true;
            remaining = remaining[(next + 1)..];
        }
    }

    private static bool IsDigitsWithOptionalSign(ReadOnlySpan<char> span)
    {
        if (!span.IsEmpty && span[0] is '+' or '-')
            span = span[1..];
        return !span.IsEmpty && AllDigits(span);
    }

    private static bool AllDigits(ReadOnlySpan<char> span)
    {
        foreach (var c in span)
            if (c is < '0' or > '9')
                return false;
        return true;
    }

    private static bool IsAllZero(ReadOnlySpan<char> span)
    {
        foreach (var c in span)
            if (c != '0')
                return false;
        return true;
    }
}
