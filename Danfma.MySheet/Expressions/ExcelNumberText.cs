using System.Globalization;

namespace Danfma.MySheet.Expressions;

/// <summary>
/// Parses Excel formula number text using the invariant grammar measured against Aspose.Cells 26.7.0.
/// Leading/trailing ASCII spaces are ignored (tabs are not); a sign may precede one leading <c>$</c> or
/// <c>€</c>, while euro may also trail the number. Parentheses, including an unmatched opening parenthesis,
/// negate the value. Decimal and exponent notation are accepted. Commas are accepted only when the first
/// group has 1-4 digits and every later group has 2-4 digits. One trailing percent divides by 100. Currency
/// and percent cannot be combined. Date, time, fraction and Boolean text are intentionally outside this
/// parser and remain the responsibility of their dedicated consumers.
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

        var negativeParentheses = span[0] == '(';
        if (negativeParentheses)
        {
            span = span[1..];
            if (!span.IsEmpty && span[^1] == ')')
                span = span[..^1];
            while (!span.IsEmpty && span[0] == ' ')
                span = span[1..];
            while (!span.IsEmpty && span[^1] == ' ')
                span = span[..^1];
        }

        var sign = 1;
        if (!span.IsEmpty && span[0] is '+' or '-')
        {
            if (negativeParentheses)
            {
                number = 0;
                return false;
            }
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
                sign *= span[0] == '-' ? -1 : 1;
                span = span[1..];
            }
        }

        if (!span.IsEmpty && span[^1] == '€')
        {
            if (currency)
            {
                number = 0;
                return false;
            }
            currency = true;
            span = span[..^1];
            while (!span.IsEmpty && span[^1] == ' ')
                span = span[..^1];
        }

        var percent = false;
        if (!span.IsEmpty && span[^1] == '%')
        {
            if (currency)
            {
                number = 0;
                return false;
            }
            percent = true;
            span = span[..^1];
            while (!span.IsEmpty && span[^1] == ' ')
                span = span[..^1];
        }

        if (span.IsEmpty || span.IndexOfAny("$€%()") >= 0)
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

        if (!ValidInteger(integer))
        {
            number = 0;
            return false;
        }

        Span<char> normalized = stackalloc char[span.Length];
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

        number *= sign * (negativeParentheses ? -1 : 1);
        if (percent)
            number /= 100;
        return true;
    }

    private static bool ValidInteger(ReadOnlySpan<char> integer)
    {
        if (integer.IsEmpty)
            return true;

        var comma = integer.IndexOf(',');
        if (comma < 0)
            return AllDigits(integer);
        if (comma is < 1 or > 4 || !AllDigits(integer[..comma]) || IsAllZero(integer[..comma]))
            return false;

        var remaining = integer[(comma + 1)..];
        while (true)
        {
            var next = remaining.IndexOf(',');
            var group = next < 0 ? remaining : remaining[..next];
            var isLast = next < 0;
            if (group.Length is < 2 or > 4 || !AllDigits(group) || (!isLast && group.Length != 3))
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
