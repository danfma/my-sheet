using System.Globalization;

namespace Danfma.MySheet.Expressions;

/// <summary>
/// Parses Excel formula number text using the invariant grammar measured against Aspose.Cells 26.7.0.
/// The scanner consumes these slots once, from left to right: spaces, sign, spaces, currency, spaces,
/// sign, spaces, opening parenthesis, currency, spaces, number, spaces, inner percent/euro, spaces,
/// closing parenthesis, spaces, outer percent/euro, spaces. A second closing parenthesis is accepted,
/// as measured. At most one sign, currency and percent are allowed; sign plus parentheses, currency
/// plus percent, trailing dollar, nested parentheses and unconsumed characters are rejected.
/// Grouped integers require a nonzero first group, three-digit middle groups, and a 2-5 digit final
/// group (exactly three with a decimal). Effective scientific exponents must be -308..307; values at
/// 1e-308 flush to zero, smaller exponent forms are rejected, and plain decimal underflow becomes zero.
/// Inputs up to 256 characters normalize on the stack; longer inputs use a heap buffer.
/// </summary>
internal static class ExcelNumberText
{
    public static bool TryParse(string text, out double number)
    {
        var span = text.AsSpan();
        var position = 0;
        SkipSpaces(span, ref position);

        var sign = 1;
        var signCount = 0;
        ConsumeSign(span, ref position, ref sign, ref signCount);
        SkipSpaces(span, ref position);

        var currencyCount = 0;
        var hasDollar = false;
        ConsumeCurrency(span, ref position, ref currencyCount, ref hasDollar);
        SkipSpaces(span, ref position);

        ConsumeSign(span, ref position, ref sign, ref signCount);
        SkipSpaces(span, ref position);

        var parentheses = Consume(span, ref position, '(');
        ConsumeCurrency(span, ref position, ref currencyCount, ref hasDollar);
        SkipSpaces(span, ref position);

        var numberStart = position;
        while (position < span.Length && IsNumberCharacter(span[position]))
            position++;
        var literal = span[numberStart..position];

        SkipSpaces(span, ref position);
        var percentCount = 0;
        ConsumeSuffixAdornment(span, ref position, ref currencyCount, ref percentCount);
        SkipSpaces(span, ref position);

        var closedParentheses = parentheses && Consume(span, ref position, ')');
        SkipSpaces(span, ref position);
        ConsumeSuffixAdornment(span, ref position, ref currencyCount, ref percentCount);
        SkipSpaces(span, ref position);

        // Aspose accepts one surplus accounting close, but no other unmatched punctuation.
        if (closedParentheses && Consume(span, ref position, ')'))
            SkipSpaces(span, ref position);

        if (
            position != span.Length
            || literal.IsEmpty
            || signCount > 1
            || currencyCount > 1
            || percentCount > 1
            || (parentheses && signCount != 0)
            || (currencyCount != 0 && percentCount != 0)
            || (hasDollar && currencyCount != 1)
        )
        {
            number = 0;
            return false;
        }

        var exponentMarker = literal.IndexOfAny('e', 'E');
        var mantissa = exponentMarker >= 0 ? literal[..exponentMarker] : literal;
        var exponentValue = 0;
        if (
            exponentMarker >= 0
            && (
                !TryParseExponent(literal[(exponentMarker + 1)..], out exponentValue)
                || literal[(exponentMarker + 1)..].IndexOfAny('e', 'E') >= 0
            )
        )
        {
            number = 0;
            return false;
        }

        var decimalPoint = mantissa.IndexOf('.');
        if (decimalPoint >= 0 && mantissa[(decimalPoint + 1)..].IndexOf('.') >= 0)
        {
            number = 0;
            return false;
        }

        var integer = decimalPoint >= 0 ? mantissa[..decimalPoint] : mantissa;
        var fraction = decimalPoint >= 0 ? mantissa[(decimalPoint + 1)..] : default;
        if (
            (integer.IsEmpty && fraction.IsEmpty)
            || !AllDigits(fraction)
            || !ValidInteger(integer, decimalPoint >= 0)
        )
        {
            number = 0;
            return false;
        }

        Span<char> normalized =
            literal.Length <= 256 ? stackalloc char[literal.Length] : new char[literal.Length];
        var length = 0;
        foreach (var c in literal)
            if (c != ',')
                normalized[length++] = c;

        if (
            !double.TryParse(
                normalized[..length],
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out number
            ) || !double.IsFinite(number)
        )
            return false;

        if (exponentMarker >= 0)
        {
            var effectiveExponent = EffectiveExponent(mantissa, exponentValue);
            if (effectiveExponent is < -308 or > 307)
                return false;
            if (number is > 0 and <= 1e-308)
                number = 0;
        }

        number *= sign * (parentheses ? -1 : 1);
        if (percentCount != 0)
            number /= 100;
        return true;
    }

    private static void SkipSpaces(ReadOnlySpan<char> span, ref int position)
    {
        while (position < span.Length && span[position] == ' ')
            position++;
    }

    private static bool Consume(ReadOnlySpan<char> span, ref int position, char expected)
    {
        if (position >= span.Length || span[position] != expected)
            return false;
        position++;
        return true;
    }

    private static void ConsumeSign(
        ReadOnlySpan<char> span,
        ref int position,
        ref int sign,
        ref int signCount
    )
    {
        if (position >= span.Length || span[position] is not ('+' or '-'))
            return;
        signCount++;
        if (span[position++] == '-')
            sign = -sign;
    }

    private static void ConsumeCurrency(
        ReadOnlySpan<char> span,
        ref int position,
        ref int currencyCount,
        ref bool hasDollar
    )
    {
        if (position >= span.Length || span[position] is not ('$' or '€'))
            return;
        currencyCount++;
        hasDollar |= span[position++] == '$';
    }

    private static void ConsumeSuffixAdornment(
        ReadOnlySpan<char> span,
        ref int position,
        ref int currencyCount,
        ref int percentCount
    )
    {
        if (position >= span.Length)
            return;
        if (span[position] == '%')
        {
            percentCount++;
            position++;
        }
        else if (span[position] == '€')
        {
            currencyCount++;
            position++;
        }
    }

    private static bool IsNumberCharacter(char value) =>
        value is >= '0' and <= '9' or ',' or '.' or 'e' or 'E' or '+' or '-';

    private static bool TryParseExponent(ReadOnlySpan<char> exponent, out int value)
    {
        var sign = 1;
        if (!exponent.IsEmpty && exponent[0] is '+' or '-')
        {
            sign = exponent[0] == '-' ? -1 : 1;
            exponent = exponent[1..];
        }
        if (exponent.IsEmpty || !AllDigits(exponent))
        {
            value = 0;
            return false;
        }

        value = 0;
        foreach (var digit in exponent)
        {
            if (value > 1000)
                return false;
            value = value * 10 + digit - '0';
        }
        value *= sign;
        return true;
    }

    private static int EffectiveExponent(ReadOnlySpan<char> mantissa, int exponent)
    {
        var decimalPoint = mantissa.IndexOf('.');
        var firstNonzero = -1;
        var digitsBeforeDecimal = decimalPoint < 0 ? mantissa.Length : decimalPoint;
        var digitIndex = 0;
        foreach (var value in mantissa)
        {
            if (value == ',')
                continue;
            if (value == '.')
            {
                digitsBeforeDecimal = digitIndex;
                continue;
            }
            if (firstNonzero < 0 && value != '0')
                firstNonzero = digitIndex;
            digitIndex++;
        }
        return firstNonzero < 0 ? exponent : exponent + digitsBeforeDecimal - firstNonzero - 1;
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
        while (true)
        {
            var next = remaining.IndexOf(',');
            var group = next < 0 ? remaining : remaining[..next];
            var isLast = next < 0;
            if (
                !AllDigits(group)
                || (!isLast && group.Length != 3)
                || (isLast && (group.Length is < 2 or > 5 || (hasDecimal && group.Length != 3)))
            )
                return false;
            if (isLast)
                return true;
            remaining = remaining[(next + 1)..];
        }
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
