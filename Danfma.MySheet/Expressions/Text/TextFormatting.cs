using System.Collections.Concurrent;
using System.Globalization;
using MemoryPack;

namespace Danfma.MySheet.Expressions.Text;

// Onda 2 — formatação e extração de texto: FIXED, DOLLAR (invariant: '.' decimal, ',' milhar, '$'
// — contrato locale-invariant do §A7 do roadmap), NUMBERVALUE, TEXTBEFORE/TEXTAFTER e VALUETOTEXT.

[MemoryPackable]
public sealed partial record Fixed(Expression[] Arguments) : Function
{
    // FIXED(number, [decimals = 2], [no_commas = FALSE]) — returns TEXT. Negative decimals round
    // to the left of the decimal point; the doc caps decimals at 127.
    public override ComputedValue Evaluate(EvaluationContext context)
    {
        if (Arguments[0].Evaluate(context).CoerceToNumber(out var number) is { } numberError)
        {
            return ComputedValue.Error(numberError);
        }

        var decimals = 2.0;

        if (
            Arguments.Length >= 2
            && Arguments[1] is not BlankValue
            && Arguments[1].Evaluate(context).CoerceToNumber(out decimals) is { } decimalsError
        )
        {
            return ComputedValue.Error(decimalsError);
        }

        var noCommas = false;

        if (
            Arguments.Length >= 3
            && Arguments[2].Evaluate(context).CoerceToBoolAllowingTextWords(out noCommas)
                is { } commasError
        )
        {
            return ComputedValue.Error(commasError);
        }

        var digits = (int)Math.Truncate(decimals);

        if (digits > 127)
        {
            return ComputedValue.Error(Error.Value);
        }

        var rounded = NumberFormatting.RoundToDigits(number, digits);
        var displayDigits = Math.Max(digits, 0);

        return ComputedValue.Text(
            rounded.ToString(
                (noCommas ? "F" : "N") + displayDigits.ToString(CultureInfo.InvariantCulture),
                CultureInfo.InvariantCulture
            )
        );
    }
}

[MemoryPackable]
public sealed partial record Dollar(Expression[] Arguments) : Function
{
    // DOLLAR(number, [decimals = 2]) — returns TEXT in the documented $#,##0.00_);($#,##0.00)
    // shape: "$1,234.57" and "($1,200)" for negatives. Invariant '$', per the §A7 contract.
    public override ComputedValue Evaluate(EvaluationContext context)
    {
        if (Arguments[0].Evaluate(context).CoerceToNumber(out var number) is { } numberError)
        {
            return ComputedValue.Error(numberError);
        }

        var decimals = 2.0;

        if (
            Arguments.Length >= 2
            && Arguments[1] is not BlankValue
            && Arguments[1].Evaluate(context).CoerceToNumber(out decimals) is { } decimalsError
        )
        {
            return ComputedValue.Error(decimalsError);
        }

        var digits = (int)Math.Truncate(decimals);

        if (digits > 127)
        {
            return ComputedValue.Error(Error.Value);
        }

        var rounded = NumberFormatting.RoundToDigits(number, digits);
        var magnitude = Math.Abs(rounded)
            .ToString(
                "N" + Math.Max(digits, 0).ToString(CultureInfo.InvariantCulture),
                CultureInfo.InvariantCulture
            );

        return ComputedValue.Text(rounded < 0 ? $"(${magnitude})" : $"${magnitude}");
    }
}

[MemoryPackable]
public sealed partial record NumberValueFunction(Expression[] Arguments) : Function
{
    // NUMBERVALUE(text, [decimal_separator = '.'], [group_separator = ',']) — locale-independent
    // text-to-number: spaces are ignored anywhere; trailing % signs divide by 100 each; a decimal
    // separator used twice, or a group separator after the decimal separator -> #VALUE!.
    public override ComputedValue Evaluate(EvaluationContext context)
    {
        if (Arguments[0].Evaluate(context).CoerceToText(out var text) is { } textError)
        {
            return ComputedValue.Error(textError);
        }

        var decimalSeparator = '.';
        var groupSeparator = ',';

        if (Arguments.Length >= 2 && Arguments[1] is not BlankValue)
        {
            if (Arguments[1].Evaluate(context).CoerceToText(out var separator) is { } error)
            {
                return ComputedValue.Error(error);
            }

            if (separator.Length == 0)
            {
                return ComputedValue.Error(Error.Value);
            }

            decimalSeparator = separator[0]; // only the first character is used (per the docs)
        }

        if (Arguments.Length >= 3 && Arguments[2] is not BlankValue)
        {
            if (Arguments[2].Evaluate(context).CoerceToText(out var separator) is { } error)
            {
                return ComputedValue.Error(error);
            }

            if (separator.Length == 0)
            {
                return ComputedValue.Error(Error.Value);
            }

            groupSeparator = separator[0];
        }

        if (decimalSeparator == groupSeparator)
        {
            return ComputedValue.Error(Error.Value);
        }

        var compact = RemoveWhitespace(text);

        if (compact.Length == 0)
        {
            return ComputedValue.Number(0); // empty text -> 0 (per the docs)
        }

        var percents = 0;

        while (compact.EndsWith('%'))
        {
            percents++;
            compact = compact[..^1];
        }

        var decimalIndex = compact.IndexOf(decimalSeparator);

        if (decimalIndex >= 0 && compact.IndexOf(decimalSeparator, decimalIndex + 1) >= 0)
        {
            return ComputedValue.Error(Error.Value); // decimal separator used more than once
        }

        if (decimalIndex >= 0 && compact.IndexOf(groupSeparator, decimalIndex + 1) >= 0)
        {
            return ComputedValue.Error(Error.Value); // group separator after the decimal separator
        }

        var normalized = DropAndMap(compact, groupSeparator, decimalSeparator);

        if (
            !double.TryParse(
                normalized,
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out var number
            )
        )
        {
            return ComputedValue.Error(Error.Value);
        }

        return ComputedValue.Number(number / Math.Pow(100, percents));
    }

    // Strips whitespace, in place over a stack/pooled buffer instead of `text.Where(...)` +
    // `string.Concat(IEnumerable<char>)`: that generic Concat overload calls `.ToString()` on every element,
    // so each surviving CHAR was boxed into its own throwaway one-character string before this rewrite.
    private static string RemoveWhitespace(string text)
    {
        Span<char> buffer =
            text.Length <= 256 ? stackalloc char[text.Length] : new char[text.Length];
        var length = 0;

        foreach (var c in text)
        {
            if (!char.IsWhiteSpace(c))
            {
                buffer[length++] = c;
            }
        }

        return new string(buffer[..length]);
    }

    // Drops the group separator and maps the decimal separator to '.', in one pass — the same per-char
    // boxing `.Where(...).Select(...)` + `string.Concat` paid above, avoided the same way.
    private static string DropAndMap(string text, char drop, char mapFrom)
    {
        Span<char> buffer =
            text.Length <= 256 ? stackalloc char[text.Length] : new char[text.Length];
        var length = 0;

        foreach (var c in text)
        {
            if (c == drop)
            {
                continue;
            }

            buffer[length++] = c == mapFrom ? '.' : c;
        }

        return new string(buffer[..length]);
    }
}

[MemoryPackable]
public sealed partial record TextBefore(Expression[] Arguments) : Function
{
    public override ComputedValue Evaluate(EvaluationContext context) =>
        DelimiterSplit.Evaluate(Arguments, context, after: false);
}

[MemoryPackable]
public sealed partial record TextAfter(Expression[] Arguments) : Function
{
    public override ComputedValue Evaluate(EvaluationContext context) =>
        DelimiterSplit.Evaluate(Arguments, context, after: true);
}

// TEXTBEFORE/TEXTAFTER(text, delimiter, [instance_num = 1], [match_mode = 0], [match_end = 0],
// [if_not_found]) — shared engine. A negative instance_num counts occurrences from the end;
// match_mode 1 is case-insensitive; match_end 1 treats the end of the text (start, when counting
// from the end) as one extra delimiter; a miss returns if_not_found when given, otherwise #N/A.
file static class DelimiterSplit
{
    public static ComputedValue Evaluate(
        Expression[] arguments,
        EvaluationContext context,
        bool after
    )
    {
        if (arguments[0].Evaluate(context).CoerceToText(out var text) is { } textError)
        {
            return ComputedValue.Error(textError);
        }

        if (arguments[1].Evaluate(context).CoerceToText(out var delimiter) is { } delimiterError)
        {
            return ComputedValue.Error(delimiterError);
        }

        var instance = 1.0;

        if (
            arguments.Length >= 3
            && arguments[2] is not BlankValue
            && arguments[2].Evaluate(context).CoerceToNumber(out instance) is { } instanceError
        )
        {
            return ComputedValue.Error(instanceError);
        }

        var matchMode = 0.0;

        if (
            arguments.Length >= 4
            && arguments[3] is not BlankValue
            && arguments[3].Evaluate(context).CoerceToNumber(out matchMode) is { } modeError
        )
        {
            return ComputedValue.Error(modeError);
        }

        var matchEnd = 0.0;

        if (
            arguments.Length >= 5
            && arguments[4] is not BlankValue
            && arguments[4].Evaluate(context).CoerceToNumber(out matchEnd) is { } endError
        )
        {
            return ComputedValue.Error(endError);
        }

        if (matchMode is not (0 or 1) || matchEnd is not (0 or 1))
        {
            return ComputedValue.Error(Error.Value);
        }

        if (text.Length == 0)
        {
            return ComputedValue.Text(string.Empty); // empty text -> empty text (per the docs)
        }

        var n = (int)Math.Truncate(instance);

        if (n == 0 || Math.Abs(n) > text.Length)
        {
            return ComputedValue.Error(Error.Value);
        }

        if (delimiter.Length == 0)
        {
            // An empty delimiter matches immediately: at the front for a positive instance_num,
            // at the very end for a negative one (per the docs).
            return ComputedValue.Text(after == n > 0 ? text : string.Empty);
        }

        var comparison =
            matchMode == 1 ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
        var positions = new List<int>();
        var index = 0;

        while ((index = text.IndexOf(delimiter, index, comparison)) >= 0)
        {
            positions.Add(index);
            index += delimiter.Length;
        }

        int start,
            end;
        var occurrence = Math.Abs(n);

        if (occurrence <= positions.Count)
        {
            start = n > 0 ? positions[occurrence - 1] : positions[^occurrence];
            end = start + delimiter.Length;
        }
        else if (matchEnd == 1 && occurrence == positions.Count + 1)
        {
            // The virtual delimiter: the end of the text (or its start, counting from the end).
            start = end = n > 0 ? text.Length : 0;
        }
        else
        {
            return arguments.Length >= 6 && arguments[5] is not BlankValue
                ? arguments[5].Evaluate(context)
                : ComputedValue.Error(Error.NA);
        }

        return ComputedValue.Text(after ? text[end..] : text[..start]);
    }
}

[MemoryPackable]
public sealed partial record ValueToText(Expression[] Arguments) : Function
{
    // VALUETOTEXT(value, [format = 0]) — 0 renders like the cell (concise); 1 (strict) wraps text
    // in quotes (inner quotes doubled) but leaves Booleans, Numbers and Errors bare. Any other
    // format -> #VALUE!. Errors become their display text instead of propagating.
    public override ComputedValue Evaluate(EvaluationContext context)
    {
        var format = 0.0;

        if (
            Arguments.Length >= 2
            && Arguments[1] is not BlankValue
            && Arguments[1].Evaluate(context).CoerceToNumber(out format) is { } formatError
        )
        {
            return ComputedValue.Error(formatError);
        }

        if (format is not (0 or 1))
        {
            return ComputedValue.Error(Error.Value);
        }

        var value = Arguments[0].Evaluate(context);

        if (value.TryGetError(out var error))
        {
            return ComputedValue.Text(error.Display);
        }

        if (value.TryGetText(out var text))
        {
            return ComputedValue.Text(
                format == 1 ? "\"" + text.Replace("\"", "\"\"") + "\"" : text
            );
        }

        return value.CoerceToText(out var rendered) is { } renderError
            ? ComputedValue.Error(renderError)
            : ComputedValue.Text(rendered);
    }
}

// FIXED/DOLLAR shared rounding: Excel's ROUND (midpoint away from zero) at a digit position that
// may be negative (left of the decimal point).
internal static class NumberFormatting
{
    public static string Format(double number, string format, IFormatProvider provider)
    {
        var analyzed = TextFormatCache.Get(format);
        var sectionIndex =
            number < 0d && analyzed.Sections.Length > 1 ? 1
            : number == 0d && analyzed.Sections.Length > 2 ? 2
            : 0;
        var section = analyzed.Sections[sectionIndex];

        if (section.IsEmpty)
        {
            return string.Empty;
        }

        var magnitude = sectionIndex == 1 ? -number : number;
        var pattern = section.Apply(magnitude);

        if (
            analyzed.Sections.Length == 1
            && number < 0d
            && pattern.HasNumericPlaceholder
            && !pattern.HasFractionPlaceholder
            && pattern.RoundsToZero
        )
        {
            pattern = pattern with { Value = -pattern.Value };
        }

        return pattern.Value.ToString(pattern.Format, provider);
    }

    internal static AnalyzedFormat Analyze(string format)
    {
        var sections = new List<string>();
        var start = 0;
        var quoted = false;
        var escaped = false;

        for (var i = 0; i < format.Length; i++)
        {
            var character = format[i];
            if (escaped)
            {
                escaped = false;
            }
            else if (character == '\\')
            {
                escaped = true;
            }
            else if (character == '"')
            {
                quoted = !quoted;
            }
            else if (character == ';' && !quoted)
            {
                sections.Add(format[start..i]);
                start = i + 1;
            }
        }

        sections.Add(format[start..]);
        return new AnalyzedFormat(
            sections.Select(static section => new AnalyzedSection(section)).ToArray()
        );
    }

    internal sealed class AnalyzedFormat(AnalyzedSection[] sections)
    {
        public AnalyzedSection[] Sections { get; } = sections;
    }

    internal sealed class AnalyzedSection
    {
        public AnalyzedSection(string format)
        {
            IsEmpty = format.Length == 0;
            var active = new bool[format.Length];
            var quoted = false;
            var escaped = false;
            var bracketed = false;
            var percentCount = 0;
            var exponent = false;
            var hasFractionPlaceholder = false;
            var decimalIndex = -1;
            var lastPlaceholder = -1;

            for (var i = 0; i < format.Length; i++)
            {
                var character = format[i];
                if (escaped)
                {
                    escaped = false;
                    continue;
                }

                if (character == '\\')
                {
                    escaped = true;
                    continue;
                }

                if (character == '"')
                {
                    quoted = !quoted;
                    continue;
                }

                if (quoted)
                {
                    continue;
                }

                if (character == '[')
                {
                    bracketed = true;
                    continue;
                }

                if (character == ']')
                {
                    bracketed = false;
                    continue;
                }

                if (bracketed)
                {
                    continue;
                }

                active[i] = true;
                if (character == '%')
                {
                    percentCount++;
                }
                else if (character == '.')
                {
                    decimalIndex = i;
                }
                else if (character is '0' or '#')
                {
                    lastPlaceholder = i;
                }
                else if (character == '?')
                {
                    hasFractionPlaceholder = true;
                }
                else if (
                    character is 'E' or 'e'
                    && i + 2 < format.Length
                    && format[i + 1] is '+' or '-'
                    && format[i + 2] == '0'
                )
                {
                    exponent = true;
                }
            }

            var scalingCommas = 0;
            var commaStart = lastPlaceholder + 1;
            while (commaStart < format.Length && active[commaStart] && format[commaStart] == ',')
            {
                scalingCommas++;
                commaStart++;
            }

            Format =
                scalingCommas == 0
                    ? format
                    : string.Concat(
                        format.AsSpan(0, lastPlaceholder + 1),
                        format.AsSpan(commaStart)
                    );
            Scale = Math.Pow(1000d, scalingCommas);
            PercentScale = Math.Pow(100d, percentCount);
            HasNumericPlaceholder = lastPlaceholder >= 0;
            HasFractionPlaceholder = hasFractionPlaceholder;
            Exponent = exponent;

            if (decimalIndex >= 0)
            {
                for (var i = decimalIndex + 1; i < format.Length && i <= lastPlaceholder; i++)
                {
                    if (active[i] && format[i] is '0' or '#')
                    {
                        DecimalPlaces++;
                    }
                }
            }

            ZeroDisplayThreshold = 0.5d * Math.Pow(10d, -DecimalPlaces);
        }

        public bool IsEmpty { get; }
        public string Format { get; }
        public double Scale { get; }
        public double PercentScale { get; }
        public bool HasNumericPlaceholder { get; }
        public bool HasFractionPlaceholder { get; }
        public bool Exponent { get; }
        public int DecimalPlaces { get; }
        public double ZeroDisplayThreshold { get; }

        public NumericPattern Apply(double value)
        {
            var scaledValue = value / Scale;
            var roundsToZero =
                !Exponent && Math.Abs(scaledValue) * PercentScale < ZeroDisplayThreshold;
            return new NumericPattern(
                Format,
                scaledValue,
                HasNumericPlaceholder,
                HasFractionPlaceholder,
                roundsToZero
            );
        }
    }

    internal readonly record struct NumericPattern(
        string Format,
        double Value,
        bool HasNumericPlaceholder,
        bool HasFractionPlaceholder,
        bool RoundsToZero
    );

    public static double RoundToDigits(double number, int digits)
    {
        if (digits >= 0)
        {
            // Digits beyond double precision change nothing — formatting pads with zeros.
            return digits > 15
                ? number
                : NormalizeZero(Math.Round(number, digits, MidpointRounding.AwayFromZero));
        }

        var factor = Math.Pow(10, -digits);

        return NormalizeZero(Math.Round(number / factor, MidpointRounding.AwayFromZero) * factor);
    }

    private static double NormalizeZero(double value) => value == 0d ? 0d : value;
}

/// <summary>
/// A bounded process-wide cache of the immutable analysis for numeric TEXT format strings. Like
/// <see cref="RegexCache"/>, eviction is a wholesale clear: after <see cref="Capacity"/> entries, the next
/// distinct key clears the cache. The benign race avoids per-entry eviction bookkeeping while preserving the
/// one-analysis steady state for formats reused across a column.
/// </summary>
internal static class TextFormatCache
{
    private const int Capacity = 256;
    private static readonly ConcurrentDictionary<string, NumberFormatting.AnalyzedFormat> Cache =
        new();

    public static NumberFormatting.AnalyzedFormat Get(string format)
    {
        if (Cache.TryGetValue(format, out var analyzed))
        {
            return analyzed;
        }

        if (Cache.Count >= Capacity)
        {
            Cache.Clear();
        }

        return Cache.GetOrAdd(format, NumberFormatting.Analyze);
    }
}
