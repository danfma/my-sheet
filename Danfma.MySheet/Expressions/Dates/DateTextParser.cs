using System.Globalization;

namespace Danfma.MySheet.Expressions.Dates;

/// <summary>
/// Invariant-culture text parsing for <c>DATEVALUE</c> and <c>TIMEVALUE</c>. The engine is locale-invariant
/// by design (§A7): a fixed set of documented formats is accepted, no current-locale short-date parsing and
/// no year-less dates (which would depend on the clock — a volatile concern deferred to F1). Anything that
/// matches none of the formats is a <c>#VALUE!</c> at the call site.
/// </summary>
internal static class DateTextParser
{
    private const DateTimeStyles Styles =
        DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.NoCurrentDateDefault;

    private static readonly string[] DateShapes =
    [
        "yyyy-MM-dd",
        "yyyy/MM/dd",
        "M/d/yyyy",
        "MM/dd/yyyy",
        "d-MMM-yyyy",
        "d-MMM-yy",
        "d MMM yyyy",
        "d MMMM yyyy",
        "d MMM yy",
        "d-MMMM-yyyy",
        "MMM d, yyyy",
        "MMMM d, yyyy",
    ];

    private static readonly string[] TimeShapes = ["H:mm", "H:mm:ss", "h:mm tt", "h:mm:ss tt"];

    // Date shapes are shared by DATEVALUE, TIMEVALUE and holiday parsing. Month names parse
    // case-insensitively; each date shape accepts no time, 24-hour time, or 12-hour time.
    private static readonly string[] DateFormats = BuildDateFormats();

    // TIMEVALUE also accepts every shared date shape, discarding its date and keeping midnight when no time
    // is present.
    private static readonly string[] TimeFormats = [.. TimeShapes, .. DateFormats];

    // A REAL leap year, four digits wide like 1900, so substituting it leaves every format's field widths
    // untouched.
    private const int PhantomSubstituteYear = 2000;

    public static bool TryParseDate(string text, out DateTime date) =>
        DateTime.TryParseExact(
            text.Trim(),
            DateFormats,
            CultureInfo.InvariantCulture,
            Styles,
            out date
        );

    public static bool TryParseSerial(string text, out double serial)
    {
        if (TryParsePhantomFeb29(text))
        {
            serial = DateSerial.PhantomFeb29Serial;
            return true;
        }

        if (TryParseDate(text, out var date))
        {
            serial = Math.Floor(DateSerial.FromDateTime(date));
            return true;
        }

        return double.TryParse(text, NumberStyles.Any, CultureInfo.InvariantCulture, out serial);
    }

    /// <summary>
    /// Whether the text spells Excel's phantom 1900-02-29 (the caller answers
    /// <see cref="DateSerial.PhantomFeb29Serial"/>). <c>DATEVALUE</c> is the only path that reaches that
    /// serial, and it accepts every spelling the ordinary formats do — measured on Aspose.Cells 26.6.0:
    /// <c>1900-02-29</c>, <c>1900/02/29</c>, <c>2/29/1900</c>, <c>29-Feb-1900</c>, <c>Feb 29, 1900</c>,
    /// <c>February 29, 1900</c> and any of them with a trailing time all give 60.
    /// </summary>
    public static bool TryParsePhantomFeb29(string text) =>
        TrySwapPhantomYear(text.Trim(), out var substituted)
        && TryParseDate(substituted, out var date)
        && date is { Year: PhantomSubstituteYear, Month: 2, Day: 29 };

    public static bool TryParseTime(string text, out double fraction)
    {
        var trimmed = text.Trim();

        if (TryParseTimeExact(trimmed, out fraction))
        {
            return true;
        }

        // The phantom day carries a time of day like any other date: TIMEVALUE("1900-02-29 12:00") is 0.5
        // (measured), even though no proleptic-Gregorian parse accepts that calendar day.
        return TrySwapPhantomYear(trimmed, out var substituted)
            && TryParseTimeExact(substituted, out fraction);
    }

    private static bool TryParseTimeExact(string text, out double fraction)
    {
        if (
            DateTime.TryParseExact(
                text,
                TimeFormats,
                CultureInfo.InvariantCulture,
                Styles,
                out var parsed
            )
        )
        {
            fraction = parsed.TimeOfDay.TotalDays;
            return true;
        }

        fraction = 0d;
        return false;
    }

    private static string[] BuildDateFormats() =>
        [
            .. DateShapes,
            .. DateShapes.SelectMany(date => TimeShapes.Select(time => $"{date} {time}")),
        ];

    // February 1900 has 29 days in Excel and 28 in every calendar .NET knows, so TryParseExact rejects the
    // phantom day whatever the spelling. Swapping the year for a real leap year lets the SAME format tables
    // recognise it, which is why no second table is needed; the caller then checks the parsed date really is
    // the 29th of February, so an ordinary 1900 date (or a literal 2000 one) is not mistaken for the phantom.
    private static bool TrySwapPhantomYear(string trimmed, out string substituted)
    {
        const string phantomYear = "1900";

        if (!trimmed.Contains(phantomYear, StringComparison.Ordinal))
        {
            substituted = trimmed;
            return false;
        }

        substituted = trimmed.Replace(
            phantomYear,
            PhantomSubstituteYear.ToString(CultureInfo.InvariantCulture),
            StringComparison.Ordinal
        );

        return true;
    }
}
