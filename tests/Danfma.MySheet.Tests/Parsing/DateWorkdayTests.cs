using Danfma.MySheet.Expressions;
using Danfma.MySheet.Parsing;

namespace Danfma.MySheet.Tests.Parsing;

// Wave 5 — Date and time, working-day family: NETWORKDAYS, NETWORKDAYS.INTL, WORKDAY, WORKDAY.INTL. Golden
// values from the official support.microsoft.com pages (fetched 2026-07-02), cited per test. Holiday lists
// are supplied as cell ranges (resolved through ArgumentFlattening). Weekend numbers 1-7/11-17 and the
// 7-char "0000011" mask follow the shared NETWORKDAYS.INTL/WORKDAY.INTL weekend table.
public class DateWorkdayTests
{
    private static object? Calc(string formula, params (string Id, string Formula)[] cells)
    {
        var workbook = new Workbook();
        var sheet = workbook.Sheets.Add("Sheet1");

        foreach (var (id, cellFormula) in cells)
        {
            sheet[id] = ExpressionParser.Parse(cellFormula, sheet);
        }

        return ExpressionParser.Parse(formula, sheet).Evaluate(workbook).AsObject();
    }

    private static double Num(object? value) => value is double d ? d : double.NaN;

    // Holiday cells shared by the NETWORKDAYS page example: A2 start, A3 end, A4:A6 holidays.
    private static readonly (string, string)[] ProjectDates =
    [
        ("A2", "=DATE(2012,10,1)"),
        ("A3", "=DATE(2013,3,1)"),
        ("A4", "=DATE(2012,11,22)"),
        ("A5", "=DATE(2012,12,4)"),
        ("A6", "=DATE(2013,1,21)"),
    ];

    [Test]
    public async Task NetworkDays_MatchesTheDocExamples()
    {
        // NETWORKDAYS page: =NETWORKDAYS(A2,A3)=110; =NETWORKDAYS(A2,A3,A4)=109;
        // =NETWORKDAYS(A2,A3,A4:A6)=107.
        await Assert.That(Num(Calc("=NETWORKDAYS(A2,A3)", ProjectDates))).IsEqualTo(110d);
        await Assert.That(Num(Calc("=NETWORKDAYS(A2,A3,A4)", ProjectDates))).IsEqualTo(109d);
        await Assert.That(Num(Calc("=NETWORKDAYS(A2,A3,A4:A6)", ProjectDates))).IsEqualTo(107d);
    }

    [Test]
    public async Task NetworkDaysIntl_MatchesTheDocExamples()
    {
        // NETWORKDAYS.INTL page:
        //   (2006,1,1)→(2006,1,31) = 22; (2006,2,28)→(2006,1,31) = -21 (end before start).
        await Assert
            .That(Num(Calc("=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))")))
            .IsEqualTo(22d);
        await Assert
            .That(Num(Calc("=NETWORKDAYS.INTL(DATE(2006,2,28),DATE(2006,1,31))")))
            .IsEqualTo(-21d);
    }

    [Test]
    public async Task NetworkDaysIntl_WeekendNumberAndStringMask()
    {
        // NETWORKDAYS.INTL page, holidays H2=1/2/2006 and H3=1/16/2006:
        //   weekend 7 (Fri/Sat): (2006,1,1)→(2006,2,1) = 22;
        //   weekend "0010001" (Wed+Sun): (2006,1,1)→(2006,2,1) = 20.
        (string, string)[] holidays = [("H2", "=DATE(2006,1,2)"), ("H3", "=DATE(2006,1,16)")];
        await Assert
            .That(Num(Calc("=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,H2:H3)", holidays)))
            .IsEqualTo(22d);
        await Assert
            .That(
                Num(
                    Calc(
                        "=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),\"0010001\",H2:H3)",
                        holidays
                    )
                )
            )
            .IsEqualTo(20d);
        // "1111111" (every day a weekend) always returns 0 (NETWORKDAYS.INTL page).
        await Assert
            .That(Num(Calc("=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),\"1111111\")")))
            .IsEqualTo(0d);
    }

    [Test]
    public async Task NetworkDaysIntl_InvalidWeekendArgs()
    {
        // The Microsoft page says a malformed mask is #VALUE!, but Aspose.Cells 26.7.0 PLAIN/CSE says
        // #NUM! for malformed and wrong-length masks. MySheet previously followed the page.
        await Assert
            .That(Calc("=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),8)"))
            .IsEqualTo(ErrorValue.Number);
        await Assert
            .That(Calc("=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),\"00X0011\")"))
            .IsEqualTo(ErrorValue.Number);
        await Assert
            .That(Calc("=NETWORKDAYS.INTL(45362,45376,\"000011\")"))
            .IsEqualTo(ErrorValue.Number);
    }

    [Test]
    public async Task WorkdayIntl_ZeroDaysPrecedesWeekendValidation()
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE returns the start before validating any weekend or holiday.
        await Assert.That(Num(Calc("=WORKDAY.INTL(45366,0,\"00X0011\")"))).IsEqualTo(45366d);
        await Assert.That(Num(Calc("=WORKDAY.INTL(45366,0,0)"))).IsEqualTo(45366d);
        await Assert.That(Num(Calc("=WORKDAY.INTL(45366,0,1,NoSuch)"))).IsEqualTo(45366d);

        // WORKDAY has no early shortcut before holiday validation: the same invalid holiday is still read.
        await Assert.That(Calc("=WORKDAY(45366,0,NoSuch)")).IsEqualTo(ErrorValue.Name);
        await Assert.That(Calc("=WORKDAY(45366,0,\"bad\")")).IsEqualTo(ErrorValue.NotValue);
    }

    [Test]
    public async Task WorkdayFamily_ValidatesEveryHolidayValue()
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE: the maximum date serial is valid; one beyond it and extreme values
        // are #NUM!, while a Boolean holiday is #VALUE!. MySheet previously ignored the latter three.
        await Assert.That(Num(Calc("=NETWORKDAYS(45362,45363,2958465)"))).IsEqualTo(2d);
        foreach (
            var function in new[]
            {
                "NETWORKDAYS(45362,45363,2958466)",
                "NETWORKDAYS.INTL(45362,45363,1,3000000000)",
                "WORKDAY(45362,1,1E308)",
                "WORKDAY.INTL(45362,1,1,3000000000)",
            }
        )
        {
            await Assert.That(Calc($"={function}")).IsEqualTo(ErrorValue.Number);
        }

        await Assert.That(Calc("=NETWORKDAYS(45362,45363,TRUE)")).IsEqualTo(ErrorValue.NotValue);
        await Assert.That(Calc("=WORKDAY.INTL(45362,1,1,TRUE)")).IsEqualTo(ErrorValue.NotValue);

        (string, string)[] range = [("A1", "=45363"), ("A2", "=3000000000")];
        await Assert
            .That(Calc("=NETWORKDAYS(45362,45363,A1:A2)", range))
            .IsEqualTo(ErrorValue.Number);
        await Assert.That(Calc("=WORKDAY(45362,1,A1:A2)", range)).IsEqualTo(ErrorValue.Number);
    }

    [Test]
    [Arguments("NETWORKDAYS", "12 Mar 2024", 10)]
    [Arguments("NETWORKDAYS", "12 March 2024", 10)]
    [Arguments("NETWORKDAYS", "12 Mar 2024 10:00", 10)]
    [Arguments("NETWORKDAYS.INTL", "12 Mar 2024", 10)]
    [Arguments("NETWORKDAYS.INTL", "12 March 2024", 10)]
    [Arguments("NETWORKDAYS.INTL", "12 Mar 2024 10:00", 10)]
    [Arguments("WORKDAY", "12 Mar 2024", 45370)]
    [Arguments("WORKDAY", "12 March 2024", 45370)]
    [Arguments("WORKDAY", "12 Mar 2024 10:00", 45370)]
    [Arguments("WORKDAY.INTL", "12 Mar 2024", 45370)]
    [Arguments("WORKDAY.INTL", "12 March 2024", 45370)]
    [Arguments("WORKDAY.INTL", "12 Mar 2024 10:00", 45370)]
    public async Task WorkdayFamily_ParsesDayMonthNameHolidayText(
        string function,
        string holiday,
        double expected
    )
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE agrees; MySheet previously returned #VALUE! for every row.
        var formula = function switch
        {
            "NETWORKDAYS" => $"=NETWORKDAYS(45362,45376,\"{holiday}\")",
            "NETWORKDAYS.INTL" => $"=NETWORKDAYS.INTL(45362,45376,1,\"{holiday}\")",
            "WORKDAY" => $"=WORKDAY(45362,5,\"{holiday}\")",
            "WORKDAY.INTL" => $"=WORKDAY.INTL(45362,5,1,\"{holiday}\")",
            _ => throw new ArgumentOutOfRangeException(nameof(function)),
        };

        await Assert.That(Num(Calc(formula))).IsEqualTo(expected);
    }

    [Test]
    public async Task WorkdayFamily_ParsesNumericAndPhantomHolidayText()
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE: numeric text remains a serial (MySheet regressed 10/45370 ->
        // #VALUE!), and the phantom date is serial 60 (MySheet previously returned #VALUE! instead of 11).
        await Assert.That(Num(Calc("=NETWORKDAYS(45362,45376,\"45363\")"))).IsEqualTo(10d);
        await Assert.That(Num(Calc("=WORKDAY(45362,5,\"45363\")"))).IsEqualTo(45370d);
        await Assert.That(Num(Calc("=NETWORKDAYS(45362,45376,\"1900-02-29\")"))).IsEqualTo(11d);
        await Assert.That(Num(Calc("=NETWORKDAYS(45362,45376,\"12 Mar 24\")"))).IsEqualTo(10d);
    }

    [Test]
    [Arguments("45363", 10, 45370)]
    [Arguments("1", 11, 45369)]
    [Arguments("0", 11, 45369)]
    [Arguments("45363.7", 10, 45370)]
    [Arguments("1e3", 11, 45369)]
    [Arguments("$1,000", 11, 45369)]
    [Arguments("45,363", 10, 45370)]
    [Arguments(" 45363 ", 10, 45370)]
    public async Task WorkdayFamily_CoercesNumericHolidayText(
        string text,
        double expectedNetworkDays,
        double expectedWorkday
    )
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE gives these values. MySheet previously returned #VALUE! for the
        // currency rows; all other rows already matched and guard the shared numeric-text coercion.
        await Assert
            .That(Num(Calc($"=NETWORKDAYS(45362,45376,\"{text}\")")))
            .IsEqualTo(expectedNetworkDays);
        await Assert.That(Num(Calc($"=WORKDAY(45362,5,\"{text}\")"))).IsEqualTo(expectedWorkday);
    }

    [Test]
    public async Task WorkdayFamily_ParenthesizedNegativeHolidayIsNum()
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE coerces "(5)" to -5, then rejects the negative serial as #NUM!.
        // MySheet already matched; this pins the shared coercion after moving numeric text out of date parsing.
        await Assert.That(Calc("=NETWORKDAYS(45362,45376,\"(5)\")")).IsEqualTo(ErrorValue.Number);
        await Assert.That(Calc("=WORKDAY(45362,5,\"(5)\")")).IsEqualTo(ErrorValue.Number);
    }

    [Test]
    [Arguments("45363", 10, 45370)]
    [Arguments("$1,000", 11, 45369)]
    [Arguments("45,363", 10, 45370)]
    public async Task WorkdayIntlFamily_CoercesNumericHolidayText(
        string text,
        double expectedNetworkDays,
        double expectedWorkday
    )
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE matches the non-INTL twins for all three measured rows.
        await Assert
            .That(Num(Calc($"=NETWORKDAYS.INTL(45362,45376,1,\"{text}\")")))
            .IsEqualTo(expectedNetworkDays);
        await Assert
            .That(Num(Calc($"=WORKDAY.INTL(45362,5,1,\"{text}\")")))
            .IsEqualTo(expectedWorkday);
    }

    [Test]
    public async Task Workday_MatchesTheDocExamples()
    {
        // WORKDAY page: start 10/1/2008, 151 days → 4/30/2009; with holidays 11/26/2008,12/4/2008,1/21/2009
        // → 5/5/2009. Compared as dates (the page's serials render as dates).
        (string, string)[] holidays =
        [
            ("W4", "=DATE(2008,11,26)"),
            ("W5", "=DATE(2008,12,4)"),
            ("W6", "=DATE(2009,1,21)"),
        ];
        await Assert.That(Calc("=WORKDAY(DATE(2008,10,1),151)=DATE(2009,4,30)") as bool?).IsTrue();
        await Assert
            .That(Calc("=WORKDAY(DATE(2008,10,1),151,W4:W6)=DATE(2009,5,5)", holidays) as bool?)
            .IsTrue();
    }

    [Test]
    public async Task WorkdayIntl_MatchesTheDocExamples()
    {
        // WORKDAY.INTL page: (2012,1,1),90,11 (Sunday-only weekend) → serial 41013 (= 4/14/2012);
        //   (2012,1,1),30,17 (Saturday-only) → 2/5/2012; (2012,1,1),30,0 → #NUM! (invalid weekend number).
        await Assert.That(Num(Calc("=WORKDAY.INTL(DATE(2012,1,1),90,11)"))).IsEqualTo(41013d);
        await Assert
            .That(Calc("=WORKDAY.INTL(DATE(2012,1,1),30,17)=DATE(2012,2,5)") as bool?)
            .IsTrue();
        await Assert.That(Calc("=WORKDAY.INTL(DATE(2012,1,1),30,0)")).IsEqualTo(ErrorValue.Number);
    }

    [Test]
    public async Task WorkdayIntl_AllWeekendIsValue()
    {
        // WORKDAY.INTL with every day off has no day to land on (unlike NETWORKDAYS.INTL, which answers 0).
        // The error is #VALUE!, not the #NUM! the Microsoft page implies — MEASURED on Aspose.Cells 26.6.0 on
        // 2026-09-09, PLAIN cell entry: WORKDAY.INTL(DATE(2012,1,1),30,"1111111") =
        // WORKDAY.INTL(45366,5,"1111111") = WORKDAY.INTL(1,5,"1111111") = #VALUE!. Under the master plan's P0
        // rule a measurement beats a documentation page.
        await Assert
            .That(Calc("=WORKDAY.INTL(DATE(2012,1,1),30,\"1111111\")"))
            .IsEqualTo(ErrorValue.NotValue);
        // Zero days never moves, so it answers the start even under an all-weekend schedule (measured 45366).
        await Assert.That(Num(Calc("=WORKDAY.INTL(45366,0,\"1111111\")"))).IsEqualTo(45366d);
    }

    [Test]
    public async Task Workday_NegativeDaysWalkBackward()
    {
        // Negative days go to a past date (WORKDAY page: "a negative value yields a past date").
        // From Wednesday 1/11/2012 back 3 working days → Friday 1/6/2012 (DERIVED, default Sat/Sun weekend).
        await Assert.That(Calc("=WORKDAY(DATE(2012,1,11),-3)=DATE(2012,1,6)") as bool?).IsTrue();
    }

    [Test]
    public async Task Workday_ExtremeDayCountsNeverThrow()
    {
        // Aspose.Cells 26.7.0 at AZ5000, PLAIN/CSE: -3000000000 and int.MinValue both return 45362;
        // int.MinValue + 1 returns 1288535553; 3000000000 and int.MaxValue throw CellsException; 5 returns
        // 45369. MySheet's robustness contract instead makes every out-of-range result #NUM!.
        await Assert.That(Calc("=WORKDAY(45362,-3000000000)")).IsEqualTo(ErrorValue.Number);
        await Assert.That(Calc("=WORKDAY(45362,-2147483648)")).IsEqualTo(ErrorValue.Number);
        await Assert.That(Calc("=WORKDAY(45362,-2147483647)")).IsEqualTo(ErrorValue.Number);
        await Assert.That(Calc("=WORKDAY(45362,3000000000)")).IsEqualTo(ErrorValue.Number);
        await Assert.That(Calc("=WORKDAY(45362,2147483647)")).IsEqualTo(ErrorValue.Number);
        await Assert.That(Num(Calc("=WORKDAY(45362,5)"))).IsEqualTo(45369d);

        // The same contract applies when the extreme walk includes holidays.
        await Assert
            .That(Calc("=WORKDAY(45362,-3000000000,A1:A1)", ("A1", "=45361")))
            .IsEqualTo(ErrorValue.Number);
    }

    [Test]
    public async Task WorkdayIntl_ExtremeDayCountsNeverThrow()
    {
        // Aspose.Cells 26.7.0 at AZ5000, PLAIN/CSE: -3000000000 and int.MinValue both return 45362;
        // int.MinValue + 1 returns 1789615070; 3000000000 and int.MaxValue throw CellsException; 5 with
        // weekend 11 returns 45367. MySheet's robustness contract instead makes every out-of-range result #NUM!.
        await Assert
            .That(Calc("=WORKDAY.INTL(45362,-3000000000,11,A1:A1)", ("A1", "=45361")))
            .IsEqualTo(ErrorValue.Number);
        await Assert
            .That(Calc("=WORKDAY.INTL(45362,-2147483648,\"1000000\")"))
            .IsEqualTo(ErrorValue.Number);
        await Assert
            .That(Calc("=WORKDAY.INTL(45362,-2147483647,\"1000000\")"))
            .IsEqualTo(ErrorValue.Number);
        await Assert
            .That(Calc("=WORKDAY.INTL(45362,3000000000,\"1000000\")"))
            .IsEqualTo(ErrorValue.Number);
        await Assert
            .That(Calc("=WORKDAY.INTL(45362,2147483647,\"1000000\")"))
            .IsEqualTo(ErrorValue.Number);
        await Assert.That(Num(Calc("=WORKDAY.INTL(45362,5,11)"))).IsEqualTo(45367d);
    }
}
