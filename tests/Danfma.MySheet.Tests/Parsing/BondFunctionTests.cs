using Danfma.MySheet.Expressions;
using Danfma.MySheet.Parsing;
using Excel.FinancialFunctions;

namespace Danfma.MySheet.Tests.Parsing;

/// <summary>
/// Wave-6 bond math: coupon schedule, PRICE/YIELD/DURATION/MDURATION, accrued interest, single-period
/// discount securities and T-bills. Expected values come from the <see cref="Financial"/> oracle. Bond day
/// counts and coupon dates were fuzzed against the oracle across the five bases and three frequencies.
/// <para>
/// The oracle's <see cref="DateTime"/> answers are turned into serials with <see cref="DateTime.ToOADate"/>,
/// which keeps it an INDEPENDENT oracle and is valid only because every fixture date is modern: from serial 61
/// (1900-03-01) up an Excel serial and the OLE Automation date are the same number. Below that they differ —
/// see <c>DateEpochTests</c>.
/// </para>
/// </summary>
public class BondFunctionTests
{
    private const double Tolerance = 1e-9;

    private static object? Calc(string formula)
    {
        var workbook = new Workbook();
        var sheet = workbook.Sheets.Add("Sheet1");
        return ExpressionParser.Parse(formula, sheet).Evaluate(workbook).AsObject();
    }

    private static double Num(object? value) => value is double d ? d : double.NaN;

    private static readonly DateTime Settlement = new(2011, 1, 25);
    private static readonly DateTime Maturity = new(2015, 11, 15);

    // ---- coupon schedule (semi-annual, US 30/360) ----

    [Test]
    public async Task CoupPcd_MatchesExcel()
    {
        var expected = Financial
            .CoupPCD(Settlement, Maturity, Frequency.SemiAnnual, DayCountBasis.UsPsa30_360)
            .ToOADate();
        await Assert
            .That(Num(Calc("=COUPPCD(DATE(2011,1,25),DATE(2015,11,15),2)")))
            .IsEqualTo(expected)
            .Within(Tolerance);
    }

    [Test]
    public async Task CoupNcd_MatchesExcel()
    {
        var expected = Financial
            .CoupNCD(Settlement, Maturity, Frequency.SemiAnnual, DayCountBasis.UsPsa30_360)
            .ToOADate();
        await Assert
            .That(Num(Calc("=COUPNCD(DATE(2011,1,25),DATE(2015,11,15),2)")))
            .IsEqualTo(expected)
            .Within(Tolerance);
    }

    [Test]
    public async Task CoupNum_MatchesExcel()
    {
        var expected = Financial.CoupNum(
            Settlement,
            Maturity,
            Frequency.SemiAnnual,
            DayCountBasis.UsPsa30_360
        );
        await Assert
            .That(Num(Calc("=COUPNUM(DATE(2011,1,25),DATE(2015,11,15),2)")))
            .IsEqualTo(expected)
            .Within(Tolerance);
    }

    [Test]
    public async Task CoupDays_AcrossBases_MatchExcel()
    {
        foreach (var basis in new[] { 0, 1, 2, 3, 4 })
        {
            var expected = Financial.CoupDays(
                Settlement,
                Maturity,
                Frequency.SemiAnnual,
                (DayCountBasis)basis
            );
            await Assert
                .That(Num(Calc($"=COUPDAYS(DATE(2011,1,25),DATE(2015,11,15),2,{basis})")))
                .IsEqualTo(expected)
                .Within(Tolerance);
        }
    }

    [Test]
    public async Task CoupDayBs_AcrossBases_MatchExcel()
    {
        foreach (var basis in new[] { 0, 1, 2, 3, 4 })
        {
            var expected = Financial.CoupDaysBS(
                Settlement,
                Maturity,
                Frequency.SemiAnnual,
                (DayCountBasis)basis
            );
            await Assert
                .That(Num(Calc($"=COUPDAYBS(DATE(2011,1,25),DATE(2015,11,15),2,{basis})")))
                .IsEqualTo(expected)
                .Within(Tolerance);
        }
    }

    [Test]
    public async Task CoupDaysNc_AcrossBases_MatchExcel()
    {
        foreach (var basis in new[] { 0, 1, 2, 3, 4 })
        {
            var expected = Financial.CoupDaysNC(
                Settlement,
                Maturity,
                Frequency.SemiAnnual,
                (DayCountBasis)basis
            );
            await Assert
                .That(Num(Calc($"=COUPDAYSNC(DATE(2011,1,25),DATE(2015,11,15),2,{basis})")))
                .IsEqualTo(expected)
                .Within(Tolerance);
        }
    }

    [Test]
    public async Task CoupFunctions_SettlementNotBeforeMaturity_ReturnNum()
    {
        await Assert
            .That(Calc("=COUPNUM(DATE(2015,11,15),DATE(2011,1,25),2)"))
            .IsEqualTo(ErrorValue.Number);
    }

    [Test]
    public async Task Coup_InvalidFrequency_ReturnsNum()
    {
        await Assert
            .That(Calc("=COUPDAYS(DATE(2011,1,25),DATE(2015,11,15),3)"))
            .IsEqualTo(ErrorValue.Number);
    }

    [Test]
    public async Task Coup_InvalidBasis_ReturnsNum()
    {
        await Assert
            .That(Calc("=COUPDAYS(DATE(2011,1,25),DATE(2015,11,15),2,5)"))
            .IsEqualTo(ErrorValue.Number);
    }

    // ---- PRICE / YIELD / DURATION / MDURATION (MS doc examples) ----

    [Test]
    public async Task Price_MatchesExcel()
    {
        // MS example: settlement 2008-02-15, maturity 2017-11-15, coupon 5.75%, yield 6.5%, freq 2, basis 0.
        var expected = Financial.Price(
            new DateTime(2008, 2, 15),
            new DateTime(2017, 11, 15),
            0.0575,
            0.065,
            100,
            Frequency.SemiAnnual,
            DayCountBasis.UsPsa30_360
        );
        await Assert
            .That(Num(Calc("=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)")))
            .IsEqualTo(expected)
            .Within(1e-6);
    }

    [Test]
    public async Task Price_AllBases_MatchExcel()
    {
        foreach (var basis in new[] { 0, 1, 2, 3, 4 })
        {
            var expected = Financial.Price(
                Settlement,
                Maturity,
                0.05,
                0.06,
                100,
                Frequency.SemiAnnual,
                (DayCountBasis)basis
            );
            await Assert
                .That(
                    Num(Calc($"=PRICE(DATE(2011,1,25),DATE(2015,11,15),0.05,0.06,100,2,{basis})"))
                )
                .IsEqualTo(expected)
                .Within(1e-6);
        }
    }

    [Test]
    public async Task Yield_MatchesExcel()
    {
        // MS example: settlement 2008-02-15, maturity 2016-11-15, coupon 5.75%, price 95.04287, freq 2, basis 0.
        var expected = Financial.Yield(
            new DateTime(2008, 2, 15),
            new DateTime(2016, 11, 15),
            0.0575,
            95.04287,
            100,
            Frequency.SemiAnnual,
            DayCountBasis.UsPsa30_360
        );
        await Assert
            .That(Num(Calc("=YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)")))
            .IsEqualTo(expected)
            .Within(1e-6);
    }

    [Test]
    public async Task PriceYield_InverseAcrossBases()
    {
        // YIELD must invert PRICE for every basis.
        foreach (var basis in new[] { 0, 1, 2, 3, 4 })
        {
            var price = Num(
                Calc($"=PRICE(DATE(2011,1,25),DATE(2015,11,15),0.05,0.06,100,2,{basis})")
            );
            var yield = Num(
                Calc(
                    $"=YIELD(DATE(2011,1,25),DATE(2015,11,15),0.05,{price.ToString(System.Globalization.CultureInfo.InvariantCulture)},100,2,{basis})"
                )
            );
            await Assert.That(yield).IsEqualTo(0.06).Within(1e-6);
        }
    }

    [Test]
    public async Task Price_LastPeriod_MatchesExcel()
    {
        // Settlement inside the final coupon period (n == 1) uses the simple-interest branch.
        var expected = Financial.Price(
            new DateTime(2017, 7, 1),
            new DateTime(2017, 11, 15),
            0.0575,
            0.065,
            100,
            Frequency.SemiAnnual,
            DayCountBasis.UsPsa30_360
        );
        await Assert
            .That(Num(Calc("=PRICE(DATE(2017,7,1),DATE(2017,11,15),0.0575,0.065,100,2,0)")))
            .IsEqualTo(expected)
            .Within(1e-6);
    }

    [Test]
    public async Task Duration_MatchesExcel()
    {
        var expected = Financial.Duration(
            new DateTime(2008, 1, 1),
            new DateTime(2016, 1, 1),
            0.08,
            0.09,
            Frequency.SemiAnnual,
            DayCountBasis.ActualActual
        );
        await Assert
            .That(Num(Calc("=DURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)")))
            .IsEqualTo(expected)
            .Within(1e-6);
    }

    [Test]
    public async Task MDuration_MatchesExcel()
    {
        var expected = Financial.MDuration(
            new DateTime(2008, 1, 1),
            new DateTime(2016, 1, 1),
            0.08,
            0.09,
            Frequency.SemiAnnual,
            DayCountBasis.ActualActual
        );
        await Assert
            .That(Num(Calc("=MDURATION(DATE(2008,1,1),DATE(2016,1,1),0.08,0.09,2,1)")))
            .IsEqualTo(expected)
            .Within(1e-6);
    }

    // ---- accrued interest ----

    [Test]
    public async Task AccrInt_MatchesExcel()
    {
        var expected = Financial.AccrInt(
            new DateTime(2008, 3, 1),
            new DateTime(2008, 8, 31),
            new DateTime(2008, 5, 1),
            0.1,
            1000,
            Frequency.SemiAnnual,
            DayCountBasis.UsPsa30_360
        );
        await Assert
            .That(Num(Calc("=ACCRINT(DATE(2008,3,1),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0)")))
            .IsEqualTo(expected)
            .Within(1e-6);
    }

    [Test]
    public async Task BondBasis0_DoesNotNormalizeAFebruaryEndStart()
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE counts Feb 28 -> Mar 31 as 33/360 in the bond family.
        // MySheet previously normalized the start to day 30 and counted 31/360.
        await Assert
            .That(Num(Calc("=ACCRINTM(DATE(2023,2,28),DATE(2023,3,31),0.1,1000,0)")))
            .IsEqualTo(9.166666666666666)
            .Within(Tolerance);
        await Assert
            .That(
                Num(Calc("=ACCRINT(DATE(2023,2,28),DATE(2023,8,31),DATE(2023,3,31),0.1,1000,2,0)"))
            )
            .IsEqualTo(9.166666666666666)
            .Within(Tolerance);
        await Assert
            .That(Num(Calc("=COUPDAYSNC(DATE(2023,2,28),DATE(2023,8,31),2,0)")))
            .IsEqualTo(182d);
        await Assert
            .That(Num(Calc("=DISC(DATE(2023,2,28),DATE(2023,3,31),95,100,0)")))
            .IsEqualTo(0.5454545454545459)
            .Within(Tolerance);
    }

    [Test]
    public async Task AccrInt_CalcMethodDoesNotDiscardPriorCouponPeriods()
    {
        const string args = "DATE(2008,1,1),DATE(2011,7,1),DATE(2010,4,15),0.08,1000,2,0";
        // Aspose.Cells 26.7.0 PLAIN/CSE returns 182.88888888888889 for both values. MySheet previously
        // returned 183.1111111111111 for TRUE and -56.88888888888889 for FALSE.
        await Assert
            .That(Num(Calc($"=ACCRINT({args},TRUE)")))
            .IsEqualTo(182.88888888888889)
            .Within(Tolerance);
        await Assert
            .That(Num(Calc($"=ACCRINT({args},FALSE)")))
            .IsEqualTo(182.88888888888889)
            .Within(Tolerance);
    }

    [Test]
    public async Task BondBasis0_HasNoFebruaryEndAdjustment()
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE uses the literal February day in bond basis 0. MySheet's former
        // end-of-February adjustment produced 80.44444444444444, 80.22222222222223, and 30.
        await Assert
            .That(Num(Calc("=ACCRINTM(DATE(2023,2,28),DATE(2024,2,29),0.08,1000,0)")))
            .IsEqualTo(80.22222222222223)
            .Within(Tolerance);
        await Assert
            .That(Num(Calc("=ACCRINTM(DATE(2024,2,29),DATE(2025,2,28),0.08,1000,0)")))
            .IsEqualTo(79.77777777777777)
            .Within(Tolerance);
        await Assert
            .That(Num(Calc("=COUPDAYSNC(DATE(2024,1,31),DATE(2024,2,29),2,0)")))
            .IsEqualTo(29d);
    }

    [Test]
    public async Task BondBasis0_IdenticalCouponBoundaryCountsZero()
    {
        // With the measured literal-February rule, identical Feb-end/day-31 coupon boundaries are zero
        // without a dedicated equality exception.
        await Assert
            .That(Num(Calc("=COUPDAYBS(DATE(2023,2,28),DATE(2025,2,28),2,0)")))
            .IsEqualTo(0d);
        await Assert
            .That(Num(Calc("=COUPDAYBS(DATE(2024,2,29),DATE(2028,2,29),2,0)")))
            .IsEqualTo(0d);
        await Assert
            .That(Num(Calc("=COUPDAYBS(DATE(2023,1,31),DATE(2025,1,31),2,0)")))
            .IsEqualTo(0d);
    }

    [Test]
    public async Task AccrInt_CalcMethodAcceptsTextWords()
    {
        const string arguments = "DATE(2008,1,1),DATE(2011,7,1),DATE(2010,4,15),0.08,1000,2,0";
        // Aspose.Cells 26.7.0 PLAIN/CSE accepts TRUE/FALSE text; both were #VALUE! in MySheet.
        await Assert
            .That(Calc($"=ACCRINT({arguments},\"TRUE\")"))
            .IsEqualTo(Calc($"=ACCRINT({arguments},TRUE)"));
        await Assert
            .That(Calc($"=ACCRINT({arguments},\"FALSE\")"))
            .IsEqualTo(Calc($"=ACCRINT({arguments},FALSE)"));
    }

    [Test]
    public async Task AccrInt_MultiPeriodAllBases_MatchExcel()
    {
        // Issue well before settlement (accrual spans several coupon periods); first_interest >= settlement.
        foreach (var basis in new[] { 0, 1, 2, 3, 4 })
        {
            var expected = Financial.AccrInt(
                new DateTime(2008, 1, 1),
                new DateTime(2011, 7, 1),
                new DateTime(2010, 4, 15),
                0.08,
                1000,
                Frequency.SemiAnnual,
                (DayCountBasis)basis
            );
            // Excel.FinancialFunctions gives 183.1111111111111 for basis 0; Aspose.Cells 26.7.0 PLAIN/CSE
            // gives 182.88888888888889, which is the project's Excel oracle.
            if (basis == 0)
            {
                expected = 182.88888888888889;
            }

            await Assert
                .That(
                    Num(
                        Calc(
                            $"=ACCRINT(DATE(2008,1,1),DATE(2011,7,1),DATE(2010,4,15),0.08,1000,2,{basis})"
                        )
                    )
                )
                .IsEqualTo(expected)
                .Within(1e-6);
        }
    }

    [Test]
    public async Task AccrIntM_MatchesExcel()
    {
        var expected = Financial.AccrIntM(
            new DateTime(2008, 4, 1),
            new DateTime(2008, 6, 15),
            0.1,
            1000,
            DayCountBasis.Actual365
        );
        await Assert
            .That(Num(Calc("=ACCRINTM(DATE(2008,4,1),DATE(2008,6,15),0.1,1000,3)")))
            .IsEqualTo(expected)
            .Within(1e-6);
    }

    // ---- single-period discount / interest securities ----

    [Test]
    public async Task Disc_MatchesExcel()
    {
        var expected = Financial.Disc(
            new DateTime(2018, 1, 25),
            new DateTime(2018, 6, 15),
            97.975,
            100,
            DayCountBasis.Actual360
        );
        await Assert
            .That(Num(Calc("=DISC(DATE(2018,1,25),DATE(2018,6,15),97.975,100,2)")))
            .IsEqualTo(expected)
            .Within(1e-9);
    }

    [Test]
    public async Task IntRate_MatchesExcel()
    {
        var expected = Financial.IntRate(
            new DateTime(2008, 2, 15),
            new DateTime(2008, 5, 15),
            1000000,
            1014420,
            DayCountBasis.Actual360
        );
        await Assert
            .That(Num(Calc("=INTRATE(DATE(2008,2,15),DATE(2008,5,15),1000000,1014420,2)")))
            .IsEqualTo(expected)
            .Within(1e-9);
    }

    [Test]
    public async Task Received_MatchesExcel()
    {
        var expected = Financial.Received(
            new DateTime(2008, 2, 15),
            new DateTime(2008, 5, 15),
            1000000,
            0.0575,
            DayCountBasis.Actual360
        );
        await Assert
            .That(Num(Calc("=RECEIVED(DATE(2008,2,15),DATE(2008,5,15),1000000,0.0575,2)")))
            .IsEqualTo(expected)
            .Within(1e-6);
    }

    [Test]
    public async Task PriceDisc_MatchesExcel()
    {
        var expected = Financial.PriceDisc(
            new DateTime(2008, 2, 16),
            new DateTime(2008, 3, 1),
            0.0525,
            100,
            DayCountBasis.Actual360
        );
        await Assert
            .That(Num(Calc("=PRICEDISC(DATE(2008,2,16),DATE(2008,3,1),0.0525,100,2)")))
            .IsEqualTo(expected)
            .Within(1e-9);
    }

    [Test]
    public async Task YieldDisc_MatchesExcel()
    {
        var expected = Financial.YieldDisc(
            new DateTime(2008, 2, 16),
            new DateTime(2008, 3, 1),
            99.795,
            100,
            DayCountBasis.Actual360
        );
        await Assert
            .That(Num(Calc("=YIELDDISC(DATE(2008,2,16),DATE(2008,3,1),99.795,100,2)")))
            .IsEqualTo(expected)
            .Within(1e-9);
    }

    [Test]
    public async Task PriceMat_MatchesExcel()
    {
        var expected = Financial.PriceMat(
            new DateTime(2008, 2, 15),
            new DateTime(2008, 4, 13),
            new DateTime(2007, 11, 11),
            0.061,
            0.061,
            DayCountBasis.Actual360
        );
        await Assert
            .That(
                Num(
                    Calc(
                        "=PRICEMAT(DATE(2008,2,15),DATE(2008,4,13),DATE(2007,11,11),0.061,0.061,2)"
                    )
                )
            )
            .IsEqualTo(expected)
            .Within(1e-6);
    }

    [Test]
    public async Task YieldMat_MatchesExcel()
    {
        var expected = Financial.YieldMat(
            new DateTime(2008, 3, 15),
            new DateTime(2008, 11, 3),
            new DateTime(2007, 11, 8),
            0.0625,
            100.0123,
            DayCountBasis.Actual360
        );
        await Assert
            .That(
                Num(
                    Calc(
                        "=YIELDMAT(DATE(2008,3,15),DATE(2008,11,3),DATE(2007,11,8),0.0625,100.0123,2)"
                    )
                )
            )
            .IsEqualTo(expected)
            .Within(1e-6);
    }

    // ---- T-bills ----

    [Test]
    public async Task TBillEq_MatchesExcel()
    {
        var expected = Financial.TBillEq(
            new DateTime(2008, 3, 31),
            new DateTime(2008, 6, 1),
            0.0914
        );
        await Assert
            .That(Num(Calc("=TBILLEQ(DATE(2008,3,31),DATE(2008,6,1),0.0914)")))
            .IsEqualTo(expected)
            .Within(1e-9);
    }

    [Test]
    public async Task TBillPrice_MatchesExcel()
    {
        var expected = Financial.TBillPrice(
            new DateTime(2008, 3, 31),
            new DateTime(2008, 6, 1),
            0.09
        );
        await Assert
            .That(Num(Calc("=TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)")))
            .IsEqualTo(expected)
            .Within(1e-9);
    }

    [Test]
    public async Task TBillYield_MatchesExcel()
    {
        var expected = Financial.TBillYield(
            new DateTime(2008, 3, 31),
            new DateTime(2008, 6, 1),
            98.45
        );
        await Assert
            .That(Num(Calc("=TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)")))
            .IsEqualTo(expected)
            .Within(1e-9);
    }

    [Test]
    public async Task TBill_MaturityOverOneYear_ReturnsNum()
    {
        await Assert
            .That(Calc("=TBILLPRICE(DATE(2008,3,31),DATE(2010,6,1),0.09)"))
            .IsEqualTo(ErrorValue.Number);
    }

    [Test]
    public async Task Price_SurvivesSaveAndLoad()
    {
        var workbook = new Workbook();
        var sheet = workbook.Sheets.Add("Sheet1");
        sheet["A1"] = ExpressionParser.Parse(
            "=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)",
            sheet
        );
        sheet["A2"] = ExpressionParser.Parse("=COUPNUM(DATE(2011,1,25),DATE(2015,11,15),2)", sheet);

        var path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName());

        try
        {
            workbook.Save(path);
            var loaded = Workbook.Load(path);
            var loadedSheet = loaded["Sheet1"];

            var expectedPrice = Financial.Price(
                new DateTime(2008, 2, 15),
                new DateTime(2017, 11, 15),
                0.0575,
                0.065,
                100,
                Frequency.SemiAnnual,
                DayCountBasis.UsPsa30_360
            );
            await Assert
                .That(Num(loadedSheet["A1"].Evaluate(loaded).AsObject()))
                .IsEqualTo(expectedPrice)
                .Within(1e-6);
            await Assert
                .That(Num(loadedSheet["A2"].Evaluate(loaded).AsObject()))
                .IsEqualTo(10)
                .Within(Tolerance);
        }
        finally
        {
            File.Delete(path);
        }
    }
}
