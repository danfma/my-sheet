using System.Runtime.ExceptionServices;
using Danfma.MySheet.Expressions;
using Danfma.MySheet.Parsing;

namespace Danfma.MySheet.Tests.Expressions;

public class ScalarEvaluationAllocationTests
{
    [Test]
    [Arguments("=A1*2")]
    [Arguments("=IF(A1>500,A1*2,A1)")]
    [Arguments("=ROUND(A1*1.1,2)")]
    [Arguments("=PMT(0.01,360,A1)")]
    [Arguments("=IF(A1>500,IF(A1>2000,A1*3,A1*2),A1)")]
    public async Task ScalarFormula_EvaluatesWithZeroAllocations_AfterWarmup(string formula)
    {
        var workbook = new Workbook();
        var sheet = workbook.Sheets.Add("Sheet1");
        sheet["A1"] = new NumberValue(1000);
        sheet["B1"] = ExpressionParser.Parse(formula, sheet);

        var (allocated, last) = MeasureEvictedReevaluationBytes(workbook, columnCount: 2, "B1");

        await Assert.That(last.Kind).IsEqualTo(ComputedValueKind.Number);
        await Assert.That(allocated).IsEqualTo(0L);
    }

    [Test]
    public async Task ChainedScalarFormulas_EvaluateWithZeroAllocations_AfterWarmup()
    {
        var workbook = new Workbook();
        var sheet = workbook.Sheets.Add("Sheet1");
        sheet["A1"] = new NumberValue(1000);
        sheet["B1"] = ExpressionParser.Parse("=A1*2", sheet);
        sheet["C1"] = ExpressionParser.Parse("=IF(B1>500,B1+1,B1)", sheet);
        sheet["D1"] = ExpressionParser.Parse("=ROUND(C1/3,2)", sheet);

        var (allocated, last) = MeasureEvictedReevaluationBytes(workbook, columnCount: 4, "D1");

        await Assert.That(last.ToDouble()).IsEqualTo(667.0);
        await Assert.That(allocated).IsEqualTo(0L);
    }

    [Test]
    public async Task PooledConditionCache_DoesNotLeakAcrossSharedFormulaSlaves()
    {
        double singleB1 = 0;
        double singleB2 = 0;
        double multiB1 = 0;
        double multiB2 = 0;
        double multiB3 = 0;
        double xlookupE1 = 0;
        double xlookupE2 = 0;

        RunOnFreshThread(() =>
        {
            // Single-IF shared master exercises the inline _singleCondition slot across slaves.
            var singleWb = new Workbook();
            var singleSheet = singleWb.Sheets.Add("Sheet1");
            singleSheet["A1"] = new NumberValue(1000);
            singleSheet["A2"] = new NumberValue(100);
            var singleMaster = ExpressionParser.ParseAnchoredMasterBody(
                ExpressionParser.TokenizeFormulaBody("IF(A1>500,A1*2,A1)"),
                singleSheet
            );
            singleSheet["B1"] = new SharedFormulaSlave(singleMaster, 0, 0);
            singleSheet["B2"] = new SharedFormulaSlave(singleMaster, 1, 0);
            singleB1 = singleWb.GetCellValue("Sheet1", "B1").ToDouble();
            singleB2 = singleWb.GetCellValue("Sheet1", "B2").ToDouble();

            // Nested-IF shared master exercises the spilled _values dictionary across slaves.
            var multiWb = new Workbook();
            var multiSheet = multiWb.Sheets.Add("Sheet1");
            multiSheet["A1"] = new NumberValue(1000);
            multiSheet["A2"] = new NumberValue(100);
            multiSheet["A3"] = new NumberValue(-5);
            var multiMaster = ExpressionParser.ParseAnchoredMasterBody(
                ExpressionParser.TokenizeFormulaBody("IF(A1>0,IF(A1>500,A1*2,A1+1),0)"),
                multiSheet
            );
            multiSheet["B1"] = new SharedFormulaSlave(multiMaster, 0, 0);
            multiSheet["B2"] = new SharedFormulaSlave(multiMaster, 1, 0);
            multiSheet["B3"] = new SharedFormulaSlave(multiMaster, 2, 0);
            multiB1 = multiWb.GetCellValue("Sheet1", "B1").ToDouble();
            multiB2 = multiWb.GetCellValue("Sheet1", "B2").ToDouble();
            multiB3 = multiWb.GetCellValue("Sheet1", "B3").ToDouble();

            // Shared XLOOKUP master exercises _nodeMemos cleanup across slaves.
            var lookupWb = new Workbook();
            var lookupSheet = lookupWb.Sheets.Add("Sheet1");
            lookupSheet["A1"] = new NumberValue(10);
            lookupSheet["A2"] = new NumberValue(20);
            lookupSheet["C1"] = new NumberValue(10);
            lookupSheet["C2"] = new NumberValue(20);
            lookupSheet["D1"] = new NumberValue(100);
            lookupSheet["D2"] = new NumberValue(200);
            var lookupMaster = ExpressionParser.ParseAnchoredMasterBody(
                ExpressionParser.TokenizeFormulaBody("XLOOKUP(A1,C$1:C$2,D$1:D$2)"),
                lookupSheet
            );
            lookupSheet["E1"] = new SharedFormulaSlave(lookupMaster, 0, 0);
            lookupSheet["E2"] = new SharedFormulaSlave(lookupMaster, 1, 0);
            xlookupE1 = lookupWb.GetCellValue("Sheet1", "E1").ToDouble();
            xlookupE2 = lookupWb.GetCellValue("Sheet1", "E2").ToDouble();
        });

        await Assert.That(singleB1).IsEqualTo(2000.0);
        await Assert.That(singleB2).IsEqualTo(100.0);
        await Assert.That(multiB1).IsEqualTo(2000.0);
        await Assert.That(multiB2).IsEqualTo(101.0);
        await Assert.That(multiB3).IsEqualTo(0.0);
        await Assert.That(xlookupE1).IsEqualTo(100.0);
        await Assert.That(xlookupE2).IsEqualTo(200.0);
    }

    [Test]
    public async Task PooledConditionCache_IsolatesNestedCellEvaluations()
    {
        // (a) Volatile LET selector referencing an uncached child cell containing its own IF.
        var volatileWb = new Workbook { RandomSeed = 42 };
        var volatileSheet = volatileWb.Sheets.Add("Sheet1");
        volatileSheet["D1"] = new NumberValue(1);
        volatileSheet["A1"] = ExpressionParser.Parse("=IF(D1>0,5,100)", volatileSheet);
        volatileSheet["A2"] = new NumberValue(0);
        volatileSheet["A3"] = new NumberValue(9);
        volatileSheet["C1"] = ExpressionParser.Parse(
            "=LET(a,IF(RAND()<0.5,A1:A3,0),b,a,SUM(b*1))",
            volatileSheet
        );

        var seen = new HashSet<double>();
        for (var i = 0; i < 100; i++)
        {
            volatileWb.InvalidateCache();
            var val = volatileWb.GetCellValue("Sheet1", "C1");
            await Assert.That(val.Kind).IsEqualTo(ComputedValueKind.Number);
            seen.Add(val.ToDouble());
        }

        await Assert.That(seen.IsSubsetOf([0.0, 14.0])).IsTrue();
        await Assert.That(seen.Count).IsEqualTo(2);

        // (b) Nested SharedFormulaSlave cells sharing the exact same If master node.
        var nestedWb = new Workbook();
        var nestedSheet = nestedWb.Sheets.Add("Sheet1");
        nestedSheet["A1"] = new NumberValue(10);
        nestedSheet["A2"] = new NumberValue(-5);
        var master = ExpressionParser.ParseAnchoredMasterBody(
            ExpressionParser.TokenizeFormulaBody("IF(A1>0,B2+1,0)"),
            nestedSheet
        );
        nestedSheet["B1"] = new SharedFormulaSlave(master, 0, 0);
        nestedSheet["B2"] = new SharedFormulaSlave(master, 1, 0);

        var b1Depth2 = nestedWb.GetCellValue("Sheet1", "B1").ToDouble();
        var b2Depth2 = nestedWb.GetCellValue("Sheet1", "B2").ToDouble();
        await Assert.That(b1Depth2).IsEqualTo(1.0);
        await Assert.That(b2Depth2).IsEqualTo(0.0);

        nestedSheet["A2"] = new NumberValue(10);
        nestedSheet["A3"] = new NumberValue(-5);
        nestedSheet["B3"] = new SharedFormulaSlave(master, 2, 0);
        nestedWb.InvalidateCache();

        var b1Depth3 = nestedWb.GetCellValue("Sheet1", "B1").ToDouble();
        await Assert.That(b1Depth3).IsEqualTo(2.0);
    }

    [Test]
    public async Task PooledConditionCache_ReturnsClearedCache_WhenEvaluationThrows()
    {
        InvalidOperationException? thrown = null;
        double b2Value = 0;

        RunOnFreshThread(() =>
        {
            var workbook = new Workbook();
            workbook.RegisterFunction(
                "BOOM",
                (_, _) => throw new InvalidOperationException("boom")
            );
            var sheet = workbook.Sheets.Add("Sheet1");
            sheet["A1"] = new NumberValue(10);
            sheet["A2"] = new NumberValue(-5);

            var master = ExpressionParser.ParseAnchoredMasterBody(
                ExpressionParser.TokenizeFormulaBody("IF(A1>0,BOOM(),A1*2)"),
                sheet
            );
            sheet["B1"] = new SharedFormulaSlave(master, 0, 0);
            sheet["B2"] = new SharedFormulaSlave(master, 1, 0);

            try
            {
                _ = workbook.GetCellValue("Sheet1", "B1");
            }
            catch (InvalidOperationException ex)
            {
                thrown = ex;
            }

            // Reuses the same thread's returned cache; stale true condition would re-enter BOOM().
            b2Value = workbook.GetCellValue("Sheet1", "B2").ToDouble();
        });

        await Assert.That(thrown).IsNotNull();
        await Assert.That(b2Value).IsEqualTo(-10.0);
    }

    [Test]
    public async Task PooledConditionCache_CapsIdleDepthAndOversizedDictionaries()
    {
        // (a) Idle stack depth cap + single-IF allocates no dictionary.
        double chainResult = 0;
        int idleCountAfterChain = -1;
        bool chainTopHasConditionDict = true;

        RunOnFreshThread(() =>
        {
            var workbook = new Workbook();
            var sheet = workbook.Sheets.Add("Sheet1");
            const int depth = EvaluationContext.ConditionCache.MaxIdleCount + 40;
            sheet["A1"] = new NumberValue(1);
            for (var i = 2; i <= depth; i++)
            {
                sheet[$"A{i}"] = ExpressionParser.Parse($"=IF(A{i - 1}>0,A{i - 1}+1,0)", sheet);
            }

            chainResult = workbook.GetCellValue("Sheet1", $"A{depth}").ToDouble();
            idleCountAfterChain = EvaluationContext.ConditionCache.IdleCountForTesting;
            chainTopHasConditionDict = EvaluationContext
                .ConditionCache.PeekIdleForTesting()!
                .HasConditionDictionaryForTesting;
        });

        await Assert
            .That(chainResult)
            .IsEqualTo((double)(EvaluationContext.ConditionCache.MaxIdleCount + 40));
        await Assert
            .That(idleCountAfterChain)
            .IsEqualTo(EvaluationContext.ConditionCache.MaxIdleCount);
        await Assert.That(chainTopHasConditionDict).IsFalse();

        // (b) Oversized condition and node-memo dictionaries (> MaxRetainedDictionaryCapacity) are dropped on Return.
        double fortyIfsResult = 0;
        bool fortyIfsHasConditionDict = true;
        double fortyXLookupsResult = 0;
        bool fortyXLookupsHasNodeMemoDict = true;

        RunOnFreshThread(() =>
        {
            var workbook = new Workbook();
            var sheet = workbook.Sheets.Add("Sheet1");
            sheet["A1"] = new NumberValue(100);
            sheet["C1"] = new NumberValue(100);
            sheet["D1"] = new NumberValue(1);

            sheet["B1"] = ExpressionParser.Parse(
                "=" + string.Join("+", Enumerable.Range(0, 40).Select(i => $"IF(A1>{i},1,0)")),
                sheet
            );
            fortyIfsResult = workbook.GetCellValue("Sheet1", "B1").ToDouble();
            fortyIfsHasConditionDict = EvaluationContext
                .ConditionCache.PeekIdleForTesting()!
                .HasConditionDictionaryForTesting;

            sheet["B2"] = ExpressionParser.Parse(
                "="
                    + string.Join(
                        "+",
                        Enumerable.Range(0, 40).Select(_ => "XLOOKUP(A1,C1:C1,D1:D1)")
                    ),
                sheet
            );
            fortyXLookupsResult = workbook.GetCellValue("Sheet1", "B2").ToDouble();
            fortyXLookupsHasNodeMemoDict = EvaluationContext
                .ConditionCache.PeekIdleForTesting()!
                .HasNodeMemoDictionaryForTesting;
        });

        await Assert.That(fortyIfsResult).IsEqualTo(40.0);
        await Assert.That(fortyIfsHasConditionDict).IsFalse();
        await Assert.That(fortyXLookupsResult).IsEqualTo(40.0);
        await Assert.That(fortyXLookupsHasNodeMemoDict).IsFalse();

        // (c) Small multi-IF cell retains its dictionary across pooled reuses with 0 allocations.
        bool smallMultiIfHasConditionDict = false;
        long smallMultiIfAllocated = -1;
        double smallMultiIfValue = 0;

        RunOnFreshThread(() =>
        {
            var workbook = new Workbook();
            var sheet = workbook.Sheets.Add("Sheet1");
            sheet["A1"] = new NumberValue(1000);
            sheet["B1"] = ExpressionParser.Parse("=IF(A1>0,IF(A1>500,A1*2,A1),0)", sheet);

            _ = workbook.GetCellValue("Sheet1", "B1");
            smallMultiIfHasConditionDict = EvaluationContext
                .ConditionCache.PeekIdleForTesting()!
                .HasConditionDictionaryForTesting;

            var (allocated, last) = MeasureEvictedReevaluationBytes(workbook, columnCount: 2, "B1");
            smallMultiIfAllocated = allocated;
            smallMultiIfValue = last.ToDouble();
        });

        await Assert.That(smallMultiIfHasConditionDict).IsTrue();
        await Assert.That(smallMultiIfValue).IsEqualTo(2000.0);
        await Assert.That(smallMultiIfAllocated).IsEqualTo(0L);
    }

    private static void RunOnFreshThread(Action action)
    {
        ExceptionDispatchInfo? error = null;
        var thread = new Thread(() =>
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                error = ExceptionDispatchInfo.Capture(ex);
            }
        });
        thread.Start();
        thread.Join();
        error?.Throw();
    }

    private static (long AllocatedBytes, ComputedValue Last) MeasureEvictedReevaluationBytes(
        Workbook workbook,
        int columnCount,
        string targetId
    )
    {
        const int warmupPasses = 16;
        const int measuredPasses = 1_000;

        var last = default(ComputedValue);

        for (var i = 0; i < warmupPasses; i++)
        {
            for (var col = 1; col <= columnCount; col++)
            {
                workbook.EvictDense("Sheet1", col, 1);
            }

            last = workbook.GetCellValue("Sheet1", targetId);
        }

        var before = GC.GetAllocatedBytesForCurrentThread();

        for (var i = 0; i < measuredPasses; i++)
        {
            for (var col = 1; col <= columnCount; col++)
            {
                workbook.EvictDense("Sheet1", col, 1);
            }

            last = workbook.GetCellValue("Sheet1", targetId);
        }

        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        return (allocated, last);
    }
}
