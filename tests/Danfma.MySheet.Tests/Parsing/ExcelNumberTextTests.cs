using Danfma.MySheet.Expressions;
using Danfma.MySheet.Parsing;

namespace Danfma.MySheet.Tests.Parsing;

public class ExcelNumberTextTests
{
    private const string TinyDecimal =
        "0.000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000001";

    private static object? Calc(string formula, params (string Id, object Value)[] cells)
    {
        var workbook = new Workbook();
        var sheet = workbook.Sheets.Add("Sheet1");
        foreach (var (id, value) in cells)
        {
            sheet[id] = value switch
            {
                string text => new Danfma.MySheet.Expressions.StringValue(text),
                int number => new NumberValue(number),
                _ => throw new ArgumentException($"Unsupported value: {value.GetType()}"),
            };
        }

        return ExpressionParser.Parse(formula, sheet).Evaluate(workbook).AsObject();
    }

    [Test]
    [Arguments("5", 5.0)]
    [Arguments("-5", -5.0)]
    [Arguments("+5", 5.0)]
    [Arguments("5.", 5.0)]
    [Arguments(".5", 0.5)]
    [Arguments("1e3", 1000.0)]
    [Arguments("1E-3", 0.001)]
    [Arguments("1e", null)]
    [Arguments("  5  ", 5.0)]
    [Arguments("5 5", null)]
    [Arguments("\t5\t", null)]
    [Arguments("(5)", -5.0)]
    [Arguments("-(5)", null)]
    [Arguments("(-5)", null)]
    [Arguments("5-", null)]
    [Arguments("(5", -5.0)]
    [Arguments("$5", 5.0)]
    [Arguments("5$", null)]
    [Arguments("-$5", -5.0)]
    [Arguments("$-5", -5.0)]
    [Arguments("($5)", -5.0)]
    [Arguments("$ 5", 5.0)]
    [Arguments("$$5", null)]
    [Arguments("€5", 5.0)]
    [Arguments("5€", 5.0)]
    [Arguments("-€5", -5.0)]
    [Arguments("£5", null)]
    [Arguments("¥5", null)]
    [Arguments("R$5", null)]
    [Arguments("¤5", null)]
    [Arguments("1,000", 1000.0)]
    [Arguments("1,000,000", 1000000.0)]
    [Arguments("10,00", 1000.0)]
    [Arguments("1,2,3", null)]
    [Arguments("1,00,000", null)]
    [Arguments(",5", null)]
    [Arguments("5,", null)]
    [Arguments("1,000.5", 1000.5)]
    [Arguments("1.000,5", null)]
    [Arguments("$1,000.50", 1000.5)]
    [Arguments("5%", 0.05)]
    [Arguments("%5", null)]
    [Arguments("5 %", 0.05)]
    [Arguments("-5%", -0.05)]
    [Arguments("$5%", null)]
    [Arguments("5%%", null)]
    [Arguments("50%*", null)]
    [Arguments("1e2%", 1.0)]
    [Arguments("TRUE", null)]
    [Arguments("", null)]
    [Arguments("0x10", null)]
    [Arguments("1,0", null)]
    [Arguments("1,00", 100.0)]
    [Arguments("1,0000", 10000.0)]
    [Arguments("12,34", 1234.0)]
    [Arguments("123,45", 12345.0)]
    [Arguments("1234,56", 123456.0)]
    [Arguments("12,345,67", 1234567.0)]
    [Arguments("0,00", null)]
    [Arguments("€ 5", 5.0)]
    [Arguments("5 €", 5.0)]
    [Arguments("€5%", null)]
    [Arguments("(€5)", -5.0)]
    [Arguments("€-5", -5.0)]
    [Arguments("(5%)", -0.05)]
    [Arguments("+$5", 5.0)]
    [Arguments("+€5", 5.0)]
    [Arguments("1,23,456", null)]
    [Arguments("123,4,56", null)]
    [Arguments("1e999", null)]
    [Arguments("-1e999", null)]
    [Arguments("1e-999", null)]
    [Arguments("Infinity", null)]
    [Arguments("NaN", null)]
    [Arguments("∞", null)]
    [Arguments("1,000e3", 1000000.0)]
    [Arguments("1e3,000", null)]
    [Arguments("1,000.", 1000.0)]
    [Arguments(".5%", 0.005)]
    [Arguments("5.%", 0.05)]
    [Arguments("-.5", -0.5)]
    [Arguments("(.5)", -0.5)]
    [Arguments("$1,000,000.00", 1000000.0)]
    [Arguments("1,000,000,0", null)]
    [Arguments("10,000,00", 1000000.0)]
    [Arguments("1234,567", 1234567.0)]
    [Arguments("12345,67", 1234567.0)]
    [Arguments("0,50", null)]
    [Arguments("01,000", 1000.0)]
    [Arguments("−5", null)]
    [Arguments("5 ", null)]
    [Arguments("５", null)]
    [Arguments("5 $", null)]
    [Arguments("$5 ", 5.0)]
    [Arguments("( 5 )", -5.0)]
    [Arguments("(5 )", -5.0)]
    [Arguments("((5))", null)]
    [Arguments("$(5)", -5.0)]
    [Arguments("(-$5)", null)]
    [Arguments("(5)%", -0.05)]
    [Arguments("1e308", null)]
    [Arguments("1.8e308", null)]
    [Arguments("1e309", null)]
    [Arguments("1e-307", 1e-307)]
    [Arguments("1e-308", 0.0)]
    [Arguments("2.3e-308", 2.3e-308)]
    [Arguments("1e-320", null)]
    [Arguments("0e999", null)]
    [Arguments("0e-999", null)]
    [Arguments("0.000e-999", null)]
    [Arguments("1,22", 122.0)]
    [Arguments("111111,22222", 11111122222.0)]
    [Arguments("1,222.5", 1222.5)]
    [Arguments("1,22.5", null)]
    [Arguments("1,2222.5", null)]
    [Arguments("1,222,333", 1222333.0)]
    [Arguments("1,22,333", null)]
    [Arguments("1,2222,333", null)]
    [Arguments("0,000", null)]
    [Arguments("00,000", null)]
    [Arguments("$ (5)", -5.0)]
    [Arguments("($5)%", null)]
    [Arguments("$(5)%", null)]
    [Arguments("-(5)%", null)]
    [Arguments("€(5)", -5.0)]
    [Arguments("(5)€", -5.0)]
    [Arguments("(5€)", -5.0)]
    [Arguments("$((5))", null)]
    [Arguments("-$(5)", null)]
    [Arguments("$-(5)", null)]
    [Arguments("(5)$", null)]
    [Arguments("% (5)", null)]
    [Arguments("5€€", null)]
    [Arguments("$5€", null)]
    [Arguments("€5€", null)]
    [Arguments("€(5)€", null)]
    [Arguments("(5%)%", null)]
    [Arguments("(5€)€", null)]
    [Arguments("(€5€)", null)]
    [Arguments("($5)€", null)]
    [Arguments("(5%)€", null)]
    [Arguments("5%€", null)]
    [Arguments("5€%", null)]
    [Arguments("(5)%%", null)]
    [Arguments("(5))", -5.0)]
    [Arguments("( 5 )%", -0.05)]
    [Arguments("(5) %", -0.05)]
    [Arguments("(5 %)", -0.05)]
    [Arguments("$  5", 5.0)]
    [Arguments("- 5", -5.0)]
    [Arguments("-  $5", -5.0)]
    [Arguments("$ -5", -5.0)]
    [Arguments("(  5)", -5.0)]
    [Arguments("10e307", null)]
    [Arguments("0.1e308", 1e307)]
    [Arguments("9.99e307", 9.99e307)]
    [Arguments("99999e303", 9.9999e307)]
    [Arguments("100e-310", 0.0)]
    [Arguments("0.01e-306", 0.0)]
    [Arguments("1000e-311", 0.0)]
    [Arguments("0.5e-307", 5e-308)]
    [Arguments("1e0307", 1e307)]
    [Arguments("1e+307", 1e307)]
    [Arguments("1e-0308", 0.0)]
    [Arguments(TinyDecimal, 0.0)]
    [Arguments("12345,678,901", 12345678901.0)]
    [Arguments("123456,789,012", 123456789012.0)]
    [Arguments("1,000,00", 100000.0)]
    [Arguments("1,000,0000", 10000000.0)]
    [Arguments("1,000,00000", 100000000.0)]
    [Arguments("1,000,0", null)]
    [Arguments("1,000,00.5", null)]
    [Arguments("1,000,000.5", 1000000.5)]
    [Arguments("12,345,67.5", null)]
    [Arguments("1,000,000,00", 100000000.0)]
    [Arguments("1,000,000,0000", 10000000000.0)]
    [Arguments("1,000,000,00000", 100000000000.0)]
    [Arguments("12,34,567", null)]
    [Arguments("0,000,000", null)]
    [Arguments("01,000,000", 1000000.0)]
    [Arguments("1,000,", null)]
    [Arguments(",000", null)]
    public async Task ArithmeticTextCoercion_MatchesMeasuredExcelGrammar(
        string text,
        double? expected
    )
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE agree for every row. Date, time, fraction, and the
        // large-integer #NUM! distinction are excluded because they require separate result channels.
        var result = Calc($"=\"{text}\"*1");
        if (expected is { } number)
        {
            await Assert.That(result).IsEqualTo(number);
        }
        else
        {
            await Assert.That(result).IsEqualTo(ErrorValue.NotValue);
        }
    }

    [Test]
    [Arguments("$5", 5.0)]
    [Arguments("€5", 5.0)]
    [Arguments("5%", 0.05)]
    [Arguments("1,2,3", null)]
    public async Task SumDirectText_UsesSharedNumberTextGrammar(string text, double? expected)
    {
        // Before: $5/euro/percent returned #VALUE!, while malformed 1,2,3 returned 123.
        var result = Calc($"=SUM(\"{text}\",0)");
        if (expected is { } number)
        {
            await Assert.That(result).IsEqualTo(number);
        }
        else
        {
            await Assert.That(result).IsEqualTo(ErrorValue.NotValue);
        }
    }

    [Test]
    [Arguments("5", 2.0)]
    [Arguments("$5", 2.0)]
    [Arguments("€5", 2.0)]
    [Arguments("5$", 0.0)]
    public async Task CountIf_UsesSharedNumberTextGrammarForCriterionAndCells(
        string criterion,
        double expected
    )
    {
        // Fixture and values measured with Aspose.Cells 26.7.0 in PLAIN and CSE entry modes.
        var result = Calc($"=COUNTIF(A1:A3,\"{criterion}\")", ("A1", 5), ("A2", "$5"), ("A3", 6));
        await Assert.That(result).IsEqualTo(expected);
    }

    [Test]
    public async Task ArithmeticTextCoercion_EnforcesFiniteIntegerBoundary()
    {
        // Aspose 26.7.0: 309 digits is #NUM! (represented as #VALUE! by the Boolean parser API),
        // while 308 digits is 9.99999999999999E+307. Before: 309 digits produced Infinity.
        await Assert.That(Calc($"=\"{new string('9', 309)}\"*1")).IsEqualTo(ErrorValue.NotValue);
        await Assert
            .That((double)Calc($"=\"{new string('9', 308)}\"*1")!)
            .IsEqualTo(9.99999999999999e307)
            .Within(1e294);
    }

    [Test]
    public async Task ArithmeticTextCoercion_LongInput_DoesNotOverflowStack()
    {
        await Assert
            .That(Calc($"=\"{new string('9', 100_000)}\"*1"))
            .IsEqualTo(ErrorValue.NotValue);
    }

    [Test]
    [Arguments("5%", 0.05)]
    [Arguments("$5", 5.0)]
    [Arguments("1,2,3", null)]
    [Arguments("1e999", null)]
    public async Task NpvDirectText_UsesSharedNumberTextGrammar(string text, double? expected)
    {
        // Before: percent/currency returned #VALUE!, malformed grouping returned 123, and overflow
        // returned Infinity. Aspose 26.7.0 PLAIN/CSE agree on these expected values.
        var result = Calc($"=NPV(0,\"{text}\")");
        await Assert.That(result).IsEqualTo(expected is { } number ? number : ErrorValue.NotValue);
    }

    [Test]
    [Arguments("5", 5.0, 143.0)]
    [Arguments("\"5\"", 5.0, 143.0)]
    [Arguments("\"=5\"", 5.0, 143.0)]
    [Arguments("\"<>5\"", 7.0, 254.0)]
    [Arguments("\">=5\"", 1.0, 1.0)]
    [Arguments("\"<=5\"", 1.0, 1.0)]
    [Arguments("\">4\"", 1.0, 1.0)]
    [Arguments("\"<6\"", 1.0, 1.0)]
    [Arguments("\"-5\"", 1.0, 32.0)]
    [Arguments("\"=-5\"", 1.0, 32.0)]
    [Arguments("\"1000\"", 1.0, 64.0)]
    [Arguments("\"0.05\"", 1.0, 16.0)]
    [Arguments("\"$5\"", 5.0, 143.0)]
    public async Task CriteriaNumericOperators_MatchTextCellsPerOperator(
        string criterion,
        double count,
        double sum
    )
    {
        // Fixture A1:A8: number 5, then text 5, padded 5, $5, 5%, (5), 1,000, trailing-padded 5.
        // Before: equality converted only currency-marked text; ordered operators converted it too.
        var cells = CriteriaFixture();
        await Assert.That(Calc($"=COUNTIF(A1:A8,{criterion})", cells)).IsEqualTo(count);
        await Assert.That(Calc($"=SUMIF(A1:A8,{criterion},B1:B8)", cells)).IsEqualTo(sum);
    }

    [Test]
    public async Task CriteriaNumericOperators_AgreeAcrossCriteriaFamilyAndReferences()
    {
        var cells = CriteriaFixture();
        await Assert.That(Calc("=COUNTIFS(A1:A8,5)", cells)).IsEqualTo(5.0);
        await Assert.That(Calc("=AVERAGEIF(A1:A8,5,B1:B8)", cells)).IsEqualTo(28.6);
        await Assert.That(Calc("=SUMIFS(B1:B8,A1:A8,5)", cells)).IsEqualTo(143.0);
        await Assert.That(Calc("=COUNTIFS(A1:A8,\"<>5\")", cells)).IsEqualTo(7.0);
        await Assert.That(Calc("=AVERAGEIF(A1:A8,\"<>5\",B1:B8)", cells)).IsEqualTo(254.0 / 7.0);
        await Assert.That(Calc("=SUMIFS(B1:B8,A1:A8,\"<>5\")", cells)).IsEqualTo(254.0);
        await Assert.That(Calc("=COUNTIFS(A1:A8,\">=5\")", cells)).IsEqualTo(1.0);
        await Assert.That(Calc("=AVERAGEIF(A1:A8,\">=5\",B1:B8)", cells)).IsEqualTo(1.0);
        await Assert.That(Calc("=SUMIFS(B1:B8,A1:A8,\">=5\")", cells)).IsEqualTo(1.0);
        await Assert.That(Calc("=COUNTIF(A1:A8,C1)", [.. cells, ("C1", "5")])).IsEqualTo(5.0);
        await Assert.That(Calc("=COUNTIF(A1:A8,C1)", [.. cells, ("C1", 5)])).IsEqualTo(5.0);
    }

    private static (string Id, object Value)[] CriteriaFixture() =>
        [
            ("A1", 5),
            ("A2", "5"),
            ("A3", " 5"),
            ("A4", "$5"),
            ("A5", "5%"),
            ("A6", "(5)"),
            ("A7", "1,000"),
            ("A8", "5 "),
            ("B1", 1),
            ("B2", 2),
            ("B3", 4),
            ("B4", 8),
            ("B5", 16),
            ("B6", 32),
            ("B7", 64),
            ("B8", 128),
        ];
}
