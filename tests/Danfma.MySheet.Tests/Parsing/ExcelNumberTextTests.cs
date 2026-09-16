using Danfma.MySheet.Expressions;
using Danfma.MySheet.Parsing;

namespace Danfma.MySheet.Tests.Parsing;

public class ExcelNumberTextTests
{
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
    [Arguments("5$", null)]
    [Arguments("\t5\t", null)]
    [Arguments("1,2,3", null)]
    [Arguments("1,00,000", null)]
    [Arguments("5,", null)]
    [Arguments("1,0", null)]
    [Arguments("0,00", null)]
    [Arguments("5%", 0.05)]
    [Arguments("5 %", 0.05)]
    [Arguments("-5%", -0.05)]
    [Arguments("1e2%", 1.0)]
    [Arguments("€5", 5.0)]
    [Arguments("5€", 5.0)]
    [Arguments("-€5", -5.0)]
    [Arguments("(€5)", -5.0)]
    [Arguments("(5", -5.0)]
    public async Task ArithmeticTextCoercion_MatchesMeasuredExcelGrammar(
        string text,
        double? expected
    )
    {
        // Aspose.Cells 26.7.0 PLAIN/CSE agree for every row. Before this parser: trailing currency,
        // malformed grouping and tabs produced numbers; percent/euro/unclosed accounting did not.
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
}
