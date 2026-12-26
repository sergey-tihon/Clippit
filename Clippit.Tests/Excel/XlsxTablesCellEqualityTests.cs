using Clippit.Excel;

namespace Clippit.Tests.Excel;

public class XlsxTablesCellEqualityTests
{
    [Test]
    [Arguments("a", "a", true)]
    [Arguments("a", "b", false)]
    [Arguments(null, null, true)]
    [Arguments(null, "a", false)]
    public async Task XT010_TableCell_ComparesByValue(string? leftValue, string? rightValue, bool expected)
    {
        var left = new TableCell(leftValue);
        var right = new TableCell(rightValue);

        await Assert.That(left == right).IsEqualTo(expected);
        await Assert.That(left != right).IsEqualTo(!expected);
        await Assert.That(left.Equals((object)right)).IsEqualTo(expected);
        await Assert.That(((IEquatable<TableCell>)left).Equals(right)).IsEqualTo(expected);
        if (expected)
        {
            await Assert.That(left.GetHashCode()).IsEqualTo(right.GetHashCode());
        }
    }

    [Test]
    public async Task XT011_TableCell_ComparesWithNull()
    {
        var cell = new TableCell("a");
        TableCell? missing = null;

        await Assert.That(cell == null).IsFalse();
        await Assert.That(cell != null).IsTrue();
        await Assert.That(null != cell).IsTrue();
        await Assert.That(missing == null).IsTrue();
        await Assert.That(missing != null).IsFalse();
        await Assert.That(cell.Equals((object?)null)).IsFalse();
        await Assert.That(cell.Equals((object)"a")).IsFalse();
        await Assert.That(((IEquatable<TableCell>)cell).Equals(null)).IsFalse();
    }
}
