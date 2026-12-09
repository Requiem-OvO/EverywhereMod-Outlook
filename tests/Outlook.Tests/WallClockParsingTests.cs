using NUnit.Framework;
using Outlook.Tools;

namespace Outlook.Tests;

/// <summary>
/// Locks down how a tool argument naming a time is turned into a wall-clock reading.
/// </summary>
/// <remarks>
/// Every case here is one that used to be mishandled: the offset was detected from the text, so any
/// form the parser accepted but a suffix check did not recognise was treated as a bare wall clock and
/// stored in the wrong zone, which moved an event by whole hours.
/// </remarks>
[TestFixture]
public sealed class WallClockParsingTests
{
    private static readonly TimeZoneInfo China = TimeZoneInfo.FindSystemTimeZoneById("China Standard Time");
    private static readonly TimeZoneInfo Eastern = TimeZoneInfo.FindSystemTimeZoneById("Eastern Standard Time");

    /// <summary>
    /// The same instant written in different ways must land on the same wall clock.
    /// </summary>
    [TestCase("2027-04-05T09:00:00+08", "09:00")]
    [TestCase("2027-04-05T09:00:00+08:00", "09:00")]
    [TestCase("2027-04-05T09:00:00+0800", "09:00")]
    [TestCase("2027-04-05T09:00:00+8", "09:00")]
    [TestCase("2027-04-05T01:00:00Z", "09:00")]
    [TestCase("2027-04-05T01:00:00Z ", "09:00")]
    [TestCase(" 2027-04-05T01:00:00Z", "09:00")]
    [TestCase("2027-04-05T09:00:00", "09:00")]
    public void OffsetsMeaningTheSameInstant_AgreeInChina(string input, string expected)
    {
        var wall = ToolFormatting.TryParseWallClock(input, China, "start");

        Assert.That(wall, Is.Not.Null, $"'{input}' was rejected");
        Assert.That(wall!.Value.ToString("HH:mm"), Is.EqualTo(expected), $"'{input}' landed on the wrong hour");
    }

    /// <summary>
    /// A value carrying an offset is an instant, so the target zone decides which hour it reads as.
    /// </summary>
    [TestCase("2027-04-05T09:00:00Z", "17:00")]
    [TestCase("2027-04-05T09:00:00Z ", "17:00")]
    [TestCase("2027-04-05T09:00:00+08", "09:00")]
    [TestCase("2027-04-05T09:00:00+08:00", "09:00")]
    [TestCase("2027-04-05T01:00:00-04:00", "13:00")]
    public void Offset_IsShiftedIntoTheTargetZone(string input, string expected)
    {
        var wall = ToolFormatting.TryParseWallClock(input, China, "start");

        Assert.That(wall!.Value.ToString("HH:mm"), Is.EqualTo(expected));
    }

    /// <summary>
    /// A value without an offset already is a wall clock, so it must never be shifted.
    /// </summary>
    [Test]
    public void BareWallClock_IsNeverShifted()
    {
        var utc = ToolFormatting.TryParseWallClock("2027-04-05T09:00:00", TimeZoneInfo.Utc, "start");
        var china = ToolFormatting.TryParseWallClock("2027-04-05T09:00:00", China, "start");

        Assert.That(utc!.Value.ToString("HH:mm"), Is.EqualTo("09:00"));
        Assert.That(china!.Value.ToString("HH:mm"), Is.EqualTo("09:00"));
    }

    /// <summary>
    /// Daylight saving has to be applied for the date being written, not for today.
    /// </summary>
    [Test]
    public void DaylightSaving_IsResolvedFromTheTargetDate()
    {
        // The same 09:00 wall clock in New York is 21:00 in China during DST and 22:00 outside it, so
        // a 09:00Z instant must read as 05:00 locally in July (EDT) and 04:00 in November (EST).
        var summer = ToolFormatting.TryParseWallClock("2027-07-15T09:00:00Z", Eastern, "start");
        var winter = ToolFormatting.TryParseWallClock("2027-11-07T09:00:00Z", Eastern, "start");

        Assert.That(summer!.Value.ToString("HH:mm"), Is.EqualTo("05:00"), "July should be EDT (UTC-4)");
        Assert.That(winter!.Value.ToString("HH:mm"), Is.EqualTo("04:00"), "November should be EST (UTC-5)");
    }

    /// <summary>
    /// A bare wall clock means the same local hour whatever the season, even though the instant differs.
    /// </summary>
    [Test]
    public void BareWallClock_KeepsTheLocalHourAcrossDaylightSaving()
    {
        var summer = ToolFormatting.TryParseWallClock("2027-07-15T09:00:00", Eastern, "start");
        var winter = ToolFormatting.TryParseWallClock("2027-11-07T09:00:00", Eastern, "start");

        Assert.That(summer!.Value.ToString("HH:mm"), Is.EqualTo("09:00"));
        Assert.That(winter!.Value.ToString("HH:mm"), Is.EqualTo("09:00"));

        // Same local hour, but an hour apart once anchored to the zone: that is what DST means.
        Assert.That(ToolFormatting.TryToInstant("2027-07-15T09:00:00", Eastern.Id, out var s), Is.True);
        Assert.That(ToolFormatting.TryToInstant("2027-11-07T09:00:00", Eastern.Id, out var w), Is.True);

        // July 09:00 EDT is 13:00Z, November 09:00 EST is 14:00Z.
        Assert.That(s.UtcDateTime.ToString("HH:mm"), Is.EqualTo("13:00"));
        Assert.That(w.UtcDateTime.ToString("HH:mm"), Is.EqualTo("14:00"));
    }

    /// <summary>
    /// An offset that names an instant must survive a round trip through a different zone unchanged.
    /// </summary>
    [Test]
    public void ConvertingToAnotherZone_KeepsTheInstant()
    {
        var chinaWall = ToolFormatting.TryParseWallClock("2027-04-05T09:00:00+08", China, "start");
        var easternWall = ToolFormatting.TryParseWallClock("2027-04-05T09:00:00+08", Eastern, "start");

        Assert.That(ToolFormatting.TryToInstant(chinaWall!.Value.ToString("yyyy-MM-ddTHH:mm:ss"), China.Id, out var a), Is.True);
        Assert.That(ToolFormatting.TryToInstant(easternWall!.Value.ToString("yyyy-MM-ddTHH:mm:ss"), Eastern.Id, out var b), Is.True);

        Assert.That(b, Is.EqualTo(a), "the instant changed when only the rendering zone changed");
    }

    /// <summary>
    /// Unparseable input must be reported, not silently turned into a different time.
    /// </summary>
    [TestCase("not-a-date")]
    [TestCase("")]
    [TestCase("2027-13-45T99:99:99Z")]
    public void UnparseableValue_IsRejected(string input)
    {
        Assert.That(ToolFormatting.TryParseWallClock(input, China, "start"), Is.Null);
    }
}