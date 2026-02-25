using Surfer.Helpers;
using Xunit;

namespace Surfer.Tests;

public class TimeFormatHelperTests
{
    [Theory]
    [InlineData("0:30", 30)]
    [InlineData("00:30", 30)]
    [InlineData("00:30.000", 30)]
    [InlineData("1:00", 60)]
    [InlineData("1:30.5", 90.5)]
    [InlineData("2:15.250", 135.25)]
    [InlineData("0:0", 0)]
    [InlineData("00:00.000", 0)]
    public void TryParseTimeToSeconds_ValidMMSS_Parses(string input, double expectedSeconds)
    {
        var result = TimeFormatHelper.TryParseTimeToSeconds(input, out var seconds);
        Assert.True(result);
        Assert.Equal(expectedSeconds, seconds, 3);
    }

    [Theory]
    [InlineData("1:0:30", 3630)]  // 1h 0m 30s
    [InlineData("0:1:30", 90)]    // 0h 1m 30s
    [InlineData("1:30:45.5", 5445.5)]
    public void TryParseTimeToSeconds_ValidHHMMSS_Parses(string input, double expectedSeconds)
    {
        var result = TimeFormatHelper.TryParseTimeToSeconds(input, out var seconds);
        Assert.True(result);
        Assert.Equal(expectedSeconds, seconds, 3);
    }

    [Theory]
    [InlineData((string?)null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("abc")]
    [InlineData("30")]       // no colon
    [InlineData(":30")]
    [InlineData("30:")]
    [InlineData("x:30")]
    [InlineData("0:x")]
    public void TryParseTimeToSeconds_Invalid_ReturnsFalse(string? input)
    {
        var result = TimeFormatHelper.TryParseTimeToSeconds(input, out var seconds);
        Assert.False(result);
        Assert.Equal(0, seconds);
    }

    [Theory]
    [InlineData(0, "00:00.000")]
    [InlineData(30, "00:30.000")]
    [InlineData(60, "01:00.000")]
    [InlineData(90.5, "01:30.500")]
    [InlineData(135.25, "02:15.250")]
    public void FormatSecondsToTime_FormatsCorrectly(double seconds, string expected)
    {
        var result = TimeFormatHelper.FormatSecondsToTime(seconds);
        Assert.Equal(expected, result);
    }

    [Fact]
    public void RoundTrip_ParseThenFormat_PreservesSeconds()
    {
        var input = "01:30.500";
        Assert.True(TimeFormatHelper.TryParseTimeToSeconds(input, out var sec));
        var formatted = TimeFormatHelper.FormatSecondsToTime(sec);
        Assert.Equal(input, formatted);
    }
}
