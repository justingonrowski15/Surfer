using Surfer.Services;
using Xunit;

namespace Surfer.Tests;

public class PermissionsServiceTests
{
    [Theory]
    [InlineData("Song", "BasicData", "mam_00_D")]
    [InlineData("Song", "Content", "mam_01_D")]
    [InlineData("Song", "SCS", "mam_02_D")]
    [InlineData("Song", "Production", "mam_03_D")]
    [InlineData("Song", "OnAir", "mam_04_D")]
    [InlineData("Song", "Connection", "mam_05_D")]
    [InlineData("Song", "Provys", "mam_06_D")]
    [InlineData("Song", "Properties", "mam_07_D")]
    [InlineData("Song", "Categories", "mam_08_D")]
    [InlineData("Song", "Trash", "mam_10_D")]
    public void GetMamTabPermissionCode_Song_MapsCorrectly(string soundType, string tabName, string expected)
    {
        var result = PermissionsService.GetMamTabPermissionCode(soundType, tabName);
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("Jingles", "BasicData", "mam_00_S")]
    [InlineData("Jingles", "Content", "mam_01_S")]
    public void GetMamTabPermissionCode_Jingles_MapsCorrectly(string soundType, string tabName, string expected)
    {
        var result = PermissionsService.GetMamTabPermissionCode(soundType, tabName);
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("CLX", "BasicData", "mam_07_C")]
    [InlineData("CLX", "Categories", "mam_08_C")]
    public void GetMamTabPermissionCode_CLX_SpecialMappings(string soundType, string tabName, string expected)
    {
        var result = PermissionsService.GetMamTabPermissionCode(soundType, tabName);
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("CLX", "Content", "mam_01_C")]
    [InlineData("CLX", "SCS", "mam_02_C")]
    public void GetMamTabPermissionCode_CLX_StandardTabs(string soundType, string tabName, string expected)
    {
        var result = PermissionsService.GetMamTabPermissionCode(soundType, tabName);
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("Voice", "BasicData", "mam_00_V")]
    [InlineData("Voice", "Categories", "mam_08_V")]
    public void GetMamTabPermissionCode_Voice_MapsCorrectly(string soundType, string tabName, string expected)
    {
        var result = PermissionsService.GetMamTabPermissionCode(soundType, tabName);
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("Commercials", "BasicData", "mam_00_R")]
    public void GetMamTabPermissionCode_Commercials_MapsCorrectly(string soundType, string tabName, string expected)
    {
        var result = PermissionsService.GetMamTabPermissionCode(soundType, tabName);
        Assert.Equal(expected, result);
    }

    [Theory]
    [InlineData("CLX", "basicdata", "mam_07_C")]
    [InlineData("CLX", "BASICDATA", "mam_07_C")]
    public void GetMamTabPermissionCode_CLXBasicData_TabNameCaseInsensitive(string soundType, string tabName, string expected)
    {
        var result = PermissionsService.GetMamTabPermissionCode(soundType, tabName);
        Assert.Equal(expected, result);
    }

    [Fact]
    public void GetMamTabPermissionCode_UnknownSoundType_DefaultsToD()
    {
        var result = PermissionsService.GetMamTabPermissionCode("Unknown", "BasicData");
        Assert.Equal("mam_00_D", result);
    }

    [Fact]
    public void GetMamTabPermissionCode_UnknownTab_DefaultsTo00()
    {
        var result = PermissionsService.GetMamTabPermissionCode("Song", "UnknownTab");
        Assert.Equal("mam_00_D", result);
    }
}
