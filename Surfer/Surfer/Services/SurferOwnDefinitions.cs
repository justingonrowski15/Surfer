using System;

namespace Surfer.Services;

/// <summary>
/// Core-style global definitions for Surfer (mirrors modOwn_Definitions).
/// Used for browser, jingle, buffer, app size, and editor defaults.
/// </summary>
public static class SurferOwnDefinitions
{
    public static string SelScroll = string.Empty;
    public static string SelScrollType = string.Empty;

    public static bool FadeEditorAppLoaded;

    public static bool LoadedFromPlayer;
    public static string LoadedOnlineModeIs = string.Empty; // online, offlineeditor, onlineeditor
    public static string LoadedTopic = string.Empty;

    public static bool DefIsAdminMode;

    public static bool DoCanExit = true;

    public static bool ProgramIsLoaded;
    public static bool PlayerIsLocked;

    public static int DefSearchMode;
    public static int DefSearchInCategory;

    public static int DefPeekShow;
    public static int DefDisableDblClick;
    public static int DefEnableDeleteMustPlay;

    public static int DefSoundBrowserFontSize = 10;

    public static int DefJingleCartFontSize = 10;
    public static int DefSurferJinglesSndCrd;
    public static int DefSurferJinglesPausedMode;

    public static string DefSurferJinglesImportInto = string.Empty;
    public static long DefSurferJinglesImportCategoryJingles;
    public static long DefSurferJinglesImportCategoryVoices;

    public static int DefSoundBuffer = 1000;
    public static int DefSoundBufferTracks = 4;

    public static int DefMainBuffer;
    public static int DefMainUpdate;
    public static int DefSampleSoftware;
    public static long DefSampleRate1;
    public static long DefSampleRate2;
    public static long DefSampleRate3;
    public static long DefSampleRatePFL;

    public static int DefApplicationLeft = 50;
    public static int DefApplicationTop = 50;
    public static int DefApplicationWidth = 1200;
    public static int DefApplicationHeight = 700;

    public static int DefApplicationMaximized;

    // FadeEditor
    public static int DefSlideSize = 20;

    // Duck values
    public static int DefDuckIntVolume;
    public static int DefDuckNextIntVolume;
    public static int DefDuckStart;
    public static int DefDuckEnd;

    public static readonly int[] DefDropInDuckIntVolume = new int[4];
    public static readonly int[] DefDropInDuckNextIntVolume = new int[4];
    public static readonly int[] DefDropInDuckStart = new int[4];
    public static readonly int[] DefDropInDuckEnd = new int[4];

    public static int DefVisibleTracks = 4;
    public static int DefVisibleDropIn = 4;
    public static long DefFirstTrackLeft;

    public static int DefPlayerIsWide;

    public static int DefDebugmode;

    public static int DefCompactJinglesEnabled;
    public static int DefCompactSongsEnabled;
    public static readonly long[] DefCompactJingleGroup = new long[5];
    public static readonly long[] DefCompactSongGroup = new long[5];

    public static string DefCompactJingleCommand = string.Empty;
}
