```csharp
using System;
using System.Runtime.InteropServices;
using System.Text;

namespace Surfer.Core.LegacyLogic
{
    // BASS 2.3 Visual Basic API, (c) 1999-2007 Ian Luck.
    // Please report bugs/suggestions/etc... to bass@un4seen.com
    // See the BASS.CHM file for detailed documentation

    public static class BassWrapper
    {
        private const string BassDll = "bass.dll";

        public const int BASSVERSION = 0x203;
        public const int BASSTRUE = 1;
        public const int BASSFALSE = 0;

        // Error codes returned by BASS_ErrorGetCode()
        public const int BASS_OK = 0;
        public const int BASS_ERROR_MEM = 1;
        public const int BASS_ERROR_FILEOPEN = 2;
        public const int BASS_ERROR_DRIVER = 3;
        public const int BASS_ERROR_BUFLOST = 4;
        public const int BASS_ERROR_HANDLE = 5;
        public const int BASS_ERROR_FORMAT = 6;
        public const int BASS_ERROR_POSITION = 7;
        public const int BASS_ERROR_INIT = 8;
        public const int BASS_ERROR_START = 9;
        public const int BASS_ERROR_ALREADY = 14;
        public const int BASS_ERROR_NOPAUSE = 16;
        public const int BASS_ERROR_NOCHAN = 18;
        public const int BASS_ERROR_ILLTYPE = 19;
        public const int BASS_ERROR_ILLPARAM = 20;
        public const int BASS_ERROR_NO3D = 21;
        public const int BASS_ERROR_NOEAX = 22;
        public const int BASS_ERROR_DEVICE = 23;
        public const int BASS_ERROR_NOPLAY = 24;
        public const int BASS_ERROR_FREQ = 25;
        public const int BASS_ERROR_NOTFILE = 27;
        public const int BASS_ERROR_NOHW = 29;
        public const int BASS_ERROR_EMPTY = 31;
        public const int BASS_ERROR_NONET = 32;
        public const int BASS_ERROR_CREATE = 33;
        public const int BASS_ERROR_NOFX = 34;
        public const int BASS_ERROR_PLAYING = 35;
        public const int BASS_ERROR_NOTAVAIL = 37;
        public const int BASS_ERROR_DECODE = 38;
        public const int BASS_ERROR_DX = 39;
        public const int BASS_ERROR_TIMEOUT = 40;
        public const int BASS_ERROR_FILEFORM = 41;
        public const int BASS_ERROR_SPEAKER = 42;
        public const int BASS_ERROR_VERSION = 43;
        public const int BASS_ERROR_CODEC = 44;
        public const int BASS_ERROR_UNKNOWN = -1;

        // Initialization flags
        public const int BASS_DEVICE_8BITS = 1;
        public const int BASS_DEVICE_MONO = 2;
        public const int BASS_DEVICE_3D = 4;
        public const int BASS_DEVICE_LATENCY = 256;
        public const int BASS_DEVICE_SPEAKERS = 2048;
        public const int BASS_DEVICE_NOSPEAKER = 4096;

        // BASS_INFO flags (from DSOUND.H)
        public const int DSCAPS_CONTINUOUSRATE = 16;
        public const int DSCAPS_EMULDRIVER = 32;
        public const int DSCAPS_CERTIFIED = 64;
        public const int DSCAPS_SECONDARYMONO = 256;
        public const int DSCAPS_SECONDARYSTEREO = 512;
        public const int DSCAPS_SECONDARY8BIT = 1024;
        public const int DSCAPS_SECONDARY16BIT = 2048;

        // BASS_RECORDINFO flags (from DSOUND.H)
        public const int DSCCAPS_EMULDRIVER = DSCAPS_EMULDRIVER;
        public const int DSCCAPS_CERTIFIED = DSCAPS_CERTIFIED;

        // defines for formats field of BASS_RECORDINFO (from MMSYSTEM.H)
        public const int WAVE_FORMAT_1M08 = 0x1;
        public const int WAVE_FORMAT_1S08 = 0x2;
        public const int WAVE_FORMAT_1M16 = 0x4;
        public const int WAVE_FORMAT_1S16 = 0x8;
        public const int WAVE_FORMAT_2M08 = 0x10;
        public const int WAVE_FORMAT_2S08 = 0x20;
        public const int WAVE_FORMAT_2M16 = 0x40;
        public const int WAVE_FORMAT_2S16 = 0x80;
        public const int WAVE_FORMAT_4M08 = 0x100;
        public const int WAVE_FORMAT_4S08 = 0x200;
        public const int WAVE_FORMAT_4M16 = 0x400;
        public const int WAVE_FORMAT_4S16 = 0x800;

        // Sample info flags
        public const int BASS_SAMPLE_8BITS = 1;
        public const int BASS_SAMPLE_FLOAT = 256;
        public const int BASS_SAMPLE_MONO = 2;
        public const int BASS_SAMPLE_LOOP = 4;
        public const int BASS_SAMPLE_3D = 8;
        public const int BASS_SAMPLE_SOFTWARE = 16;
        public const int BASS_SAMPLE_MUTEMAX = 32;
        public const int BASS_SAMPLE_VAM = 64;
        public const int BASS_SAMPLE_FX = 128;
        public const int BASS_SAMPLE_OVER_VOL = 0x10000;
        public const int BASS_SAMPLE_OVER_POS = 0x20000;
        public const int BASS_SAMPLE_OVER_DIST = 0x30000;

        public const int BASS_STREAM_PRESCAN = 0x20000;
        public const int BASS_MP3_SETPOS = BASS_STREAM_PRESCAN;
        public const int BASS_STREAM_AUTOFREE = 0x40000;
        public const int BASS_STREAM_RESTRATE = 0x80000;
        public const int BASS_STREAM_BLOCK = 0x100000;
        public const int BASS_STREAM_DECODE = 0x200000;
        public const int BASS_STREAM_STATUS = 0x800000;

        public const int BASS_MUSIC_FLOAT = BASS_SAMPLE_FLOAT;
        public const int BASS_MUSIC_MONO = BASS_SAMPLE_MONO;
        public const int BASS_MUSIC_LOOP = BASS_SAMPLE_LOOP;
        public const int BASS_MUSIC_3D = BASS_SAMPLE_3D;
        public const int BASS_MUSIC_FX = BASS_SAMPLE_FX;
        public const int BASS_MUSIC_AUTOFREE = BASS_STREAM_AUTOFREE;
        public const int BASS_MUSIC_DECODE = BASS_STREAM_DECODE;
        public const int BASS_MUSIC_PRESCAN = BASS_STREAM_PRESCAN;
        public const int BASS_MUSIC_CALCLEN = BASS_MUSIC_PRESCAN;
        public const int BASS_MUSIC_RAMP = 0x200;
        public const int BASS_MUSIC_RAMPS = 0x400;
        public const int BASS_MUSIC_SURROUND = 0x800;
        public const int BASS_MUSIC_SURROUND2 = 0x1000;
        public const int BASS_MUSIC_FT2MOD = 0x2000;
        public const int BASS_MUSIC_PT1MOD = 0x4000;
        public const int BASS_MUSIC_NONINTER = 0x10000;
        public const int BASS_MUSIC_POSRESET = 32768;
        public const int BASS_MUSIC_POSRESETEX = 0x400000;
        public const int BASS_MUSIC_STOPBACK = 0x80000;
        public const int BASS_MUSIC_NOSAMPLE = 0x100000;

        // Speaker assignment flags
        public const int BASS_SPEAKER_FRONT = 0x1000000;
        public const int BASS_SPEAKER_REAR = 0x2000000;
        public const int BASS_SPEAKER_CENLFE = 0x3000000;
        public const int BASS_SPEAKER_REAR2 = 0x4000000;
        public const int BASS_SPEAKER_LEFT = 0x10000000;
        public const int BASS_SPEAKER_RIGHT = 0x20000000;
        public const int BASS_SPEAKER_FRONTLEFT = BASS_SPEAKER_FRONT | BASS_SPEAKER_LEFT;
        public const int BASS_SPEAKER_FRONTRIGHT = BASS_SPEAKER_FRONT | BASS_SPEAKER_RIGHT;
        public const int BASS_SPEAKER_REARLEFT = BASS_SPEAKER_REAR | BASS_SPEAKER_LEFT;
        public const int BASS_SPEAKER_REARRIGHT = BASS_SPEAKER_REAR | BASS_SPEAKER_RIGHT;
        public const int BASS_SPEAKER_CENTER = BASS_SPEAKER_CENLFE | BASS_SPEAKER_LEFT;
        public const int BASS_SPEAKER_LFE = BASS_SPEAKER_CENLFE | BASS_SPEAKER_RIGHT;
        public const int BASS_SPEAKER_REAR2LEFT = BASS_SPEAKER_REAR2 | BASS_SPEAKER_LEFT;
        public const int BASS_SPEAKER_REAR2RIGHT = BASS_SPEAKER_REAR2 | BASS_SPEAKER_RIGHT;

        public const int BASS_UNICODE = unchecked((int)0x80000000);
        public const int BASS_RECORD_PAUSE = 32768;

        // BASS_ChannelGetTags types : what's returned
        public const int BASS_TAG_ID3 = 0;
        public const int BASS_TAG_ID3V2 = 1;
        public const int BASS_TAG_OGG = 2;
        public const int BASS_TAG_HTTP = 3;
        public const int BASS_TAG_ICY = 4;
        public const int BASS_TAG_META = 5;
        public const int BASS_TAG_VENDOR = 9;
        public const int BASS_TAG_LYRICS3 = 10;
        public const int BASS_TAG_RIFF_INFO = 0x100;
        public const int BASS_TAG_MUSIC_NAME = 0x10000;
        public const int BASS_TAG_MUSIC_MESSAGE = 0x10001;
        public const int BASS_TAG_MUSIC_INST = 0x10100;
        public const int BASS_TAG_MUSIC_SAMPLE = 0x10300;

        // 3D channel modes
        public const int BASS_3DMODE_NORMAL = 0;
        public const int BASS_3DMODE_RELATIVE = 1;
        public const int BASS_3DMODE_OFF = 2;

        // EAX environments, use with BASS_SetEAXParameters
        public const int EAX_ENVIRONMENT_GENERIC = 0;
        public const int EAX_ENVIRONMENT_PADDEDCELL = 1;
        public const int EAX_ENVIRONMENT_ROOM = 2;
        public const int EAX_ENVIRONMENT_BATHROOM = 3;
        public const int EAX_ENVIRONMENT_LIVINGROOM = 4;
        public const int EAX_ENVIRONMENT_STONEROOM = 5;
        public const int EAX_ENVIRONMENT_AUDITORIUM = 6;
        public const int EAX_ENVIRONMENT_CONCERTHALL = 7;
        public const int EAX_ENVIRONMENT_CAVE = 8;
        public const int EAX_ENVIRONMENT_ARENA = 9;
        public const int EAX_ENVIRONMENT_HANGAR = 10;
        public const int EAX_ENVIRONMENT_CARPETEDHALLWAY = 11;
        public const int EAX_ENVIRONMENT_HALLWAY = 12;
        public const int EAX_ENVIRONMENT_STONECORRIDOR = 13;
        public const int EAX_ENVIRONMENT_ALLEY = 14;
        public const int EAX_ENVIRONMENT_FOREST = 15;
        public const int EAX_ENVIRONMENT_CITY = 16;
        public const int EAX_ENVIRONMENT_MOUNTAINS = 17;
        public const int EAX_ENVIRONMENT_QUARRY = 18;
        public const int EAX_ENVIRONMENT_PLAIN = 19;
        public const int EAX_ENVIRONMENT_PARKINGLOT = 20;
        public const int EAX_ENVIRONMENT_SEWERPIPE = 21;
        public const int EAX_ENVIRONMENT_UNDERWATER = 22;
        public const int EAX_ENVIRONMENT_DRUGGED = 23;
        public const int EAX_ENVIRONMENT_DIZZY = 24;
        public const int EAX_ENVIRONMENT_PSYCHOTIC = 25;
        public const int EAX_ENVIRONMENT_COUNT = 26;

        // Sync types
        public const int BASS_SYNC_POS = 0;
        public const int BASS_SYNC_END = 2;
        public const int BASS_SYNC_META = 4;
        public const int BASS_SYNC_SLIDE = 5;
        public const int BASS_SYNC_STALL = 6;
        public const int BASS_SYNC_DOWNLOAD = 7;
        public const int BASS_SYNC_FREE = 8;
        public const int BASS_SYNC_SETPOS = 11;
        public const int BASS_SYNC_MUSICPOS = 10;
        public const int BASS_SYNC_MUSICINST = 1;
        public const int BASS_SYNC_MUSICFX = 3;
        public const int BASS_SYNC_MESSAGE = 0x20000000;
        public const int BASS_SYNC_MIXTIME = 0x40000000;
        public const int BASS_SYNC_ONETIME = unchecked((int)0x80000000);

        // BASS_ChannelIsActive return values
        public const int BASS_ACTIVE_STOPPED = 0;
        public const int BASS_ACTIVE_PLAYING = 1;
        public const int BASS_ACTIVE_STALLED = 2;
        public const int BASS_ACTIVE_PAUSED = 3;

        // BASS_ChannelIsSliding return flags
        public const int BASS_SLIDE_FREQ = 1;
        public const int BASS_SLIDE_VOL = 2;
        public const int BASS_SLIDE_PAN = 4;

        // BASS_ChannelGetData flags
        public const int BASS_DATA_AVAILABLE = 0;
        public const int BASS_DATA_FLOAT = 0x40000000;
        public const int BASS_DATA_FFT512 = unchecked((int)0x80000000);
        public const int BASS_DATA_FFT1024 = unchecked((int)0x80000001);
        public const int BASS_DATA_FFT2048 = unchecked((int)0x80000002);
        public const int BASS_DATA_FFT4096 = unchecked((int)0x80000003);
        public const int BASS_DATA_FFT8192 = unchecked((int)0x80000004);
        public const int BASS_DATA_FFT_INDIVIDUAL
