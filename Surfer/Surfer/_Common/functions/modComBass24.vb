'Option Strict Off
'Option Explicit On
'Module modBass24
'    'BASS 2.4 Visual Basic API, copyright (c) 1999-2008 Ian Luck.

'    'See the BASS.CHM file for more detailed documentation

'    'NOTE: VB does not support 64-bit integers, so VB users only have access
'    '      to the low 32-bits of 64-bit return values. 64-bit parameters can
'    '      be specified though, using the "64" version of the function.

'    'NOTE: Use "StrPtr(filename)" to pass a filename to the BASS_MusicLoad,
'    '      BASS_SampleLoad and BASS_StreamCreateFile functions.

'    'NOTE: Use the VBStrFromAnsiPtr function to convert "char *" to VB "String".

'    Public Const BASSVERSION As Integer = &H204 'API version

'    Public Const BASSTRUE As Integer = 1 'Use this instead of VB Booleans
'    Public Const BASSFALSE As Integer = 0 'Use this instead of VB Booleans

'    ' Error codes returned by BASS_ErrorGetCode
'    Public Const BASS_OK As Short = 0 'all is OK
'    Public Const BASS_ERROR_MEM As Short = 1 'memory error
'    Public Const BASS_ERROR_FILEOPEN As Short = 2 'can't open the file
'    Public Const BASS_ERROR_DRIVER As Short = 3 'can't find a free sound driver
'    Public Const BASS_ERROR_BUFLOST As Short = 4 'the sample buffer was lost
'    Public Const BASS_ERROR_HANDLE As Short = 5 'invalid handle
'    Public Const BASS_ERROR_FORMAT As Short = 6 'unsupported sample format
'    Public Const BASS_ERROR_POSITION As Short = 7 'invalid position
'    Public Const BASS_ERROR_INIT As Short = 8 'BASS_Init has not been successfully called
'    Public Const BASS_ERROR_START As Short = 9 'BASS_Start has not been successfully called
'    Public Const BASS_ERROR_ALREADY As Short = 14 'already initialized/paused/whatever
'    Public Const BASS_ERROR_NOCHAN As Short = 18 'can't get a free channel
'    Public Const BASS_ERROR_ILLTYPE As Short = 19 'an illegal type was specified
'    Public Const BASS_ERROR_ILLPARAM As Short = 20 'an illegal parameter was specified
'    Public Const BASS_ERROR_NO3D As Short = 21 'no 3D support
'    Public Const BASS_ERROR_NOEAX As Short = 22 'no EAX support
'    Public Const BASS_ERROR_DEVICE As Short = 23 'illegal device number
'    Public Const BASS_ERROR_NOPLAY As Short = 24 'not playing
'    Public Const BASS_ERROR_FREQ As Short = 25 'illegal sample rate
'    Public Const BASS_ERROR_NOTFILE As Short = 27 'the stream is not a file stream
'    Public Const BASS_ERROR_NOHW As Short = 29 'no hardware voices available
'    Public Const BASS_ERROR_EMPTY As Short = 31 'the MOD music has no sequence data
'    Public Const BASS_ERROR_NONET As Short = 32 'no internet connection could be opened
'    Public Const BASS_ERROR_CREATE As Short = 33 'couldn't create the file
'    Public Const BASS_ERROR_NOFX As Short = 34 'effects are not available
'    Public Const BASS_ERROR_NOTAVAIL As Short = 37 'requested data is not available
'    Public Const BASS_ERROR_DECODE As Short = 38 'the channel is a "decoding channel"
'    Public Const BASS_ERROR_DX As Short = 39 'a sufficient DirectX version is not installed
'    Public Const BASS_ERROR_TIMEOUT As Short = 40 'connection timedout
'    Public Const BASS_ERROR_FILEFORM As Short = 41 'unsupported file format
'    Public Const BASS_ERROR_SPEAKER As Short = 42 'unavailable speaker
'    Public Const BASS_ERROR_VERSION As Short = 43 'invalid BASS version (used by add-ons)
'    Public Const BASS_ERROR_CODEC As Short = 44 'codec is not available/supported
'    Public Const BASS_ERROR_ENDED As Short = 45 'the channel/file has ended
'    Public Const BASS_ERROR_UNKNOWN As Short = -1 'some other mystery problem

'    ' BASS_SetConfig options
'    Public Const BASS_CONFIG_BUFFER As Short = 0
'    Public Const BASS_CONFIG_UPDATEPERIOD As Short = 1
'    Public Const BASS_CONFIG_GVOL_SAMPLE As Short = 4
'    Public Const BASS_CONFIG_GVOL_STREAM As Short = 5
'    Public Const BASS_CONFIG_GVOL_MUSIC As Short = 6
'    Public Const BASS_CONFIG_CURVE_VOL As Short = 7
'    Public Const BASS_CONFIG_CURVE_PAN As Short = 8
'    Public Const BASS_CONFIG_FLOATDSP As Short = 9
'    Public Const BASS_CONFIG_3DALGORITHM As Short = 10
'    Public Const BASS_CONFIG_NET_TIMEOUT As Short = 11
'    Public Const BASS_CONFIG_NET_BUFFER As Short = 12
'    Public Const BASS_CONFIG_PAUSE_NOPLAY As Short = 13
'    Public Const BASS_CONFIG_NET_PREBUF As Short = 15
'    Public Const BASS_CONFIG_NET_PASSIVE As Short = 18
'    Public Const BASS_CONFIG_REC_BUFFER As Short = 19
'    Public Const BASS_CONFIG_NET_PLAYLIST As Short = 21
'    Public Const BASS_CONFIG_MUSIC_VIRTUAL As Short = 22
'    Public Const BASS_CONFIG_VERIFY As Short = 23

'    ' BASS_SetConfigPtr options
'    Public Const BASS_CONFIG_NET_AGENT As Short = 16
'    Public Const BASS_CONFIG_NET_PROXY As Short = 17

'    ' Initialization flags
'    Public Const BASS_DEVICE_8BITS As Short = 1 'use 8 bit resolution, else 16 bit
'    Public Const BASS_DEVICE_MONO As Short = 2 'use mono, else stereo
'    Public Const BASS_DEVICE_3D As Short = 4 'enable 3D functionality
'    Public Const BASS_DEVICE_LATENCY As Short = 256 'calculate device latency (BASS_INFO struct)
'    Public Const BASS_DEVICE_CPSPEAKERS As Short = 1024 'detect speakers via Windows control panel
'    Public Const BASS_DEVICE_SPEAKERS As Short = 2048 'force enabling of speaker assignment
'    Public Const BASS_DEVICE_NOSPEAKER As Short = 4096 'ignore speaker arrangement

'    ' DirectSound interfaces (for use with BASS_GetDSoundObject)
'    Public Const BASS_OBJECT_DS As Short = 1 ' DirectSound
'    Public Const BASS_OBJECT_DS3DL As Short = 2 'IDirectSound3DListener

'    ' Device info structure
'    Structure BASS_DEVICEINFO
'        Dim name As Integer ' description
'        Dim driver As Integer ' driver
'        Dim flags As Integer
'    End Structure

'    ' BASS_DEVICEINFO flags
'    Public Const BASS_DEVICE_ENABLED As Short = 1
'    Public Const BASS_DEVICE_DEFAULT As Short = 2
'    Public Const BASS_DEVICE_INIT As Short = 4

'    Structure BASS_INFO
'        Dim flags As Integer ' device capabilities (DSCAPS_xxx flags)
'        Dim hwsize As Integer ' size of total device hardware memory
'        Dim hwfree As Integer ' size of free device hardware memory
'        Dim freesam As Integer ' number of free sample slots in the hardware
'        Dim free3d As Integer ' number of free 3D sample slots in the hardware
'        Dim minrate As Integer ' min sample rate supported by the hardware
'        Dim maxrate As Integer ' max sample rate supported by the hardware
'        Dim eax As Integer ' device supports EAX? (always BASSFALSE if BASS_DEVICE_3D was not used)
'        Dim minbuf As Integer ' recommended minimum buffer length in ms (requires BASS_DEVICE_LATENCY)
'        Dim dsver As Integer ' DirectSound version
'        Dim latency As Integer ' delay (in ms) before start of playback (requires BASS_DEVICE_LATENCY)
'        Dim initflags As Integer ' BASS_Init "flags" parameter
'        Dim speakers As Integer ' number of speakers available
'        Dim freq As Integer ' current output rate (OSX only)
'    End Structure

'    ' BASS_INFO flags (from DSOUND.H)
'    Public Const DSCAPS_CONTINUOUSRATE As Short = 16 ' supports all sample rates between min/maxrate
'    Public Const DSCAPS_EMULDRIVER As Short = 32 ' device does NOT have hardware DirectSound support
'    Public Const DSCAPS_CERTIFIED As Short = 64 ' device driver has been certified by Microsoft
'    Public Const DSCAPS_SECONDARYMONO As Short = 256 ' mono
'    Public Const DSCAPS_SECONDARYSTEREO As Short = 512 ' stereo
'    Public Const DSCAPS_SECONDARY8BIT As Short = 1024 ' 8 bit
'    Public Const DSCAPS_SECONDARY16BIT As Short = 2048 ' 16 bit

'    ' Recording device info structure
'    Structure BASS_RECORDINFO
'        Dim flags As Integer ' device capabilities (DSCCAPS_xxx flags)
'        Dim formats As Integer ' supported standard formats (WAVE_FORMAT_xxx flags)
'        Dim inputs As Integer ' number of inputs
'        Dim singlein As Integer ' BASSTRUE = only 1 input can be set at a time
'        Dim freq As Integer ' current input rate (Vista/OSX only)
'    End Structure

'    ' BASS_RECORDINFO flags (from DSOUND.H)
'    Public Const DSCCAPS_EMULDRIVER As Short = DSCAPS_EMULDRIVER ' device does NOT have hardware DirectSound recording support
'    Public Const DSCCAPS_CERTIFIED As Short = DSCAPS_CERTIFIED ' device driver has been certified by Microsoft

'    ' defines for formats field of BASS_RECORDINFO (from MMSYSTEM.H)
'    Public Const WAVE_FORMAT_1M08 As Integer = &H1 ' 11.025 kHz, Mono,   8-bit
'    Public Const WAVE_FORMAT_1S08 As Integer = &H2 ' 11.025 kHz, Stereo, 8-bit
'    Public Const WAVE_FORMAT_1M16 As Integer = &H4 ' 11.025 kHz, Mono,   16-bit
'    Public Const WAVE_FORMAT_1S16 As Integer = &H8 ' 11.025 kHz, Stereo, 16-bit
'    Public Const WAVE_FORMAT_2M08 As Integer = &H10 ' 22.05  kHz, Mono,   8-bit
'    Public Const WAVE_FORMAT_2S08 As Integer = &H20 ' 22.05  kHz, Stereo, 8-bit
'    Public Const WAVE_FORMAT_2M16 As Integer = &H40 ' 22.05  kHz, Mono,   16-bit
'    Public Const WAVE_FORMAT_2S16 As Integer = &H80 ' 22.05  kHz, Stereo, 16-bit
'    Public Const WAVE_FORMAT_4M08 As Integer = &H100 ' 44.1   kHz, Mono,   8-bit
'    Public Const WAVE_FORMAT_4S08 As Integer = &H200 ' 44.1   kHz, Stereo, 8-bit
'    Public Const WAVE_FORMAT_4M16 As Integer = &H400 ' 44.1   kHz, Mono,   16-bit
'    Public Const WAVE_FORMAT_4S16 As Integer = &H800 ' 44.1   kHz, Stereo, 16-bit

'    ' Sample info structure
'    Structure BASS_SAMPLE
'        Dim freq As Integer ' default playback rate
'        Dim volume As Single ' default volume (0-100)
'        Dim pan As Single ' default pan (-100=left, 0=middle, 100=right)
'        Dim flags As Integer ' BASS_SAMPLE_xxx flags
'        Dim length As Integer ' length (in samples, not bytes)
'        Dim max As Integer ' maximum simultaneous playbacks
'        Dim origres As Integer ' original resolution
'        Dim chans As Integer ' number of channels
'        Dim mingap As Integer ' minimum gap (ms) between creating channels
'        Dim mode3d As Integer ' BASS_3DMODE_xxx mode
'        Dim mindist As Single ' minimum distance
'        Dim MAXDIST As Single ' maximum distance
'        Dim iangle As Integer ' angle of inside projection cone
'        Dim oangle As Integer ' angle of outside projection cone
'        Dim outvol As Single ' delta-volume outside the projection cone
'        Dim vam As Integer ' voice allocation/management flags (BASS_VAM_xxx)
'        Dim priority As Integer ' priority (0=lowest, &Hffffffff=highest)
'    End Structure

'    Public Const BASS_SAMPLE_8BITS As Short = 1 ' 8 bit
'    Public Const BASS_SAMPLE_FLOAT As Short = 256 ' 32-bit floating-point
'    Public Const BASS_SAMPLE_MONO As Short = 2 ' mono
'    Public Const BASS_SAMPLE_LOOP As Short = 4 ' looped
'    Public Const BASS_SAMPLE_3D As Short = 8 ' 3D functionality
'    Public Const BASS_SAMPLE_SOFTWARE As Short = 16 ' not using hardware mixing
'    Public Const BASS_SAMPLE_MUTEMAX As Short = 32 ' mute at max distance (3D only)
'    Public Const BASS_SAMPLE_VAM As Short = 64 ' DX7 voice allocation & management
'    Public Const BASS_SAMPLE_FX As Short = 128 ' old implementation of DX8 effects
'    Public Const BASS_SAMPLE_OVER_VOL As Integer = &H10000 ' override lowest volume
'    Public Const BASS_SAMPLE_OVER_POS As Integer = &H20000 ' override longest playing
'    Public Const BASS_SAMPLE_OVER_DIST As Integer = &H30000 ' override furthest from listener (3D only)

'    Public Const BASS_STREAM_PRESCAN As Integer = &H20000 ' enable pin-point seeking/length (MP3/MP2/MP1)
'    Public Const BASS_MP3_SETPOS As Integer = BASS_STREAM_PRESCAN
'    Public Const BASS_STREAM_AUTOFREE As Integer = &H40000 ' automatically free the stream when it stop/ends
'    Public Const BASS_STREAM_RESTRATE As Integer = &H80000 ' restrict the download rate of internet file streams
'    Public Const BASS_STREAM_BLOCK As Integer = &H100000 ' download/play internet file stream in small blocks
'    Public Const BASS_STREAM_DECODE As Integer = &H200000 ' don't play the stream, only decode (BASS_ChannelGetData)
'    Public Const BASS_STREAM_STATUS As Integer = &H800000 ' give server status info (HTTP/ICY tags) in DOWNLOADPROC

'    Public Const BASS_MUSIC_FLOAT As Short = BASS_SAMPLE_FLOAT
'    Public Const BASS_MUSIC_MONO As Short = BASS_SAMPLE_MONO
'    Public Const BASS_MUSIC_LOOP As Short = BASS_SAMPLE_LOOP
'    Public Const BASS_MUSIC_3D As Short = BASS_SAMPLE_3D
'    Public Const BASS_MUSIC_FX As Short = BASS_SAMPLE_FX
'    Public Const BASS_MUSIC_AUTOFREE As Integer = BASS_STREAM_AUTOFREE
'    Public Const BASS_MUSIC_DECODE As Integer = BASS_STREAM_DECODE
'    Public Const BASS_MUSIC_PRESCAN As Integer = BASS_STREAM_PRESCAN ' calculate playback length
'    Public Const BASS_MUSIC_CALCLEN As Integer = BASS_MUSIC_PRESCAN
'    Public Const BASS_MUSIC_RAMP As Integer = &H200 ' normal ramping
'    Public Const BASS_MUSIC_RAMPS As Integer = &H400 ' sensitive ramping
'    Public Const BASS_MUSIC_SURROUND As Integer = &H800 ' surround sound
'    Public Const BASS_MUSIC_SURROUND2 As Integer = &H1000 ' surround sound (mode 2)
'    Public Const BASS_MUSIC_FT2MOD As Integer = &H2000 ' play .MOD as FastTracker 2 does
'    Public Const BASS_MUSIC_PT1MOD As Integer = &H4000 ' play .MOD as ProTracker 1 does
'    Public Const BASS_MUSIC_NONINTER As Integer = &H10000 ' non-interpolated sample mixing
'    Public Const BASS_MUSIC_SINCINTER As Integer = &H800000 ' sinc interpolated sample mixing
'    Public Const BASS_MUSIC_POSRESET As Integer = 32768 ' stop all notes when moving position
'    Public Const BASS_MUSIC_POSRESETEX As Integer = &H400000 ' stop all notes and reset bmp/etc when moving position
'    Public Const BASS_MUSIC_STOPBACK As Integer = &H80000 ' stop the music on a backwards jump effect
'    Public Const BASS_MUSIC_NOSAMPLE As Integer = &H100000 ' don't load the samples

'    ' Speaker assignment flags
'    Public Const BASS_SPEAKER_FRONT As Integer = &H1000000 ' front speakers
'    Public Const BASS_SPEAKER_REAR As Integer = &H2000000 ' rear/side speakers
'    Public Const BASS_SPEAKER_CENLFE As Integer = &H3000000 ' center & LFE speakers (5.1)
'    Public Const BASS_SPEAKER_REAR2 As Integer = &H4000000 ' rear center speakers (7.1)
'    Public Const BASS_SPEAKER_LEFT As Integer = &H10000000 ' modifier: left
'    Public Const BASS_SPEAKER_RIGHT As Integer = &H20000000 ' modifier: right
'    Public Const BASS_SPEAKER_FRONTLEFT As Boolean = BASS_SPEAKER_FRONT Or BASS_SPEAKER_LEFT
'    Public Const BASS_SPEAKER_FRONTRIGHT As Boolean = BASS_SPEAKER_FRONT Or BASS_SPEAKER_RIGHT
'    Public Const BASS_SPEAKER_REARLEFT As Boolean = BASS_SPEAKER_REAR Or BASS_SPEAKER_LEFT
'    Public Const BASS_SPEAKER_REARRIGHT As Boolean = BASS_SPEAKER_REAR Or BASS_SPEAKER_RIGHT
'    Public Const BASS_SPEAKER_CENTER As Boolean = BASS_SPEAKER_CENLFE Or BASS_SPEAKER_LEFT
'    Public Const BASS_SPEAKER_LFE As Boolean = BASS_SPEAKER_CENLFE Or BASS_SPEAKER_RIGHT
'    Public Const BASS_SPEAKER_REAR2LEFT As Boolean = BASS_SPEAKER_REAR2 Or BASS_SPEAKER_LEFT
'    Public Const BASS_SPEAKER_REAR2RIGHT As Boolean = BASS_SPEAKER_REAR2 Or BASS_SPEAKER_RIGHT

'    Public Const BASS_UNICODE As Integer = &H80000000

'    Public Const BASS_RECORD_PAUSE As Integer = 32768 ' start recording paused

'    ' DX7 voice allocation flags
'    Public Const BASS_VAM_HARDWARE As Short = 1
'    Public Const BASS_VAM_SOFTWARE As Short = 2
'    Public Const BASS_VAM_TERM_TIME As Short = 4
'    Public Const BASS_VAM_TERM_DIST As Short = 8
'    Public Const BASS_VAM_TERM_PRIO As Short = 16

'    ' Channel info structure
'    Structure BASS_CHANNELINFO
'        Dim freq As Integer ' default playback rate
'        Dim chans As Integer ' channels
'        Dim flags As Integer ' BASS_SAMPLE/STREAM/MUSIC/SPEAKER flags
'        'UPGRADE_NOTE: ctype was upgraded to ctype_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
'        Dim ctype_Renamed As Integer ' type of channel
'        Dim origres As Integer ' original resolution
'        Dim plugin As Integer ' plugin
'        Dim sample As Integer ' sample
'        Dim filename As Integer ' filename
'    End Structure

'    ' BASS_CHANNELINFO types
'    Public Const BASS_CTYPE_SAMPLE As Short = 1
'    Public Const BASS_CTYPE_RECORD As Short = 2
'    Public Const BASS_CTYPE_STREAM As Integer = &H10000
'    Public Const BASS_CTYPE_STREAM_OGG As Integer = &H10002
'    Public Const BASS_CTYPE_STREAM_MP1 As Integer = &H10003
'    Public Const BASS_CTYPE_STREAM_MP2 As Integer = &H10004
'    Public Const BASS_CTYPE_STREAM_MP3 As Integer = &H10005
'    Public Const BASS_CTYPE_STREAM_AIFF As Integer = &H10006
'    Public Const BASS_CTYPE_STREAM_WAV As Integer = &H40000 ' WAVE flag, LOWORD=codec
'    Public Const BASS_CTYPE_STREAM_WAV_PCM As Integer = &H50001
'    Public Const BASS_CTYPE_STREAM_WAV_FLOAT As Integer = &H50003
'    Public Const BASS_CTYPE_MUSIC_MOD As Integer = &H20000
'    Public Const BASS_CTYPE_MUSIC_MTM As Integer = &H20001
'    Public Const BASS_CTYPE_MUSIC_S3M As Integer = &H20002
'    Public Const BASS_CTYPE_MUSIC_XM As Integer = &H20003
'    Public Const BASS_CTYPE_MUSIC_IT As Integer = &H20004
'    Public Const BASS_CTYPE_MUSIC_MO3 As Integer = &H100 ' MO3 flag

'    Structure BASS_PLUGINFORM
'        'UPGRADE_NOTE: ctype was upgraded to ctype_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
'        Dim ctype_Renamed As Integer ' channel type
'        Dim name As Integer ' format description
'        Dim exts As Integer ' file extension filter (*.ext1;*.ext2;etc...)
'    End Structure

'    Structure BASS_PLUGININFO
'        Dim version As Integer ' version (same form as BASS_GetVersion)
'        Dim formatc As Integer ' number of formats
'        Dim formats As Integer ' the array of formats
'    End Structure

'    ' 3D vector (for 3D positions/velocities/orientations)
'    Structure BASS_3DVECTOR
'        Dim X As Single ' +=right, -=left
'        Dim Y As Single ' +=up, -=down
'        Dim z As Single ' +=front, -=behind
'    End Structure

'    ' 3D channel modes
'    Public Const BASS_3DMODE_NORMAL As Short = 0 ' normal 3D processing
'    Public Const BASS_3DMODE_RELATIVE As Short = 1 ' position is relative to the listener
'    Public Const BASS_3DMODE_OFF As Short = 2 ' no 3D processing

'    ' software 3D mixing algorithms (used with BASS_CONFIG_3DALGORITHM)
'    Public Const BASS_3DALG_DEFAULT As Short = 0
'    Public Const BASS_3DALG_OFF As Short = 1
'    Public Const BASS_3DALG_FULL As Short = 2
'    Public Const BASS_3DALG_LIGHT As Short = 3

'    ' EAX environments, use with BASS_SetEAXParameters
'    Public Const EAX_ENVIRONMENT_GENERIC As Short = 0
'    Public Const EAX_ENVIRONMENT_PADDEDCELL As Short = 1
'    Public Const EAX_ENVIRONMENT_ROOM As Short = 2
'    Public Const EAX_ENVIRONMENT_BATHROOM As Short = 3
'    Public Const EAX_ENVIRONMENT_LIVINGROOM As Short = 4
'    Public Const EAX_ENVIRONMENT_STONEROOM As Short = 5
'    Public Const EAX_ENVIRONMENT_AUDITORIUM As Short = 6
'    Public Const EAX_ENVIRONMENT_CONCERTHALL As Short = 7
'    Public Const EAX_ENVIRONMENT_CAVE As Short = 8
'    Public Const EAX_ENVIRONMENT_ARENA As Short = 9
'    Public Const EAX_ENVIRONMENT_HANGAR As Short = 10
'    Public Const EAX_ENVIRONMENT_CARPETEDHALLWAY As Short = 11
'    Public Const EAX_ENVIRONMENT_HALLWAY As Short = 12
'    Public Const EAX_ENVIRONMENT_STONECORRIDOR As Short = 13
'    Public Const EAX_ENVIRONMENT_ALLEY As Short = 14
'    Public Const EAX_ENVIRONMENT_FOREST As Short = 15
'    Public Const EAX_ENVIRONMENT_CITY As Short = 16
'    Public Const EAX_ENVIRONMENT_MOUNTAINS As Short = 17
'    Public Const EAX_ENVIRONMENT_QUARRY As Short = 18
'    Public Const EAX_ENVIRONMENT_PLAIN As Short = 19
'    Public Const EAX_ENVIRONMENT_PARKINGLOT As Short = 20
'    Public Const EAX_ENVIRONMENT_SEWERPIPE As Short = 21
'    Public Const EAX_ENVIRONMENT_UNDERWATER As Short = 22
'    Public Const EAX_ENVIRONMENT_DRUGGED As Short = 23
'    Public Const EAX_ENVIRONMENT_DIZZY As Short = 24
'    Public Const EAX_ENVIRONMENT_PSYCHOTIC As Short = 25
'    Public Const EAX_ENVIRONMENT_COUNT As Short = 26 ' total number of environments

'    Public Const BASS_STREAMPROC_END As Integer = &H80000000 ' end of user stream flag

'    ' special STREAMPROCs
'    Public Const STREAMPROC_DUMMY As Short = 0 ' "dummy" stream
'    Public Const STREAMPROC_PUSH As Short = -1 ' push stream

'    ' BASS_StreamCreateFileUser file systems
'    Public Const STREAMFILE_NOBUFFER As Short = 0
'    Public Const STREAMFILE_BUFFER As Short = 1
'    Public Const STREAMFILE_BUFFERPUSH As Short = 2

'    Structure BASS_FILEPROCS
'        Dim close As Integer
'        Dim length As Integer
'        Dim read As Integer
'        'UPGRADE_NOTE: seek was upgraded to seek_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
'        Dim seek_Renamed As Integer
'    End Structure

'    ' BASS_StreamPutFileData options
'    Public Const BASS_FILEDATA_END As Short = 0 ' end & close the file

'    ' BASS_StreamGetFilePosition modes
'    Public Const BASS_FILEPOS_CURRENT As Short = 0
'    Public Const BASS_FILEPOS_DECODE As Short = BASS_FILEPOS_CURRENT
'    Public Const BASS_FILEPOS_DOWNLOAD As Short = 1
'    Public Const BASS_FILEPOS_END As Short = 2
'    Public Const BASS_FILEPOS_START As Short = 3
'    Public Const BASS_FILEPOS_CONNECTED As Short = 4
'    Public Const BASS_FILEPOS_BUFFER As Short = 5

'    ' BASS_ChannelSetSync types
'    Public Const BASS_SYNC_POS As Short = 0
'    Public Const BASS_SYNC_END As Short = 2
'    Public Const BASS_SYNC_META As Short = 4
'    Public Const BASS_SYNC_SLIDE As Short = 5
'    Public Const BASS_SYNC_STALL As Short = 6
'    Public Const BASS_SYNC_DOWNLOAD As Short = 7
'    Public Const BASS_SYNC_FREE As Short = 8
'    Public Const BASS_SYNC_SETPOS As Short = 11
'    Public Const BASS_SYNC_MUSICPOS As Short = 10
'    Public Const BASS_SYNC_MUSICINST As Short = 1
'    Public Const BASS_SYNC_MUSICFX As Short = 3
'    Public Const BASS_SYNC_OGG_CHANGE As Short = 12
'    Public Const BASS_SYNC_MIXTIME As Integer = &H40000000 ' FLAG: sync at mixtime, else at playtime
'    Public Const BASS_SYNC_ONETIME As Integer = &H80000000 ' FLAG: sync only once, else continuously

'    ' BASS_ChannelIsActive return values
'    Public Const BASS_ACTIVE_STOPPED As Short = 0
'    Public Const BASS_ACTIVE_PLAYING As Short = 1
'    Public Const BASS_ACTIVE_STALLED As Short = 2
'    Public Const BASS_ACTIVE_PAUSED As Short = 3

'    ' Channel attributes
'    Public Const BASS_ATTRIB_FREQ As Short = 1
'    Public Const BASS_ATTRIB_VOL As Short = 2
'    Public Const BASS_ATTRIB_PAN As Short = 3
'    Public Const BASS_ATTRIB_EAXMIX As Short = 4
'    Public Const BASS_ATTRIB_MUSIC_AMPLIFY As Integer = &H100
'    Public Const BASS_ATTRIB_MUSIC_PANSEP As Integer = &H101
'    Public Const BASS_ATTRIB_MUSIC_PSCALER As Integer = &H102
'    Public Const BASS_ATTRIB_MUSIC_BPM As Integer = &H103
'    Public Const BASS_ATTRIB_MUSIC_SPEED As Integer = &H104
'    Public Const BASS_ATTRIB_MUSIC_VOL_GLOBAL As Integer = &H105
'    Public Const BASS_ATTRIB_MUSIC_VOL_CHAN As Integer = &H200 ' + channel #
'    Public Const BASS_ATTRIB_MUSIC_VOL_INST As Integer = &H300 ' + instrument #

'    ' BASS_ChannelGetData flags
'    Public Const BASS_DATA_AVAILABLE As Short = 0 ' query how much data is buffered
'    Public Const BASS_DATA_FLOAT As Integer = &H40000000 ' flag: return floating-point sample data
'    Public Const BASS_DATA_FFT256 As Integer = &H80000000 ' 256 sample FFT
'    Public Const BASS_DATA_FFT512 As Integer = &H80000001 ' 512 FFT
'    Public Const BASS_DATA_FFT1024 As Integer = &H80000002 ' 1024 FFT
'    Public Const BASS_DATA_FFT2048 As Integer = &H80000003 ' 2048 FFT
'    Public Const BASS_DATA_FFT4096 As Integer = &H80000004 ' 4096 FFT
'    Public Const BASS_DATA_FFT8192 As Integer = &H80000005 ' 8192 FFT
'    Public Const BASS_DATA_FFT_INDIVIDUAL As Integer = &H10 ' FFT flag: FFT for each channel, else all combined
'    Public Const BASS_DATA_FFT_NOWINDOW As Integer = &H20 ' FFT flag: no Hanning window

'    ' BASS_ChannelGetTags types : what's returned
'    Public Const BASS_TAG_ID3 As Short = 0 'ID3v1 tags : 128 byte block
'    Public Const BASS_TAG_ID3V2 As Short = 1 'ID3v2 tags : variable length block
'    Public Const BASS_TAG_OGG As Short = 2 'OGG comments : series of null-terminated UTF-8 strings
'    Public Const BASS_TAG_HTTP As Short = 3 'HTTP headers : series of null-terminated ANSI strings
'    Public Const BASS_TAG_ICY As Short = 4 'ICY headers : series of null-terminated ANSI strings
'    Public Const BASS_TAG_META As Short = 5 'ICY metadata : ANSI string
'    Public Const BASS_TAG_VENDOR As Short = 9 'OGG encoder : UTF-8 string
'    Public Const BASS_TAG_LYRICS3 As Short = 10 'Lyric3v2 tag : ASCII string
'    Public Const BASS_TAG_RIFF_INFO As Integer = &H100 'RIFF/WAVE tags : series of null-terminated ANSI strings
'    Public Const BASS_TAG_MUSIC_NAME As Integer = &H10000 'MOD music name : ANSI string
'    Public Const BASS_TAG_MUSIC_MESSAGE As Integer = &H10001 'MOD message : ANSI string
'    Public Const BASS_TAG_MUSIC_INST As Integer = &H10100 '+ instrument #, MOD instrument name : ANSI string
'    Public Const BASS_TAG_MUSIC_SAMPLE As Integer = &H10300 '+ sample #, MOD sample name : ANSI string

'    ' BASS_ChannelGetLength/GetPosition/SetPosition modes
'    Public Const BASS_POS_BYTE As Short = 0 ' byte position
'    Public Const BASS_POS_MUSIC_ORDER As Short = 1 ' order.row position, MAKELONG(order,row)

'    ' BASS_RecordSetInput flags
'    Public Const BASS_INPUT_OFF As Integer = &H10000
'    Public Const BASS_INPUT_ON As Integer = &H20000

'    Public Const BASS_INPUT_TYPE_MASK As Integer = &HFF000000
'    Public Const BASS_INPUT_TYPE_UNDEF As Integer = &H0
'    Public Const BASS_INPUT_TYPE_DIGITAL As Integer = &H1000000
'    Public Const BASS_INPUT_TYPE_LINE As Integer = &H2000000
'    Public Const BASS_INPUT_TYPE_MIC As Integer = &H3000000
'    Public Const BASS_INPUT_TYPE_SYNTH As Integer = &H4000000
'    Public Const BASS_INPUT_TYPE_CD As Integer = &H5000000
'    Public Const BASS_INPUT_TYPE_PHONE As Integer = &H6000000
'    Public Const BASS_INPUT_TYPE_SPEAKER As Integer = &H7000000
'    Public Const BASS_INPUT_TYPE_WAVE As Integer = &H8000000
'    Public Const BASS_INPUT_TYPE_AUX As Integer = &H9000000
'    Public Const BASS_INPUT_TYPE_ANALOG As Integer = &HA000000

'    ' DX8 effect types, use with BASS_ChannelSetFX
'    Public Const BASS_FX_DX8_CHORUS As Short = 0
'    Public Const BASS_FX_DX8_COMPRESSOR As Short = 1
'    Public Const BASS_FX_DX8_DISTORTION As Short = 2
'    Public Const BASS_FX_DX8_ECHO As Short = 3
'    Public Const BASS_FX_DX8_FLANGER As Short = 4
'    Public Const BASS_FX_DX8_GARGLE As Short = 5
'    Public Const BASS_FX_DX8_I3DL2REVERB As Short = 6
'    Public Const BASS_FX_DX8_PARAMEQ As Short = 7
'    Public Const BASS_FX_DX8_REVERB As Short = 8

'    Structure BASS_DX8_CHORUS
'        Dim fWetDryMix As Single
'        Dim fDepth As Single
'        Dim fFeedback As Single
'        Dim fFrequency As Single
'        Dim lWaveform As Integer ' 0=triangle, 1=sine
'        Dim fDelay As Single
'        Dim lPhase As Integer ' BASS_DX8_PHASE_xxx
'    End Structure

'    Structure BASS_DX8_COMPRESSOR
'        Dim fGain As Single
'        Dim fAttack As Single
'        Dim fRelease As Single
'        Dim fThreshold As Single
'        Dim fRatio As Single
'        Dim fPredelay As Single
'    End Structure

'    Structure BASS_DX8_DISTORTION
'        Dim fGain As Single
'        Dim fEdge As Single
'        Dim fPostEQCenterFrequency As Single
'        Dim fPostEQBandwidth As Single
'        Dim fPreLowpassCutoff As Single
'    End Structure

'    Structure BASS_DX8_ECHO
'        Dim fWetDryMix As Single
'        Dim fFeedback As Single
'        Dim fLeftDelay As Single
'        Dim fRightDelay As Single
'        Dim lPanDelay As Integer
'    End Structure

'    Structure BASS_DX8_FLANGER
'        Dim fWetDryMix As Single
'        Dim fDepth As Single
'        Dim fFeedback As Single
'        Dim fFrequency As Single
'        Dim lWaveform As Integer ' 0=triangle, 1=sine
'        Dim fDelay As Single
'        Dim lPhase As Integer ' BASS_DX8_PHASE_xxx
'    End Structure

'    Structure BASS_DX8_GARGLE
'        Dim dwRateHz As Integer ' Rate of modulation in hz
'        Dim dwWaveShape As Integer ' 0=triangle, 1=square
'    End Structure

'    Structure BASS_DX8_I3DL2REVERB
'        Dim lRoom As Integer ' [-10000, 0]      default: -1000 mB
'        Dim lRoomHF As Integer ' [-10000, 0]      default: 0 mB
'        Dim flRoomRolloffFactor As Single ' [0.0, 10.0]      default: 0.0
'        Dim flDecayTime As Single ' [0.1, 20.0]      default: 1.49s
'        Dim flDecayHFRatio As Single ' [0.1, 2.0]       default: 0.83
'        Dim lReflections As Integer ' [-10000, 1000]   default: -2602 mB
'        Dim flReflectionsDelay As Single ' [0.0, 0.3]       default: 0.007 s
'        Dim lReverb As Integer ' [-10000, 2000]   default: 200 mB
'        Dim flReverbDelay As Single ' [0.0, 0.1]       default: 0.011 s
'        Dim flDiffusion As Single ' [0.0, 100.0]     default: 100.0 %
'        Dim flDensity As Single ' [0.0, 100.0]     default: 100.0 %
'        Dim flHFReference As Single ' [20.0, 20000.0]  default: 5000.0 Hz
'    End Structure

'    Structure BASS_DX8_PARAMEQ
'        Dim fCenter As Single
'        Dim fBandwidth As Single
'        Dim fGain As Single
'    End Structure

'    Structure BASS_DX8_REVERB
'        Dim fInGain As Single ' [-96.0,0.0]            default: 0.0 dB
'        Dim fReverbMix As Single ' [-96.0,0.0]            default: 0.0 db
'        Dim fReverbTime As Single ' [0.001,3000.0]         default: 1000.0 ms
'        Dim fHighFreqRTRatio As Single ' [0.001,0.999]          default: 0.001
'    End Structure

'    Public Const BASS_DX8_PHASE_NEG_180 As Short = 0
'    Public Const BASS_DX8_PHASE_NEG_90 As Short = 1
'    Public Const BASS_DX8_PHASE_ZERO As Short = 2
'    Public Const BASS_DX8_PHASE_90 As Short = 3
'    Public Const BASS_DX8_PHASE_180 As Short = 4

'    Structure GUID ' used with BASS_Init - use VarPtr(guid) in clsid parameter
'        Dim Data1 As Integer
'        Dim Data2 As Short
'        Dim Data3 As Short
'        <VBFixedArray(7)> Dim Data4() As Byte

'        'UPGRADE_TODO: "Initialize" must be called to initialize instances of this structure. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="B4BFF9E0-8631-45CF-910E-62AB3970F27B"'
'        Public Sub Initialize()
'            ReDim Data4(7)
'        End Sub
'    End Structure


'    Declare Function BASS_SetConfig Lib "bass.dll" (ByVal opt As Integer, ByVal value As Integer) As Integer
'    Declare Function BASS_GetConfig Lib "bass.dll" (ByVal opt As Integer) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_SetConfigPtr Lib "bass.dll" (ByVal opt As Integer, ByVal value As Object) As Integer
'    Declare Function BASS_GetConfigPtr Lib "bass.dll" (ByVal opt As Integer) As Integer
'    Declare Function BASS_GetVersion Lib "bass.dll" () As Integer
'    Declare Function BASS_ErrorGetCode Lib "bass.dll" () As Integer
'    'UPGRADE_WARNING: Structure BASS_DEVICEINFO may require marshalling attributes to be passed as an argument in this Declare statement. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="C429C3A5-5D47-4CD9-8F51-74A1616405DC"'
'    Declare Function BASS_GetDeviceInfo Lib "bass.dll" (ByVal device As Integer, ByRef info As BASS_DEVICEINFO) As Integer
'    Declare Function BASS_Init Lib "bass.dll" (ByVal device As Integer, ByVal freq As Integer, ByVal flags As Integer, ByVal win As Integer, ByVal clsid As Integer) As Integer
'    Declare Function BASS_SetDevice Lib "bass.dll" (ByVal device As Integer) As Integer
'    Declare Function BASS_GetDevice Lib "bass.dll" () As Integer
'    Declare Function BASS_Free Lib "bass.dll" () As Integer
'    'UPGRADE_NOTE: object was upgraded to object_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
'    Declare Function BASS_GetDSoundObject Lib "bass.dll" (ByVal object_Renamed As Integer) As Integer
'    'UPGRADE_WARNING: Structure BASS_INFO may require marshalling attributes to be passed as an argument in this Declare statement. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="C429C3A5-5D47-4CD9-8F51-74A1616405DC"'
'    Declare Function BASS_GetInfo Lib "bass.dll" (ByRef info As BASS_INFO) As Integer
'    Declare Function BASS_Update Lib "bass.dll" (ByVal legnth As Integer) As Integer
'    Declare Function BASS_GetCPU Lib "bass.dll" () As Single
'    Declare Function BASS_Start Lib "bass.dll" () As Integer
'    Declare Function BASS_Stop Lib "bass.dll" () As Integer
'    Declare Function BASS_Pause Lib "bass.dll" () As Integer
'    Declare Function BASS_SetVolume Lib "bass.dll" (ByVal volume As Single) As Integer
'    Declare Function BASS_GetVolume Lib "bass.dll" () As Single

'    Declare Function BASS_PluginLoad Lib "bass.dll" (ByVal filename As String, ByVal flags As Integer) As Integer
'    Declare Function BASS_PluginFree Lib "bass.dll" (ByVal handle As Integer) As Integer
'    Declare Function BASS_PluginGetInfo_ Lib "bass.dll" Alias "BASS_PluginGetInfo" (ByVal handle As Integer) As Integer

'    Declare Function BASS_Set3DFactors Lib "bass.dll" (ByVal distf As Single, ByVal rollf As Single, ByVal doppf As Single) As Integer
'    Declare Function BASS_Get3DFactors Lib "bass.dll" (ByRef distf As Single, ByRef rollf As Single, ByRef doppf As Single) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_Set3DPosition Lib "bass.dll" (ByRef pos As Object, ByRef vel As Object, ByRef front As Object, ByRef top As Object) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_Get3DPosition Lib "bass.dll" (ByRef pos As Object, ByRef vel As Object, ByRef front As Object, ByRef top As Object) As Integer
'    Declare Function BASS_Apply3D Lib "bass.dll" () As Integer
'    Declare Function BASS_SetEAXParameters Lib "bass.dll" (ByVal env As Integer, ByVal vol As Single, ByVal decay As Single, ByVal damp As Single) As Integer
'    Declare Function BASS_GetEAXParameters Lib "bass.dll" (ByRef env As Integer, ByRef vol As Single, ByRef decay As Single, ByRef damp As Single) As Integer

'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_MusicLoad64 Lib "bass.dll" Alias "BASS_MusicLoad" (ByVal mem As Integer, ByVal file As Object, ByVal offset As Integer, ByVal offsethigh As Integer, ByVal length As Integer, ByVal flags As Integer, ByVal freq As Integer) As Integer
'    Declare Function BASS_MusicFree Lib "bass.dll" (ByVal handle As Integer) As Integer

'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_SampleLoad64 Lib "bass.dll" Alias "BASS_SampleLoad" (ByVal mem As Integer, ByVal file As Object, ByVal offset As Integer, ByVal offsethigh As Integer, ByVal length As Integer, ByVal max As Integer, ByVal flags As Integer) As Integer
'    Declare Function BASS_SampleCreate Lib "bass.dll" (ByVal length As Integer, ByVal freq As Integer, ByVal chans As Integer, ByVal max As Integer, ByVal flags As Integer) As Integer
'    Declare Function BASS_SampleFree Lib "bass.dll" (ByVal handle As Integer) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_SampleSetData Lib "bass.dll" (ByVal handle As Integer, ByRef buffer As Object) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_SampleGetData Lib "bass.dll" (ByVal handle As Integer, ByRef buffer As Object) As Integer
'    'UPGRADE_WARNING: Structure BASS_SAMPLE may require marshalling attributes to be passed as an argument in this Declare statement. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="C429C3A5-5D47-4CD9-8F51-74A1616405DC"'
'    Declare Function BASS_SampleGetInfo Lib "bass.dll" (ByVal handle As Integer, ByRef info As BASS_SAMPLE) As Integer
'    'UPGRADE_WARNING: Structure BASS_SAMPLE may require marshalling attributes to be passed as an argument in this Declare statement. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="C429C3A5-5D47-4CD9-8F51-74A1616405DC"'
'    Declare Function BASS_SampleSetInfo Lib "bass.dll" (ByVal handle As Integer, ByRef info As BASS_SAMPLE) As Integer
'    Declare Function BASS_SampleGetChannel Lib "bass.dll" (ByVal handle As Integer, ByVal onlynew As Integer) As Integer
'    Declare Function BASS_SampleGetChannels Lib "bass.dll" (ByVal handle As Integer, ByRef CHANNELS As Integer) As Integer
'    Declare Function BASS_SampleStop Lib "bass.dll" (ByVal handle As Integer) As Integer

'    Declare Function BASS_StreamCreate Lib "bass.dll" (ByVal freq As Integer, ByVal chans As Integer, ByVal flags As Integer, ByVal proc As Integer, ByVal user As Integer) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_StreamCreateFile64 Lib "bass.dll" Alias "BASS_StreamCreateFile" (ByVal mem As Integer, ByVal file As Object, ByVal offset As Integer, ByVal offsethigh As Integer, ByVal length As Integer, ByVal lengthhigh As Integer, ByVal flags As Integer) As Integer
'    Declare Function BASS_StreamCreateURL Lib "bass.dll" (ByVal url As String, ByVal offset As Integer, ByVal flags As Integer, ByVal proc As Integer, ByVal user As Integer) As Integer
'    'UPGRADE_NOTE: system was upgraded to system_Renamed. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="A9E4979A-37FA-4718-9994-97DD76ED70A7"'
'    Declare Function BASS_StreamCreateFileUser Lib "bass.dll" (ByVal system_Renamed As Integer, ByVal flags As Integer, ByVal procs As Integer, ByVal user As Integer) As Integer
'    Declare Function BASS_StreamFree Lib "bass.dll" (ByVal handle As Integer) As Integer
'    Declare Function BASS_StreamGetFilePosition Lib "bass.dll" (ByVal handle As Integer, ByVal mode As Integer) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_StreamPutData Lib "bass.dll" (ByVal handle As Integer, ByRef buffer As Object, ByVal length As Integer) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_StreamPutFileData Lib "bass.dll" (ByVal handle As Integer, ByRef buffer As Object, ByVal length As Integer) As Integer

'    'UPGRADE_WARNING: Structure BASS_DEVICEINFO may require marshalling attributes to be passed as an argument in this Declare statement. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="C429C3A5-5D47-4CD9-8F51-74A1616405DC"'
'    Declare Function BASS_RecordGetDeviceInfo Lib "bass.dll" (ByVal device As Integer, ByRef info As BASS_DEVICEINFO) As Integer
'    Declare Function BASS_RecordInit Lib "bass.dll" (ByVal device As Integer) As Integer
'    Declare Function BASS_RecordSetDevice Lib "bass.dll" (ByVal device As Integer) As Integer
'    Declare Function BASS_RecordGetDevice Lib "bass.dll" () As Integer
'    Declare Function BASS_RecordFree Lib "bass.dll" () As Integer
'    'UPGRADE_WARNING: Structure BASS_RECORDINFO may require marshalling attributes to be passed as an argument in this Declare statement. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="C429C3A5-5D47-4CD9-8F51-74A1616405DC"'
'    Declare Function BASS_RecordGetInfo Lib "bass.dll" (ByRef info As BASS_RECORDINFO) As Integer
'    Declare Function BASS_RecordGetInputName Lib "bass.dll" (ByVal inputn As Integer) As Integer
'    Declare Function BASS_RecordSetInput Lib "bass.dll" (ByVal inputn As Integer, ByVal flags As Integer, ByVal volume As Single) As Integer
'    Declare Function BASS_RecordGetInput Lib "bass.dll" (ByVal inputn As Integer, ByRef volume As Single) As Integer
'    Declare Function BASS_RecordStart Lib "bass.dll" (ByVal freq As Integer, ByVal chans As Integer, ByVal flags As Integer, ByVal proc As Integer, ByVal user As Integer) As Integer

'    Declare Function BASS_ChannelBytes2Seconds64 Lib "bass.dll" Alias "BASS_ChannelBytes2Seconds" (ByVal handle As Integer, ByVal pos As Integer, ByVal poshigh As Integer) As Double
'    Declare Function BASS_ChannelSeconds2Bytes Lib "bass.dll" (ByVal handle As Integer, ByVal pos As Double) As Integer
'    Declare Function BASS_ChannelGetDevice Lib "bass.dll" (ByVal handle As Integer) As Integer
'    Declare Function BASS_ChannelSetDevice Lib "bass.dll" (ByVal handle As Integer, ByVal device As Integer) As Integer
'    Declare Function BASS_ChannelIsActive Lib "bass.dll" (ByVal handle As Integer) As Integer
'    'UPGRADE_WARNING: Structure BASS_CHANNELINFO may require marshalling attributes to be passed as an argument in this Declare statement. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="C429C3A5-5D47-4CD9-8F51-74A1616405DC"'
'    Declare Function BASS_ChannelGetInfo Lib "bass.dll" (ByVal handle As Integer, ByRef info As BASS_CHANNELINFO) As Integer
'    Declare Function BASS_ChannelGetTags Lib "bass.dll" (ByVal handle As Integer, ByVal tags As Integer) As Integer
'    Declare Function BASS_ChannelFlags Lib "bass.dll" (ByVal handle As Integer, ByVal flags As Integer, ByVal mask As Integer) As Integer
'    Declare Function BASS_ChannelUpdate Lib "bass.dll" (ByVal handle As Integer, ByVal length As Integer) As Integer
'    Declare Function BASS_ChannelLock Lib "bass.dll" (ByVal handle As Integer, ByVal lock_ As Integer) As Integer
'    Declare Function BASS_ChannelPlay Lib "bass.dll" (ByVal handle As Integer, ByVal restart As Integer) As Integer
'    Declare Function BASS_ChannelStop Lib "bass.dll" (ByVal handle As Integer) As Integer
'    Declare Function BASS_ChannelPause Lib "bass.dll" (ByVal handle As Integer) As Integer
'    Declare Function BASS_ChannelSetAttribute Lib "bass.dll" (ByVal handle As Integer, ByVal attrib As Integer, ByVal value As Single) As Integer
'    Declare Function BASS_ChannelGetAttribute Lib "bass.dll" (ByVal handle As Integer, ByVal attrib As Integer, ByRef value As Single) As Integer
'    Declare Function BASS_ChannelSlideAttribute Lib "bass.dll" (ByVal handle As Integer, ByVal attrib As Integer, ByVal value As Single, ByVal time As Integer) As Integer
'    Declare Function BASS_ChannelIsSliding Lib "bass.dll" (ByVal handle As Integer, ByVal attrib As Integer) As Integer
'    Declare Function BASS_ChannelSet3DAttributes Lib "bass.dll" (ByVal handle As Integer, ByVal mode As Integer, ByVal min As Single, ByVal max As Single, ByVal iangle As Integer, ByVal oangle As Integer, ByVal outvol As Single) As Integer
'    Declare Function BASS_ChannelGet3DAttributes Lib "bass.dll" (ByVal handle As Integer, ByRef mode As Integer, ByRef min As Single, ByRef max As Single, ByRef iangle As Integer, ByRef oangle As Integer, ByRef outvol As Single) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_ChannelSet3DPosition Lib "bass.dll" (ByVal handle As Integer, ByRef pos As Object, ByRef orient As Object, ByRef vel As Object) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_ChannelGet3DPosition Lib "bass.dll" (ByVal handle As Integer, ByRef pos As Object, ByRef orient As Object, ByRef vel As Object) As Integer
'    Declare Function BASS_ChannelGetLength Lib "bass.dll" (ByVal handle As Integer, ByVal mode As Integer) As Integer
'    Declare Function BASS_ChannelSetPosition64 Lib "bass.dll" Alias "BASS_ChannelSetPosition" (ByVal handle As Integer, ByVal pos As Integer, ByVal poshigh As Integer, ByVal mode As Integer) As Integer
'    Declare Function BASS_ChannelGetPosition Lib "bass.dll" (ByVal handle As Integer, ByVal mode As Integer) As Integer
'    Declare Function BASS_ChannelGetLevel Lib "bass.dll" (ByVal handle As Integer) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_ChannelGetData Lib "bass.dll" (ByVal handle As Integer, ByRef buffer As Object, ByVal length As Integer) As Integer
'    Declare Function BASS_ChannelSetSync64 Lib "bass.dll" Alias "BASS_ChannelSetSync" (ByVal handle As Integer, ByVal type_ As Integer, ByVal param As Integer, ByVal paramhigh As Integer, ByVal proc As Integer, ByVal user As Integer) As Integer
'    Declare Function BASS_ChannelRemoveSync Lib "bass.dll" (ByVal handle As Integer, ByVal sync As Integer) As Integer
'    Declare Function BASS_ChannelSetDSP Lib "bass.dll" (ByVal handle As Integer, ByVal proc As Integer, ByVal user As Integer, ByVal priority As Integer) As Integer
'    Declare Function BASS_ChannelRemoveDSP Lib "bass.dll" (ByVal handle As Integer, ByVal dsp As Integer) As Integer
'    Declare Function BASS_ChannelSetLink Lib "bass.dll" (ByVal handle As Integer, ByVal chan As Integer) As Integer
'    Declare Function BASS_ChannelRemoveLink Lib "bass.dll" (ByVal handle As Integer, ByVal chan As Integer) As Integer
'    Declare Function BASS_ChannelSetFX Lib "bass.dll" (ByVal handle As Integer, ByVal type_ As Integer, ByVal priority As Integer) As Integer
'    Declare Function BASS_ChannelRemoveFX Lib "bass.dll" (ByVal handle As Integer, ByVal fx As Integer) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_FXSetParameters Lib "bass.dll" (ByVal handle As Integer, ByRef par As Object) As Integer
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Declare Function BASS_FXGetParameters Lib "bass.dll" (ByVal handle As Integer, ByRef par As Object) As Integer
'    Declare Function BASS_FXReset Lib "bass.dll" (ByVal handle As Integer) As Integer

'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    'UPGRADE_ISSUE: Declaring a parameter 'As Object' is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="FAE78A8D-8978-4FD4-8208-5B7324A8F795"'
'    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Object, ByRef Source As Object, ByVal length As Integer)
'    Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenA" (ByVal lpString As Integer) As Integer

'    Public Function BASS_SPEAKER_N(ByVal n As Integer) As Integer
'        BASS_SPEAKER_N = n * (2 ^ 24)
'    End Function

'    ' 32-bit wrappers for 64-bit BASS functions
'    Function BASS_MusicLoad(ByVal mem As Integer, ByVal file As Integer, ByVal offset As Integer, ByVal length As Integer, ByVal flags As Integer, ByVal freq As Integer) As Integer
'        BASS_MusicLoad = BASS_MusicLoad64(mem, file, offset, 0, length, flags Or BASS_UNICODE, freq)
'    End Function

'    Function BASS_SampleLoad(ByVal mem As Integer, ByVal file As Integer, ByVal offset As Integer, ByVal length As Integer, ByVal max As Integer, ByVal flags As Integer) As Integer
'        BASS_SampleLoad = BASS_SampleLoad64(mem, file, offset, 0, length, max, flags Or BASS_UNICODE)
'    End Function

'    Function BASS_StreamCreateFile(ByVal mem As Integer, ByVal file As Integer, ByVal offset As Integer, ByVal length As Integer, ByVal flags As Integer) As Integer
'        BASS_StreamCreateFile = BASS_StreamCreateFile64(mem, file, offset, 0, length, 0, flags Or BASS_UNICODE)
'    End Function

'    Function BASS_ChannelBytes2Seconds(ByVal handle As Integer, ByVal pos As Integer) As Double
'        BASS_ChannelBytes2Seconds = BASS_ChannelBytes2Seconds64(handle, pos, 0)
'    End Function

'    Function BASS_ChannelSetPosition(ByVal handle As Integer, ByVal pos As Integer, ByVal mode As Integer) As Integer
'        BASS_ChannelSetPosition = BASS_ChannelSetPosition64(handle, pos, 0, mode)
'    End Function

'    Function BASS_ChannelSetSync(ByVal handle As Integer, ByVal type_ As Integer, ByVal param As Integer, ByVal proc As Integer, ByVal user As Integer) As Integer
'        BASS_ChannelSetSync = BASS_ChannelSetSync64(handle, type_, param, 0, proc, user)
'    End Function

'    ' BASS_PluginGetInfo wrappers
'    Function BASS_PluginGetInfo(ByVal handle As Integer) As BASS_PLUGININFO
'        Dim pinfo As BASS_PLUGININFO
'        Dim plug As Integer
'        plug = BASS_PluginGetInfo_(handle)
'        If plug Then
'            'UPGRADE_ISSUE: LenB function is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="367764E5-F3F8-4E43-AC3E-7FE0B5E074E2"'
'            'UPGRADE_WARNING: Couldn't resolve default property of object pinfo. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
'            Call CopyMemory(pinfo, plug, LenB(pinfo))
'        End If
'        'UPGRADE_WARNING: Couldn't resolve default property of object BASS_PluginGetInfo. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
'        BASS_PluginGetInfo = pinfo
'    End Function

'    Function BASS_PluginGetInfoFormat(ByVal handle As Integer, ByVal index As Integer) As BASS_PLUGINFORM
'        Dim pform As BASS_PLUGINFORM
'        Dim plug As Integer
'        plug = BASS_PluginGetInfo(handle).formats
'        If plug Then
'            'UPGRADE_ISSUE: LenB function is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="367764E5-F3F8-4E43-AC3E-7FE0B5E074E2"'
'            plug = plug + (index * LenB(pform))
'            'UPGRADE_ISSUE: LenB function is not supported. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="367764E5-F3F8-4E43-AC3E-7FE0B5E074E2"'
'            'UPGRADE_WARNING: Couldn't resolve default property of object pform. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
'            Call CopyMemory(pform, plug, LenB(pform))
'        End If
'        'UPGRADE_WARNING: Couldn't resolve default property of object BASS_PluginGetInfoFormat. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="6A50421D-15FE-4896-8A1B-2EC21E9037B2"'
'        BASS_PluginGetInfoFormat = pform
'    End Function

'    ' callback functions
'    Function STREAMPROC(ByVal handle As Integer, ByVal buffer As Integer, ByVal length As Integer, ByVal user As Integer) As Integer

'        'CALLBACK FUNCTION !!!

'        ' User stream callback function
'        ' NOTE: A stream function should obviously be as quick
'        ' as possible, other streams (and MOD musics) can't be mixed until it's finished.
'        ' handle : The stream that needs writing
'        ' buffer : Buffer to write the samples in
'        ' length : Number of bytes to write
'        ' user   : The 'user' parameter value given when calling BASS_StreamCreate
'        ' RETURN : Number of bytes written. Set the BASS_STREAMPROC_END flag to end
'        '          the stream.

'    End Function

'    Sub DOWNLOADPROC(ByVal buffer As Integer, ByVal length As Integer, ByVal user As Integer)

'        'CALLBACK FUNCTION !!!

'        ' Internet stream download callback function.
'        ' buffer : Buffer containing the downloaded data... NULL=end of download
'        ' length : Number of bytes in the buffer
'        ' user   : The 'user' parameter given when calling BASS_StreamCreateURL

'    End Sub

'    Sub SYNCPROC(ByVal handle As Integer, ByVal channel As Integer, ByVal data As Integer, ByVal user As Integer)

'        'CALLBACK FUNCTION !!!

'        'Similarly in here, write what to do when sync function
'        'is called, i.e screen flash etc.

'        ' NOTE: a sync callback function should be very quick as other
'        ' syncs cannot be processed until it has finished.
'        ' handle : The sync that has occured
'        ' channel: Channel that the sync occured in
'        ' data   : Additional data associated with the sync's occurance
'        ' user   : The 'user' parameter given when calling BASS_ChannelSetSync */

'    End Sub

'    Sub DSPPROC(ByVal handle As Integer, ByVal channel As Integer, ByVal buffer As Integer, ByVal length As Integer, ByVal user As Integer)

'        'CALLBACK FUNCTION !!!

'        ' VB doesn't support pointers, so you should copy the buffer into an array,
'        ' process it, and then copy it back into the buffer.

'        ' DSP callback function. NOTE: A DSP function should obviously be as quick as
'        ' possible... other DSP functions, streams and MOD musics can not be processed
'        ' until it's finished.
'        ' handle : The DSP handle
'        ' channel: Channel that the DSP is being applied to
'        ' buffer : Buffer to apply the DSP to
'        ' length : Number of bytes in the buffer
'        ' user   : The 'user' parameter given when calling BASS_ChannelSetDSP

'    End Sub

'    Function RECORDPROC(ByVal handle As Integer, ByVal buffer As Integer, ByVal length As Integer, ByVal user As Integer) As Integer

'        'CALLBACK FUNCTION !!!

'        ' Recording callback function.
'        ' handle : The recording handle
'        ' buffer : Buffer containing the recorded samples
'        ' length : Number of bytes
'        ' user   : The 'user' parameter value given when calling BASS_RecordStart
'        ' RETURN : BASSTRUE = continue recording, BASSFALSE = stop

'    End Function

'    ' User file stream callback functions (BASS_FILEPROCS)
'    Sub FILECLOSEPROC(ByVal user As Integer)

'    End Sub

'    Function FILELENPROC(ByVal user As Integer) As Decimal ' ???

'    End Function

'    Function FILEREADPROC(ByVal buffer As Integer, ByVal length As Integer, ByVal user As Integer) As Integer

'    End Function

'    Function FILESEEKPROC(ByVal offset As Integer, ByVal offsethigh As Integer, ByVal user As Integer) As Integer

'    End Function


'    Function BASS_SetEAXPreset(ByRef preset As Object) As Integer
'        ' This function is a workaround, because VB doesn't support multiple comma seperated
'        ' paramaters for each Global Const, simply pass the EAX_ENVIRONMENT_xxx value to this function
'        ' instead of BASS_SetEAXParameters as you would do in C++
'        Select Case preset
'            Case EAX_ENVIRONMENT_GENERIC
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_GENERIC, 0.5, 1.493, 0.5)
'            Case EAX_ENVIRONMENT_PADDEDCELL
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_PADDEDCELL, 0.25, 0.1, 0)
'            Case EAX_ENVIRONMENT_ROOM
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_ROOM, 0.417, 0.4, 0.666)
'            Case EAX_ENVIRONMENT_BATHROOM
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_BATHROOM, 0.653, 1.499, 0.166)
'            Case EAX_ENVIRONMENT_LIVINGROOM
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_LIVINGROOM, 0.208, 0.478, 0)
'            Case EAX_ENVIRONMENT_STONEROOM
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_STONEROOM, 0.5, 2.309, 0.888)
'            Case EAX_ENVIRONMENT_AUDITORIUM
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_AUDITORIUM, 0.403, 4.279, 0.5)
'            Case EAX_ENVIRONMENT_CONCERTHALL
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_CONCERTHALL, 0.5, 3.961, 0.5)
'            Case EAX_ENVIRONMENT_CAVE
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_CAVE, 0.5, 2.886, 1.304)
'            Case EAX_ENVIRONMENT_ARENA
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_ARENA, 0.361, 7.284, 0.332)
'            Case EAX_ENVIRONMENT_HANGAR
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_HANGAR, 0.5, 10, 0.3)
'            Case EAX_ENVIRONMENT_CARPETEDHALLWAY
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_CARPETEDHALLWAY, 0.153, 0.259, 2)
'            Case EAX_ENVIRONMENT_HALLWAY
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_HALLWAY, 0.361, 1.493, 0)
'            Case EAX_ENVIRONMENT_STONECORRIDOR
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_STONECORRIDOR, 0.444, 2.697, 0.638)
'            Case EAX_ENVIRONMENT_ALLEY
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_ALLEY, 0.25, 1.752, 0.776)
'            Case EAX_ENVIRONMENT_FOREST
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_FOREST, 0.111, 3.145, 0.472)
'            Case EAX_ENVIRONMENT_CITY
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_CITY, 0.111, 2.767, 0.224)
'            Case EAX_ENVIRONMENT_MOUNTAINS
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_MOUNTAINS, 0.194, 7.841, 0.472)
'            Case EAX_ENVIRONMENT_QUARRY
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_QUARRY, 1, 1.499, 0.5)
'            Case EAX_ENVIRONMENT_PLAIN
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_PLAIN, 0.097, 2.767, 0.224)
'            Case EAX_ENVIRONMENT_PARKINGLOT
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_PARKINGLOT, 0.208, 1.652, 1.5)
'            Case EAX_ENVIRONMENT_SEWERPIPE
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_SEWERPIPE, 0.652, 2.886, 0.25)
'            Case EAX_ENVIRONMENT_UNDERWATER
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_UNDERWATER, 1, 1.499, 0)
'            Case EAX_ENVIRONMENT_DRUGGED
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_DRUGGED, 0.875, 8.392, 1.388)
'            Case EAX_ENVIRONMENT_DIZZY
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_DIZZY, 0.139, 17.234, 0.666)
'            Case EAX_ENVIRONMENT_PSYCHOTIC
'                BASS_SetEAXPreset = BASS_SetEAXParameters(EAX_ENVIRONMENT_PSYCHOTIC, 0.486, 7.563, 0.806)
'        End Select
'    End Function

'    Public Function HiWord(ByRef lparam As Integer) As Integer
'        HiWord = (lparam \ &H10000) And &HFFFF
'    End Function
'    Public Function LoWord(ByRef lparam As Integer) As Integer
'        LoWord = lparam And &HFFFF
'    End Function
'    Function MakeLong(ByRef LoWord As Integer, ByRef HiWord As Integer) As Integer
'        MakeLong = (LoWord And &HFFFF) Or (HiWord * &H10000)
'    End Function
'    Function MakeWord(ByRef LoByte As Integer, ByRef HiByte As Integer) As Integer
'        MakeWord = (LoByte And &HFF) Or (CShort(HiByte And &HFF) * &H100)
'    End Function

'    Public Function VBStrFromAnsiPtr(ByVal lpStr As Integer) As String
'        Dim bStr() As Byte
'        Dim cChars As Integer
'        On Error Resume Next
'        ' Get the number of characters in the buffer
'        cChars = lstrlen(lpStr)
'        If cChars Then
'            ' Resize the byte array
'            ReDim bStr(cChars - 1)
'            ' Grab the ANSI buffer
'            Call CopyMemory(bStr(0), lpStr, cChars)
'        End If
'        ' Now convert to a VB Unicode string
'        'UPGRADE_ISSUE: Constant vbUnicode was not upgraded. Click for more: 'ms-help://MS.VSCC.v90/dv_commoner/local/redirect.htm?keyword="55B59875-9A95-4B71-9D6A-7C294BF7139D"'
'        VBStrFromAnsiPtr = System.Text.UnicodeEncoding.Unicode.GetString(bStr) 'StrConv(System.Text.UnicodeEncoding.Unicode.GetString(bStr), vbUnicode)
'    End Function
'End Module