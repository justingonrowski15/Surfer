```csharp
using System;
using System.Runtime.InteropServices;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modMixerOwnSwitchOut
    {
        public static void AdjustOutput(int Idx, int faderVol)
        {
            try
            {
                int PanPos = 0;
                IntPtr hMem;
                MIXERCONTROLDETAILS MCDMono;
                MIXERCONTROLDETAILS MCDStereo;

                // If The Volume Control Is For Stereo Then...
                if (modMixerGlobal.MixerState[Idx].MxrChannels == 2)
                {
                    // Get The Position Of The Balance.
                    // PanPos = SldrPan(Idx).value
                    // Get The Volume Of The Fader.
                    // FaderVol = 65535 - frm42SwitchOut.sldVolInput.value
                    // faderVol = frm42SwitchOut.sldVolInput.value

                    // For Stereo, The Volume Is Calculated On The Setting Of The Pan Slider (Crazy).
                    if (PanPos >= 0)
                    {
                        // Pan Is To Right Of Centre So,
                        // Turn The Right Channel Up To The Volume Fader Setting,
                        // And Decrease The Left Channel Accordingly.
                        modMixerGlobal.MixerState[Idx].MxrRightVol = faderVol;
                        modMixerGlobal.MixerState[Idx].MxrLeftVol = faderVol - ((PanPos / 100) * faderVol);
                    }
                    else
                    {
                        // Pan Is To Left Of Centre So,
                        // Turn The Left Channel Up To The Volume Fader Setting,
                        // And Decrease The Right Channel Accordingly.
                        modMixerGlobal.MixerState[Idx].MxrLeftVol = faderVol;
                        modMixerGlobal.MixerState[Idx].MxrRightVol = faderVol + ((PanPos / 100) * faderVol);
                    }

                    // Prep The MCD Structure.
                    MCDStereo = new MIXERCONTROLDETAILS();
                    MCDStereo.cbDetails = 4;  // Four Byte's (Size Of A Long)
                    MCDStereo.cbStruct = 24;
                    MCDStereo.dwControlID = modMixerGlobal.MixerState[Idx].MxrVolID; // Use The Vol Fader ID.
                    MCDStereo.item = 0;
                    MCDStereo.cChannels = 2;

                    hMem = modMixerGlobal.GlobalAlloc(0x40, 8);
                    MCDStereo.paDetails = modMixerGlobal.GlobalLock(hMem);

                    // Copy The Value's Of The Left And Right Channel's To The Structure.
                    modMixerGlobal.CopyPtrFromStruct(MCDStereo.paDetails, modMixerGlobal.MixerState[Idx].MxrRightVol, 8);
                    modMixerGlobal.CopyPtrFromStruct(MCDStereo.paDetails, modMixerGlobal.MixerState[Idx].MxrLeftVol, 8);

                    // Establish The Setting.
                    modMixerGlobal.mixerSetControlDetails(modMixerGlobal.hMixer, ref MCDStereo, modMixerGlobal.MIXER_SETCONTROLDETAILSF_VALUE);
                    modMixerGlobal.GlobalUnlock(hMem);
                    modMixerGlobal.GlobalFree(hMem);
                }
                else
                {
                    // Save The New Mono Volume Setting.
                    // MixerState(Idx).MxrVol = 65535 - frm42SwitchOut.sldVolInput.value
                    modMixerGlobal.MixerState[Idx].MxrVol = faderVol;

                    // Prep The MCD Structure.
                    MCDMono = new MIXERCONTROLDETAILS();
                    MCDMono.cbDetails = 4;
                    MCDMono.cbStruct = Marshal.SizeOf(typeof(MIXERCONTROLDETAILS));
                    MCDMono.dwControlID = modMixerGlobal.MixerState[Idx].MxrVolID;
                    MCDMono.item = 0;
                    MCDMono.cChannels = 1;

                    hMem = modMixerGlobal.GlobalAlloc(0x40, 4);
                    MCDMono.paDetails = modMixerGlobal.GlobalLock(hMem);

                    // Copy The Value Of The Volume To The Structure.
                    modMixerGlobal.CopyPtrFromStruct(MCDMono.paDetails, modMixerGlobal.MixerState[Idx].MxrVol, 4);
                    modMixerGlobal.mixerSetControlDetails(modMixerGlobal.hMixer, ref MCDMono, modMixerGlobal.MIXER_SETCONTROLDETAILSF_VALUE);

                    // Establish The Setting.
                    modMixerGlobal.GlobalUnlock(hMem);
                    modMixerGlobal.GlobalFree(hMem);
                }
            }
            catch (Exception ex)
            {
                if (ex is IndexOutOfRangeException)
                {
                    modErrorLog.ErrorLogWrite("ERR", "Can't adjust volume: input " + Idx + " does not exist");
                }
                else
                {
                    modErrorLog.ErrorLogWrite("ERR", "AdjustOutput: " + ex.Message + " idx: " + Idx);
                }
            }
        }

        public static void GetMixerInfo()
        {
            // Purpose: Scans The Destination's Until The Speaker's Are Found.
            //          Then, Information About All Sources Connected To The Speaker's
            //          Are Saved Into The "MixerState" Array For Use In The Main Form

            int Dst, Src;    // Destination And Source Counter's.
            int ControlID;    // ID Of A Given Control.
            MIXERLINE ML = new MIXERLINE();
            MIXERCONTROLDETAILS MCD = new MIXERCONTROLDETAILS();

            for (Dst = 0; Dst < modMixerGlobal.Destinations; Dst++)
            {
                // Prep The MIXERLINE Structure.
                ML.cbStruct = Marshal.SizeOf(typeof(MIXERLINE));
                ML.dwDestination = Dst;
                // Get Destination Line Info.
                modMixerGlobal.mixerGetLineInfo(modMixerGlobal.hMixer, ref ML, modMixerGlobal.MIXER_GETLINEINFOF_DESTINATION);

                // Was The Component Type The Speaker's?
                if (ML.dwComponentType == modMixerGlobal.MIXERLINE_COMPONENTTYPE_DST_SPEAKERS)
                {
                    // How Many Item's Are Connected To The Speaker's?
                    // I'm Gonna Set An Upper Limit Of 10 And Set The "MaxSources" Variable.
                    if (ML.cConnections > 10)
                    {
                        ML.cConnections = 10;
                        modMixerGlobal.MaxSources = 10;
                    }
                    else
                    {
                        modMixerGlobal.MaxSources = ML.cConnections;  // Less Than 10.
                    }

                    // Re-Dimension The "MixerState" Array.
                    // Note: The Array Is Zero Based, Element Zero Is For The Master Voume
                    //       The Remaining Elements Are For The Source's.
                    modMixerGlobal.MixerState = new MixerStateInfo[modMixerGlobal.MaxSources + 1];
                    for (int i = 0; i <= modMixerGlobal.MaxSources; i++)
                    {
                        modMixerGlobal.MixerState[i] = new MixerStateInfo();
                    }

                    // Save The Number Of Channels For The Master Volume.
                    modMixerGlobal.MixerState[0].MxrChannels = ML.cChannels;

                    // Call The "GetControlID" Function So We Can Get The Control ID
                    // Of The Master Volume.
                    ControlID = modMixerGlobal.GetControlID(ML.dwComponentType, modMixerGlobal.MIXERCONTROL_CONTROLTYPE_VOLUME);
                    if (ControlID != 0)
                    {
                        // Prep The MCD Structure For The Master Volume Fader.
                        MCD.cbDetails = 4;  // Size Of A Long In Byte's.
                        MCD.cbStruct = 24;
                        MCD.cChannels = ML.cChannels;
                        MCD.dwControlID = ControlID;
                        MCD.item = 0;
                        MCD.paDetails = Marshal.AllocHGlobal(4);

                        // Get The Master Volume Setting.
                        modMixerGlobal.mixerGetControlDetails(modMixerGlobal.hMixer, ref MCD, modMixerGlobal.MIXER_GETCONTROLDETAILSF_VALUE);
                        modMixerGlobal.MixerState[0].MxrVol = Marshal.ReadInt32(MCD.paDetails);

                        // Track Bar Logic Is The Reverse Of Fader's On A Hardware Mixer
                        // So Reverse The Value.
                        modMixerGlobal.MixerState[0].MxrVol = 65535 - modMixerGlobal.MixerState[0].MxrVol;
                        // Save The Master Volume Control ID.
                        modMixerGlobal.MixerState[0].MxrVolID = MCD.dwControlID;

                        Marshal.FreeHGlobal(MCD.paDetails);
                    }

                    // Call The "GetControlID" Function So We Can Get The Control ID
                    // Of The Master Mute.
                    ControlID = modMixerGlobal.GetControlID(ML.dwComponentType, modMixerGlobal.MIXERCONTROL_CONTROLTYPE_MUTE);
                    if (ControlID != 0)
                    {
                        // Prep The MCD Structure For The Master Mute.
                        MCD.cbDetails = 4;  // Size Of A Long In Byte's.
                        MCD.cbStruct = Marshal.SizeOf(typeof(MIXERCONTROLDETAILS));
                        MCD.cChannels = ML.cChannels;
                        MCD.dwControlID = ControlID;
                        MCD.item = 0;
                        MCD.paDetails = Marshal.AllocHGlobal(4);

                        // Get The Master Mute Setting.
                        modMixerGlobal.mixerGetControlDetails(modMixerGlobal.hMixer, ref MCD, modMixerGlobal.MIXER_GETCONTROLDETAILSF_VALUE);
                        modMixerGlobal.MixerState[0].MxrMute = Marshal.ReadInt32(MCD.paDetails);
                        // Save The Master Mute Control ID.
                        modMixerGlobal.MixerState[0].MxrMuteID = MCD.dwControlID;

                        Marshal.FreeHGlobal(MCD.paDetails);
                    }

                    // Does This Control Have A Peak Meter With It?
                    ControlID = modMixerGlobal.GetControlID(ML.dwComponentType, modMixerGlobal.MIXERCONTROL_CONTROLTYPE_PEAKMETER);
                    if (ControlID != 0)
                    {
                        // It Does, Save It's ID.
                        modMixerGlobal.MixerState[0].MxrPeakID = ControlID;
                    }

                    // Now That We've Found The Speakers And The Master Volume,
                    // Let's Get The Source's...

                    for (Src = 0; Src < ML.cConnections; Src++)
                    {
                        // Prep The "MIXERLINE" Struct For Source's.
                        ML.cbStruct = Marshal.SizeOf(typeof(MIXERLINE));
                        ML.dwDestination = Dst;
                        ML.dwSource = Src;
                        // Get The Line Info For The Current Source.
                        modMixerGlobal.mixerGetLineInfo(modMixerGlobal.hMixer, ref ML, modMixerGlobal.MIXER_GETLINEINFOF_SOURCE);

                        // Save The Channels Of The Source.
                        modMixerGlobal.MixerState[Src + 1].MxrChannels = ML.cChannels;

                        // Call The "GetControlID" Function So We Can Get The Control ID
                        // Of The Current Source Volume.
                        ControlID = modMixerGlobal.GetControlID(ML.dwComponentType, modMixerGlobal.MIXERCONTROL_CONTROLTYPE_VOLUME);
                        if (ControlID != 0)
                        {
                            // Prep The MCD Structure For The Current Source Volume.
                            MCD.cbDetails = 4;   // Size Of A Long In Byte's.
                            MCD.cbStruct = Marshal.SizeOf(typeof(MIXERCONTROLDETAILS));
                            MCD.cChannels = ML.cChannels;
                            MCD.dwControlID = ControlID;
                            MCD.item = 0;
                            MCD.paDetails = Marshal.AllocHGlobal(4);

                            // Get The Current Source Volume Setting.
                            modMixerGlobal.mixerGetControlDetails(modMixerGlobal.hMixer, ref MCD, modMixerGlobal.MIXER_GETCONTROLDETAILSF_VALUE);
                            modMixerGlobal.MixerState[Src + 1].MxrVol = Marshal.ReadInt32(MCD.paDetails);

                            // Save The Volume Setting.
                            if (Src + 1 == modMixerGlobal.defSwitchInput)
                            {
                                modMixerGlobal.defSwitchInputCurrentVolume = modMixerGlobal.MixerState[Src + 1].MxrVol;
                            }
                            modMixerGlobal.MixerState[Src + 1].MxrVol = 65535 - modMixerGlobal.MixerState[Src + 1].MxrVol;
                            // Save The ID
                            modMixerGlobal.MixerState[Src + 1].MxrVolID = MCD.dwControlID;

                            Marshal.FreeHGlobal(MCD.paDetails);
                        }

                        // Call The "GetControlID" Function So We Can Get The Control ID
                        // Of The Current Source Mute.
                        ControlID = modMixerGlobal.GetControlID(ML.dwComponentType, modMixerGlobal.MIXERCONTROL_CONTROLTYPE_MUTE);
                        if (ControlID != 0)
                        {
                            // Prep The MCD Structure For The Current Source Mute.
                            MCD.cbDetails = 4;   // Size Of A Long In Byte's.
                            MCD.cbStruct = Marshal.
