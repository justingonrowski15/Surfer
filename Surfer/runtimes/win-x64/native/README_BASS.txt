BASS native library is required for Rec panel playback and recording.

1. Download BASS from: https://www.un4seen.com/bass.html
2. Unzip the package.
3. Copy the correct DLL into THIS folder (runtimes\win-x64\native):
   - For 64-bit Windows: copy bass.dll from the "x64" folder in the BASS zip.
   - For 32-bit: use the bass.dll from the root "c" folder and place it in runtimes\win-x86\native (create that folder if needed).
4. Rebuild the project. The DLL will be copied to the output directory.

Without bass.dll, Rec panel features that use audio (Import waveform, Play, Record) will show an error message instead of crashing.
