
using System;
using System.IO;

namespace Surfer.Core.LegacyLogic
{
    public static class modJoinFiles
    {
        // sFirstFileName - The file name and path to the first file
        // sSecondFileName - The file name and path to the second file
        // [sNewFileName] - The file name and path to the new file. If no value is specified then the second file is added to the first file.
        // Returns: False if an error occurred
        // Note: The files can be of any type. In the MSDOS command prompt you can type the following to join files together: *.txt >> ALL.txt
        public static bool FilesJoin(string sFirstFileName, string sSecondFileName, string sNewFileName = null)
        {
            FileStream iFirstFile = null;
            FileStream iSecondFile = null;
            FileStream iNewFile = null;

            try
            {
                bool bCreateNew = !string.IsNullOrEmpty(sNewFileName);

                iFirstFile = new FileStream(sFirstFileName, FileMode.Open, FileAccess.Read);
                iSecondFile = new FileStream(sSecondFileName, FileMode.Open, FileAccess.Read);

                if (bCreateNew)
                {
                    iNewFile = new FileStream(sNewFileName, FileMode.Create, FileAccess.Write);

                    byte[] abBuffer = new byte[iFirstFile.Length];
                    iFirstFile.Read(abBuffer, 0, abBuffer.Length);
                    iNewFile.Write(abBuffer, 0, abBuffer.Length);

                    abBuffer = new byte[iSecondFile.Length];
                    iSecondFile.Read(abBuffer, 0, abBuffer.Length);
                    iNewFile.Write(abBuffer, 0, abBuffer.Length);
                }
                else
                {
                    iFirstFile.Close();
                    iFirstFile = new FileStream(sFirstFileName, FileMode.Append, FileAccess.Write);

                    byte[] abBuffer = new byte[iSecondFile.Length];
                    iSecondFile.Read(abBuffer, 0, abBuffer.Length);
                    iFirstFile.Write(abBuffer, 0, abBuffer.Length);
                }

                iFirstFile?.Close();
                iSecondFile?.Close();
                iNewFile?.Close();

                return true;
            }
            catch
            {
                iFirstFile?.Close();
                iSecondFile?.Close();
                iNewFile?.Close();
                return false;
            }
        }
    }
}

