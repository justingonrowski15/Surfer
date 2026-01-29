
using System;
using System.IO;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public static class modComFileDelete
    {
        public static bool DeleteAllFiles(string FolderSpec)
        {
            // Deletes all files in folder specified
            // by parameter FolderSpec.  Does not delete
            // subfolders or files within subfolders
            
            // Returns True if sucessful, false otherwise
            
            // EXAMPLE: DeleteAllFiles "C:\Test"
            
            try
            {
                if (FolderSpec.EndsWith("\\"))
                {
                    FolderSpec = FolderSpec.Substring(0, FolderSpec.Length - 1);
                }
                
                // Debug.Print "DeleteAllFiles arrived"
                
                if (Directory.Exists(FolderSpec))
                {
                    string[] files = Directory.GetFiles(FolderSpec);
                    
                    foreach (string filePath in files)
                    {
                        try
                        {
                            FileInfo oFile = new FileInfo(filePath);
                            DateTime selFileCreated = oFile.CreationTime;
                            // Debug.Print selFileCreated
                            
                            // Remove read-only attribute if set (force to true)
                            if ((oFile.Attributes & FileAttributes.ReadOnly) == FileAttributes.ReadOnly)
                            {
                                oFile.Attributes &= ~FileAttributes.ReadOnly;
                            }
                            
                            oFile.Delete();
                            
                            // If selFileCreated < Now - 1 Then oFile.Delete True 'setting force to true
                            // deletes read-only file
                        }
                        catch
                        {
                            // On Error Resume Next
                        }
                    }
                    
                    return Directory.GetFiles(FolderSpec).Length == 0;
                }
                
                return false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"DeleteAllFiles: {ex.GetType().Name} {ex.Message}");
                return false;
            }
        }
        
        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging implementation
            // This should be implemented according to the application's logging strategy
        }
    }
}

