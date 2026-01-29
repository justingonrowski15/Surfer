
using System;
using System.IO;
using System.Linq;

namespace Surfer.Core.LegacyLogic
{
    public class ComDeleteUpdateLogic
    {
        private readonly string defLocalTMPPath;
        private readonly string defCommonDataPath;
        private readonly Action<string, string> errorLogWrite;

        public ComDeleteUpdateLogic(string localTmpPath, string commonDataPath, Action<string, string> errorLogWrite)
        {
            this.defLocalTMPPath = localTmpPath;
            this.defCommonDataPath = commonDataPath;
            this.errorLogWrite = errorLogWrite;
        }

        public void Execute()
        {
            try
            {
                DeleteOlderUpdates();
                DeleteOlderRecords();
            }
            catch (Exception ex)
            {
                errorLogWrite?.Invoke("ERR", $"Execute: {ex.Message}");
            }
        }

        private void DeleteOlderRecords()
        {
            try
            {
                if (!Directory.Exists(defLocalTMPPath))
                {
                    return;
                }

                string[] files = Directory.GetFiles(defLocalTMPPath, "record*");
                
                foreach (string file in files)
                {
                    try
                    {
                        File.Delete(file);
                    }
                    catch (Exception ex)
                    {
                        errorLogWrite?.Invoke("ERR", $"DeleteOlderRecords - File Delete: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                errorLogWrite?.Invoke("ERR", $"deleteOlderRecords: {ex.Message}");
            }
        }

        private void DeleteOlderUpdates()
        {
            try
            {
                if (!Directory.Exists(defCommonDataPath))
                {
                    return;
                }

                string[] files = Directory.GetFiles(defCommonDataPath, "*.cup");
            }
            catch (Exception ex)
            {
                errorLogWrite?.Invoke("ERR", $"deleteOlderUpdates: {ex.Message}");
            }
        }
    }
}

