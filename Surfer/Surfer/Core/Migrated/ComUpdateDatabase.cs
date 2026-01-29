
using System;
using System.IO;
using Microsoft.Data.SqlClient;
using ADOX;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUpdateDatabase
    {
        public static void createDatabase2(string databaseName, string dbPassword)
        {
            ADOX.Catalog cat = null;
            
            try
            {
                // Delete the database if it already exists.
                try
                {
                    if (File.Exists(databaseName))
                    {
                        File.Delete(databaseName);
                    }
                }
                catch
                {
                    // Ignore errors during file deletion
                }

                cat = new ADOX.Catalog();
                cat.Create("Provider='Microsoft.Jet.OLEDB.4.0';Data Source=" + databaseName + "; Jet OLEDB:Engine Type=4; Jet OLEDB:Database Password=" + dbPassword);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "createDatabase2 " + databaseName + " " + ex.Message);
            }
            finally
            {
                // Clean up
                if (cat != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(cat);
                    cat = null;
                }
            }
        }

        private static void ErrorLogWrite(string level, string message)
        {
            // Placeholder for error logging functionality
            // Implementation should match the existing error logging system
        }
    }
}

