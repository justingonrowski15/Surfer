
using System;
using System.Data;
using System.IO;
using Microsoft.Data.SqlClient;
using Surfer.Core.Logging;

namespace Surfer.Core.LegacyLogic
{
    public static class modComDB_Access
    {
        public static void createDatabase_Access(string databaseName, string dbPassword)
        {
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
                    // Ignore deletion errors
                }

                // Note: ADOX.Catalog is legacy Access/Jet technology
                // This functionality would need to be replaced with SQL Server database creation
                // or alternative approach for .NET 9
                dynamic cat = Activator.CreateInstance(Type.GetTypeFromProgID("ADOX.Catalog"));
                cat.Create($"Provider='Microsoft.Jet.OLEDB.4.0';Data Source={databaseName}; Jet OLEDB:Engine Type=4; Jet OLEDB:Database Password={dbPassword}");
                
                System.Runtime.InteropServices.Marshal.ReleaseComObject(cat);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"createDatabase_Access {databaseName} {ex.Message}");
            }
        }

        public static string Create_Table2(string databaseName, string dbPassword, string tableName, string tableQuery)
        {
            SqlConnection conn = null;
            
            try
            {
                conn = new SqlConnection();
                conn.ConnectionString = $"Provider=Microsoft.Jet.OLEDB.4.0;Data source={databaseName};Jet OLEDB:Database Password={dbPassword}";
                conn.Open();

                // Drop the table if it already exists.
                try
                {
                    using (var dropCmd = new SqlCommand($"DROP TABLE {tableName}", conn))
                    {
                        dropCmd.ExecuteNonQuery();
                    }
                }
                catch
                {
                    // Ignore drop errors
                }

                // Create the table
                using (var createCmd = new SqlCommand(tableQuery, conn))
                {
                    createCmd.ExecuteNonQuery();
                }

                conn.Close();

                System.Windows.Forms.Application.DoEvents();
                return "1";
            }
            catch (Exception ex)
            {
                conn?.Dispose();
                ErrorLogWrite("ERR", $"{tableName} in {databaseName} {ex.Message}\n{tableQuery}");
                System.Windows.Forms.Application.DoEvents();
                return ex.Message;
            }
        }

        public static bool checkTableColumn(string databaseName, string dbPassword, string tableName, string columnName)
        {
            try
            {
                using (var conn = new SqlConnection())
                {
                    conn.ConnectionString = $"Provider=Microsoft.Jet.OLEDB.4.0;Data source={databaseName};Jet OLEDB:Database Password={dbPassword}";
                    conn.Open();

                    // Use GetSchema to get column information
                    var restrictions = new string[4];
                    restrictions[2] = tableName;
                    
                    DataTable schemaTable = conn.GetSchema("Columns", restrictions);

                    foreach (DataRow row in schemaTable.Rows)
                    {
                        if (row["COLUMN_NAME"].ToString() == columnName)
                        {
                            return true;
                        }
                    }

                    conn.Close();
                }

                return false;
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"checkTableColumn: {ex.HResult}  {ex.Message} {ex.StackTrace}");
                return false;
            }
        }

        public static void TableRenameTableNameUniversal(string databaseIS, string oldTableName, string newTableName)
        {
            try
            {
                if (!checkSQLDatabase(databaseIS))
                    return;

                string query;

                if (GlobalVariables.defAdoMode == "mssql")
                {
                    query = $"sp_rename {oldTableName}, {newTableName}";
                    executeQuery_SQL(databaseIS, query);
                }
                else
                {
                    RenameAccessTable(databaseIS, oldTableName, newTableName);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"TableRenameTableNameUniversal: {ex.HResult}  {ex.Message} column: {newTableName} {ex.StackTrace}");
            }
        }

        private static void RenameAccessTable(string databaseIS, string oldName, string newName)
        {
            try
            {
                // Create object and connect to DB...
                dynamic objADOXDatabase = Activator.CreateInstance(Type.GetTypeFromProgID("ADOX.Catalog"));

                switch (databaseIS)
                {
                    case "songs":
                        objADOXDatabase.ActiveConnection = frm42NETDatabase.conSQLSongs;
                        break;
                    case "structure":
                        objADOXDatabase.ActiveConnection = frm42NETDatabase.conSQLStructures;
                        break;
                    case "commercials":
                        objADOXDatabase.ActiveConnection = frm42NETDatabase.conSQLCommercials;
                        break;
                    case "news":
                        objADOXDatabase.ActiveConnection = frm42NETDatabase.conSQLNews;
                        break;
                    case "playlist":
                        objADOXDatabase.ActiveConnection = frm42NETDatabase.conSQLPlaylist;
                        break;
                    case "airlog":
                        objADOXDatabase.ActiveConnection = frm42NETDatabase.conSQLAirLog;
                        break;
                }

                // Change the name...
                objADOXDatabase.Tables[oldName].Name = newName;

                // Clean up...
                System.Runtime.InteropServices.Marshal.ReleaseComObject(objADOXDatabase);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"RenameAccessTable: {ex.Message} ln: {databaseIS} {oldName} {newName}");
            }
        }

        public static void TableDropIndexUniversal(string databaseIS, string tableName, string fieldName)
        {
            try
            {
                if (!checkSQLDatabase(databaseIS))
                    return;

                string query;

                if (GlobalVariables.defAdoMode == "mssql")
                {
                    query = $"IF NOT EXISTS (SELECT name FROM sysindexes WHERE name = '{fieldName}')" +
                            $"DROP INDEX {tableName}.{fieldName}";

                    executeQuery_SQL(databaseIS, query);
                }
                else
                {
                    query = $"DROP INDEX {fieldName} ON {tableName}";
                    executeQuery_SQL(databaseIS, query);
                }
            }
            catch
            {
                // Resume Next equivalent - suppress errors
            }
        }

        public static bool TableDropIndexUniversal_Songs(string tableName, string fieldName)
        {
            try
            {
                if (!checkSQLDatabase("songs"))
                    return false;

                string query;

                if (GlobalVariables.defAdoMode == "mssql")
                {
                    query = $"IF NOT EXISTS (SELECT name FROM sysindexes WHERE name = '{fieldName}')" +
                            $"DROP INDEX {tableName}.{fieldName}";
                }
                else
                {
                    query = $"DROP INDEX {fieldName} ON {tableName}";
                }

                using (var cmd = new SqlCommand(query, frm42NETDatabase.conSQLSongs))
                {
                    cmd.ExecuteNonQuery();
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        // Helper methods that need to be defined elsewhere or stubbed
        private static void ErrorLogWrite(string level, string message)
        {
            // Implementation needed from error logging module
        }

        private static bool checkSQLDatabase(string databaseName)
        {
            // Implementation needed
            return true;
        }

        private static void executeQuery_SQL(string database, string query)
        {
            // Implementation needed
        }

        // Placeholder for global variables and form references
        private static class GlobalVariables
        {
            public static string defAdoMode = "mssql";
        }

        private static class frm42NETDatabase
        {
            public static SqlConnection conSQLSongs;
            public static SqlConnection conSQLStructures;
            public static SqlConnection conSQLCommercials;
            public static SqlConnection conSQLNews;
            public static SqlConnection conSQLPlaylist;
            public static SqlConnection conSQLAirLog;
        }
    }
}

