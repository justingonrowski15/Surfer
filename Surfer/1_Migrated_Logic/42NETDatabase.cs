
using System;
using System.Data;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public class Frm42NETDatabase
    {
        // Local connections
        public SqlConnection conSQLMaster;
        public SqlConnection conSQLSongs;
        public SqlConnection conSQLStructures;
        public SqlConnection conSQLCommercials;
        public SqlConnection conSQLNews;
        public SqlConnection conSQLPlaylist;
        public SqlConnection conSQLAirLog;
        public SqlConnection conSQLPlayer;
        public SqlConnection conSQLLocal;

        // Remote connections
        public SqlConnection conSQLMasterRemote;
        public SqlConnection conSQLSongsRemote;
        public SqlConnection conSQLStructuresRemote;
        public SqlConnection conSQLCommercialsRemote;
        public SqlConnection conSQLNewsRemote;
        public SqlConnection conSQLPlaylistRemote;
        public SqlConnection conSQLAirLogRemote;

        public bool blnConnectionProblem;

        public Frm42NETDatabase()
        {
            InitializeConnections();
            AttachEventHandlers();
        }

        private void InitializeConnections()
        {
            conSQLMaster = new SqlConnection();
            conSQLSongs = new SqlConnection();
            conSQLStructures = new SqlConnection();
            conSQLCommercials = new SqlConnection();
            conSQLNews = new SqlConnection();
            conSQLPlaylist = new SqlConnection();
            conSQLAirLog = new SqlConnection();
            conSQLPlayer = new SqlConnection();
            conSQLLocal = new SqlConnection();

            conSQLMasterRemote = new SqlConnection();
            conSQLSongsRemote = new SqlConnection();
            conSQLStructuresRemote = new SqlConnection();
            conSQLCommercialsRemote = new SqlConnection();
            conSQLNewsRemote = new SqlConnection();
            conSQLPlaylistRemote = new SqlConnection();
            conSQLAirLogRemote = new SqlConnection();

            blnConnectionProblem = false;
        }

        private void AttachEventHandlers()
        {
            // Master connection events
            conSQLMaster.StateChange += ConSQLMaster_StateChange;
            conSQLMaster.InfoMessage += ConSQLMaster_InfoMessage;

            // Songs connection events
            conSQLSongs.StateChange += ConSQLSongs_StateChange;
            conSQLSongs.InfoMessage += ConSQLSongs_InfoMessage;
        }

        // master
        private void ConSQLMaster_StateChange(object sender, StateChangeEventArgs e)
        {
            try
            {
                if (e.CurrentState == ConnectionState.Open)
                {
                    // addLogEventSQL("master: ConnectComplete");
                }
                else if (e.CurrentState == ConnectionState.Closed)
                {
                    // addLogEventSQL("master: Disconnect");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLMaster_StateChange: {ex.Message}");
            }
        }

        private void ConSQLMaster_InfoMessage(object sender, SqlInfoMessageEventArgs e)
        {
            try
            {
                // addLogEventSQL("master: InfoMessage");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLMaster_InfoMessage: {ex.Message}");
            }
        }

        // songs
        private void ConSQLSongs_StateChange(object sender, StateChangeEventArgs e)
        {
            try
            {
                if (e.CurrentState == ConnectionState.Open)
                {
                    addLogEventSQL("song: ConnectComplete");
                }
                else if (e.CurrentState == ConnectionState.Closed)
                {
                    addLogEventSQL("song: Disconnect");
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLSongs_StateChange: {ex.Message}");
            }
        }

        private void ConSQLSongs_InfoMessage(object sender, SqlInfoMessageEventArgs e)
        {
            try
            {
                addLogEventSQL("song: InfoMessage");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLSongs_InfoMessage: {ex.Message}");
            }
        }

        private void conSQLMaster_BeginTransComplete(long transactionLevel)
        {
            try
            {
                // addLogEventSQL("master: BeginTransComplete");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLMaster_BeginTransComplete: {ex.Message}");
            }
        }

        private void conSQLMaster_CommitTransComplete()
        {
            try
            {
                // addLogEventSQL("master: CommitTransComplete");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLMaster_CommitTransComplete: {ex.Message}");
            }
        }

        private void conSQLMaster_ExecuteComplete(long recordsAffected, SqlException error)
        {
            try
            {
                // string str = "master: ExecuteComplete ";
                // if (recordsAffected > -1) str = str + " records: " + recordsAffected;
                // if (error != null) str = str + " error: " + error.Message;
                // addLogEventSQL(str);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLMaster_ExecuteComplete: {ex.Message}");
            }
        }

        private void conSQLMaster_WillConnect(string connectionString, string userId, string password, long options)
        {
            try
            {
                // addLogEventSQL("master: WillConnect");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLMaster_WillConnect: {ex.Message}");
            }
        }

        private void conSQLSongs_BeginTransComplete(long transactionLevel)
        {
            try
            {
                addLogEventSQL("song: BeginTransComplete");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLSongs_BeginTransComplete: {ex.Message}");
            }
        }

        private void conSQLSongs_CommitTransComplete()
        {
            try
            {
                addLogEventSQL("song: CommitTransComplete");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLSongs_CommitTransComplete: {ex.Message}");
            }
        }

        private void conSQLSongs_ExecuteComplete(long recordsAffected, SqlException error)
        {
            try
            {
                // string str = "song: ExecuteComplete ";
                // if (recordsAffected > -1) str = str + " records: " + recordsAffected;
                // if (error != null) str = str + " error: " + error.Message;
                // addLogEventSQL(str);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLSongs_ExecuteComplete: {ex.Message}");
            }
        }

        private void conSQLSongs_RollbackTransComplete()
        {
            addLogEventSQL("song: RollbackTransComplete");
        }

        private void conSQLSongs_WillConnect(string connectionString, string userId, string password, long options)
        {
            try
            {
                addLogEventSQL("song: WillConnect");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", $"conSQLSongs_WillConnect: {ex.Message}");
            }
        }

        private void conSQLSongs_WillExecute(string source, CommandType cursorType, long options)
        {
            // addLogEventSQL("song: WillExecute");
        }

        private void addLogEventSQL(string message)
        {
            // To be implemented - logging functionality
        }

        private void ErrorLogWrite(string level, string message)
        {
            // To be implemented - error logging functionality
        }

        public void Dispose()
        {
            conSQLMaster?.Dispose();
            conSQLSongs?.Dispose();
            conSQLStructures?.Dispose();
            conSQLCommercials?.Dispose();
            conSQLNews?.Dispose();
            conSQLPlaylist?.Dispose();
            conSQLAirLog?.Dispose();
            conSQLPlayer?.Dispose();
            conSQLLocal?.Dispose();

            conSQLMasterRemote?.Dispose();
            conSQLSongsRemote?.Dispose();
            conSQLStructuresRemote?.Dispose();
            conSQLCommercialsRemote?.Dispose();
            conSQLNewsRemote?.Dispose();
            conSQLPlaylistRemote?.Dispose();
            conSQLAirLogRemote?.Dispose();
        }
    }
}

