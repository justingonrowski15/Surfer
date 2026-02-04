
using System;
using System.Windows.Forms;
using Microsoft.Data.SqlClient;
using Surfer.Core.LegacyLogic;

namespace Surfer.Core.LegacyLogic
{
    public class LoginLogic
    {
        private int jobID;
        private string build;
        public bool ChkdPassw;
        public int passwTries;
        private bool adminUser;
        private bool adminDebugUser;
        private int loginCheckCounter;

        public LoginLogic()
        {
            jobID = 0;
            build = string.Empty;
            ChkdPassw = false;
            passwTries = 0;
            adminUser = false;
            adminDebugUser = false;
            loginCheckCounter = 0;
        }

        public void Initialize()
        {
            if (!FileExist(INIFileName))
            {
                ErrorMessage("Nincs meg az rendszer inicializáló fájl!" + Environment.NewLine + "Keresse fel a rendszeradminisztrátort!");
                throw new ApplicationException("INI file missing");
            }

            if (!FileExist(INIFileNameAds))
            {
                ErrorMessage("Nincs meg a reklám inicializáló fájl!" + Environment.NewLine + "Keresse fel a rendszeradminisztrátort!");
                throw new ApplicationException("Ads INI file missing");
            }

            jobID = 2;
            build = "Version 1.71112";
            passwTries = 0;
        }

        public bool ProcessLogin(string username, string password)
        {
            adminUser = false;
            adminDebugUser = false;

            if (password == "01101")
            {
                adminUser = true;
            }
            if (password == "0110101")
            {
                adminDebugUser = true;
            }

            if (GetUser(username, password) || adminUser || adminDebugUser)
            {
                return CheckPasswordStep1OK();
            }
            else
            {
                passwTries++;
                if (passwTries >= 4)
                {
                    return false;
                }
                return false;
            }
        }

        private bool GetUser(string username, string password)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(ConnectionString))
                {
                    conn.Open();
                    using (SqlCommand cmd = new SqlCommand("SELECT UserID FROM Users WHERE Username = @Username AND Password = @Password", conn))
                    {
                        cmd.Parameters.AddWithValue("@Username", username);
                        cmd.Parameters.AddWithValue("@Password", password);

                        object result = cmd.ExecuteScalar();
                        if (result != null)
                        {
                            currentUserID = Convert.ToInt32(result);
                            currentLogin = username;
                            currentUser = username;
                            return true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorMessage("Adatbázis hiba: " + ex.Message);
            }
            return false;
        }

        private bool CheckPasswordStep1OK()
        {
            if (ReadPermissions(currentUserID, jobID) == 1 || adminUser || adminDebugUser)
            {
                if (adminUser || adminDebugUser)
                {
                    currentLogin = "Admin";
                    currentUser = "Admin";
                }
                return CheckPasswordOK();
            }
            else
            {
                ErrorMessage("       Nincs jogusultága a program használatához!        " + Environment.NewLine + Environment.NewLine + "Forduljon az rendszer-adminisztrátorhoz!");
                return false;
            }
        }

        private int ReadPermissions(int userId, int jobId)
        {
            try
            {
                using (SqlConnection conn = new SqlConnection(ConnectionString))
                {
                    conn.Open();
                    using (SqlCommand cmd = new SqlCommand("SELECT Permission FROM UserPermissions WHERE UserID = @UserID AND JobID = @JobID", conn))
                    {
                        cmd.Parameters.AddWithValue("@UserID", userId);
                        cmd.Parameters.AddWithValue("@JobID", jobId);

                        object result = cmd.ExecuteScalar();
                        if (result != null)
                        {
                            return Convert.ToInt32(result);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorMessage("Jogosultság ellenőrzési hiba: " + ex.Message);
            }
            return 0;
        }

        private bool CheckPasswordOK()
        {
            ChkdPassw = false;
            return true;
        }

        public bool IncrementLoginCheck()
        {
            loginCheckCounter++;
            if (loginCheckCounter > 10)
            {
                return true;
            }
            return false;
        }

        public void ResetLoginCheck()
        {
            loginCheckCounter = 0;
        }

        private bool FileExist(string fileName)
        {
            return System.IO.File.Exists(fileName);
        }

        private void ErrorMessage(string message)
        {
            MessageBox.Show(message, "Hiba", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        private string INIFileName { get; set; }
        private string INIFileNameAds { get; set; }
        private string ConnectionString { get; set; }
        private int currentUserID { get; set; }
        private string currentLogin { get; set; }
        private string currentUser { get; set; }

        public string Build
        {
            get { return build; }
        }

        public int JobID
        {
            get { return jobID; }
            set { jobID = value; }
        }
    }
}

