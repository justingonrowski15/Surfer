```csharp
using System;
using System.Collections.Generic;
using System.Data;
using System.DirectoryServices;
using System.Linq;
using System.IO;
using System.Text;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class modComUsers
    {
        public static string[] jobNameArray = new string[13];
        public static string[] permissionArray = new string[13];
        public static string[] userGroupCommandArrayPublic;

        private struct permItem
        {
            public int userID;
            public int permission;
        }

        public static void checkStructureDatabase()
        {
            try
            {
                if (checkSQLDatabase("structure") == false)
                {
                    System.Windows.Forms.MessageBox.Show(
                        Replace(sysCaptions_common_warning[9], "\\n", Environment.NewLine),
                        "42NET",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Error);
                    Environment.Exit(0);
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("COM - ERR", "checkStructureDatabase: " + ex.Message);
            }
        }

        public static bool checkStructureDatabaseLocal()
        {
            try
            {
                if (DirExists(defCommonPath) == false || sFileExist2(defCommonSettingsDatabase) == false)
                {
                    System.Windows.Forms.MessageBox.Show(
                        Replace(sysCaptions_common_warning[10], "\\n", Environment.NewLine),
                        "42NET",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Error);
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                ErrorLogWriteLogin("COM - ERR", "checkStructureDatabaseLocal: " + ex.Message);
                return false;
            }
        }

        public static int GetUserAD(string selUserLogonName, string selUserPassword)
        {
            try
            {
                DirectoryEntry objRootDSE = new DirectoryEntry("LDAP://RootDSE");
                string strDomain = objRootDSE.Properties["defaultNamingContext"].Value.ToString();
                string sDomainADsPath = "LDAP://" + strDomain;

                DirectoryEntry entry = new DirectoryEntry(sDomainADsPath, selUserLogonName, selUserPassword, AuthenticationTypes.Secure);
                DirectorySearcher searcher = new DirectorySearcher(entry);
                searcher.Filter = $"(&(objectClass=user)(sAMAccountName={selUserLogonName}))";
                searcher.PropertiesToLoad.Add("name");

                SearchResult result = searcher.FindOne();
                
                if (result != null)
                {
                    return 1;
                }
                return 0;
            }
            catch (Exception ex)
            {
                if (ex.HResult == -2147023541)
                {
                    return -1;
                }
                ErrorLogWriteLogin("COM - ERR", "GetUserAD: " + ex.Message);
                return 0;
            }
        }

        public static int getUserAuthMode(string login)
        {
            SqlDataReader rs = null;
            try
            {
                string query;
                long[] groupAuthModeArray;
                string userGroupCommand;
                long thisUserGroupID;
                int AnswerValue = 0;

                groupAuthModeArray = getAngleArrayLong_Structures("getUserAuthMode", defTblUserGroups, defUserGroupID, defUserGroupAuthMode);

                query = $"SELECT * FROM {defUserTable} WHERE {defUserLogin} = '{login}' AND {defUserCurrent} = 1";

                using (SqlCommand cmd = new SqlCommand(query, frm42NETDatabase.conSQLStructures))
                {
                    rs = cmd.ExecuteReader();

                    if (rs.HasRows && rs.Read())
                    {
                        currentUserID = Convert.ToInt32(rs[defUserTableID]);
                        currentUser = rs[defUserName].ToString();
                        currentLogin = rs[defUserLogin].ToString();
                        currentUserRadioOwner = Convert.ToInt64(rs[defUserStation]);

                        userGroupCommand = rs[defUserUserGroupCommand].ToString();
                        userGroupCommandArrayPublic = userGroupCommand.Split('|');

                        if (userGroupCommandArrayPublic != null && userGroupCommandArrayPublic.Length > 0)
                        {
                            for (int i = 0; i < userGroupCommandArrayPublic.Length; i++)
                            {
                                thisUserGroupID = checkLongNumeric(userGroupCommandArrayPublic[i]);

                                if (thisUserGroupID > 0)
                                {
                                    if (getAvailableElementLong(groupAuthModeArray, thisUserGroupID) == 1)
                                    {
                                        AnswerValue = 1;
                                        break;
                                    }
                                }
                            }
                        }
                    }
                    else
                    {
                        AnswerValue = -1;
                    }
                }

                return AnswerValue;
            }
            catch (Exception ex)
            {
                if (ex.HResult == -2147023541)
                {
                    return -1;
                }
                ErrorLogWriteLogin("COM - ERR", "getUserAuthMode: " + ex.Message);
                return -1;
            }
            finally
            {
                if (rs != null && !rs.IsClosed)
                    rs.Close();
            }
        }

        public static bool GetUser(string login, string Password)
        {
            SqlDataReader rs = null;
            try
            {
                string query;
                string cLogin;
                string cPassword;
                int AuthModeAnswer;
                int AdAnswer;

                if (checkSQLDatabase("structure") == false)
                {
                    ErrorLogWrite("CATCH-ERR", "Felhasználók: Hálózati vagy Adatbázis probléma!" + Environment.NewLine + " A rendszer adatbázis nem található!");
                    return false;
                }

                cLogin = login.Trim();
                cPassword = Password.Trim();

                AuthModeAnswer = getUserAuthMode(cLogin);

                if (AuthModeAnswer == 1)
                {
                    AdAnswer = GetUserAD(cLogin, cPassword);

                    if (AdAnswer == 1)
                    {
                        return true;
                    }
                    else if (AdAnswer == 0)
                    {
                        return false;
                    }
                }
                else if (AuthModeAnswer == -1)
                {
                    return false;
                }

                if (cPassword.Length < 5)
                {
                    switch (cPassword.Length)
                    {
                        case 4:
                            cPassword = cPassword + "0";
                            break;
                        case 3:
                            cPassword = cPassword + "00";
                            break;
                        case 2:
                            cPassword = cPassword + "000";
                            break;
                        case 1:
                            cPassword = cPassword + "0000";
                            break;
                    }
                }

                query = $"SELECT * FROM {defUserTable} WHERE {defUserLogin} = '{cLogin}' " +
                       $"AND {defUserPassword} = '{EncryptText(cPassword, "password")}' " +
                       $"AND {defUserCurrent} = 1";

                using (SqlCommand cmd = new SqlCommand(query, frm42NETDatabase.conSQLStructures))
                {
                    rs = cmd.ExecuteReader();

                    if (rs.HasRows)
                    {
                        return true;
                    }
                    else
                    {
                        return false;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetUser: " + ex.Message);
                CloseConnection("structure", false);
                return false;
            }
            finally
            {
                if (rs != null && !rs.IsClosed)
                    rs.Close();
            }
        }

        public static bool GetUserInAutoMode(int selRadioID)
        {
            SqlDataReader rs = null;
            try
            {
                string query;
                string cLogin;

                if (checkSQLDatabase("structure") == false)
                {
                    ErrorLogWrite("CATCH-ERR", "Felhasználók: Hálózati vagy Adatbázis probléma!" + Environment.NewLine + " A rendszer adatbázis nem található!");
                    return false;
                }

                cLogin = defAutoLogin.Trim();

                query = $"SELECT * FROM {defUserTable} WHERE {defUserLogin} = '{cLogin}' AND {defUserCurrent} = 1";

                using (SqlCommand cmd = new SqlCommand(query, frm42NETDatabase.conSQLStructures))
                {
                    rs = cmd.ExecuteReader();

                    if (rs.HasRows && rs.Read())
                    {
                        currentUserID = Convert.ToInt32(rs[defUserTableID]);
                        currentUser = rs[defUserName].ToString();
                        currentLogin = rs[defUserLogin].ToString();
                        currentUserRadioOwner = selRadioID;
                        return true;
                    }
                    else
                    {
                        currentUserID = 0;
                        currentUser = "AUTO";
                        currentLogin = "AUTO";
                        currentUserRadioOwner = selRadioID;
                        return false;
                    }
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "GetUserInAutoMode: " + ex.Message);
                CloseConnection("structure", false);
                return false;
            }
            finally
            {
                if (rs != null && !rs.IsClosed)
                    rs.Close();
            }
        }

        public static void loginCurrentUserNow()
        {
            try
            {
                if (checkSQLDatabase("structure") == false)
                {
                    ErrorLogWrite("CATCH-ERR", "Felhasználók: Hálózati vagy Adatbázis probléma!" + Environment.NewLine + " A rendszer adatbázis nem található!");
                    return;
                }

                string query = $@"INSERT INTO {defTblCurrentLogins} 
                    ({defCurrentLoginTime}, {defCurrentLoginUserID}, {defCurrentLoginAppID}, 
                     {defCurrentLoginComputer}, {defCurrentLoginIP}, {defCurrentLoginPort}, 
                     {defCurrentLoginEnvUserName}, {defCurrentLoginEnvDomain}, {defCurrentLoginEnvElse1}, 
                     {defCurrentLoginEnvElse2}, {defCurrentLoginLastActionTime}, {defCurrentLoginLastActionDescription}, 
                     {defCurrentLoginStatus}, {defCurrentLoginAdminAction})
                    VALUES 
                    (@Time, @UserID, @AppID, @Computer, @IP, @Port, @EnvUserName, @EnvDomain, 
                     @EnvElse1, @EnvElse2, @LastActionTime, @LastActionDescription, @Status, @AdminAction);
                    SELECT CAST(SCOPE_IDENTITY() as int)";

                using (SqlCommand cmd = new SqlCommand(query, frm42NETDatabase.conSQLStructures))
                {
                    cmd.Parameters.AddWithValue("@Time", NormalToUnix(DateTime.Now, "loginCurrentUserNow"));
                    cmd.Parameters.AddWithValue("@UserID", currentUserID);
                    cmd.Parameters.AddWithValue("@AppID", defApplicationID);
                    cmd.Parameters.AddWithValue("@Computer", setDatabaseTextFieldNews(Environment.GetEnvironmentVariable("ComputerName"), 99));
                    cmd.Parameters.AddWithValue("@IP", setDatabaseTextFieldNews(getFirstIPAddressFromHost(), 20));
                    cmd.Parameters.AddWithValue("@Port", currentLoginServerPort.Substring(0, Math.Min(4, currentLoginServerPort.Length)));
                    cmd.Parameters.AddWithValue("@EnvUserName", setDatabaseTextFieldNews(Environment.GetEnvironmentVariable("UserName"), 39));
                    cmd.Parameters.AddWithValue("@EnvDomain", setDatabaseTextFieldNews(Environment.GetEnvironmentVariable("UserDomain"), 39));
                    cmd.Parameters.AddWithValue("@EnvElse1", "");
                    cmd.Parameters.AddWithValue("@EnvElse2", "");
                    cmd.Parameters.AddWithValue("@LastActionTime", NormalToUnix(DateTime.Now, "loginCurrentUserNow"));
                    cmd.Parameters.AddWithValue("@LastActionDescription", "");
                    cmd.Parameters.AddWithValue("@Status", 0);
                    cmd.Parameters.AddWithValue("@AdminAction", 0);

                    currentLoginSessionID = Convert.ToInt32(cmd.ExecuteScalar());
                }
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "loginCurrentUserNow: " + ex.Message);
                CloseConnection("structure", false);
            }
        }

        public static void logOutCurrentUserNow()
        {
            try
            {
                executeQuery_SQL("structure", $"DELETE FROM {defTblCurrentLogins} WHERE {defCurrentLoginsTableID} = {currentLoginSessionID}");
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "logOutCurrentUserNow: " + ex.Message);
            }
        }

        public static void requestLogoutFromAdmin(string logoutData)
        {
            try
            {
                AppLogSimple("login_admin_force_logout", 0, logoutData);
            }
            catch (Exception ex)
            {
                ErrorLogWrite("ERR", "requestLogoutFromAdmin: " + ex.Message);
            }
        }

        public static void setPermissionArray()
        {
            FileStream fnum = null;
            try
            {
                string file_name = defCommonDataPath + "permissions.per";
                if (sFileExist(file_name) == false)
                    createPermissionArrayFileOfNotExists();

                permissionArray = new string[13];

                fnum = new FileStream(file_name, FileMode.Open, FileAccess.Read);
                BinaryReader reader = new BinaryReader(fnum);

                int recordSize = System.Runtime.InteropServices.Marshal.SizeOf(typeof(permItem));

                while (fnum.Position < fnum.Length)
                {
                    byte[] buffer = reader.ReadBytes(recordSize);
                    permItem permSor = ByteArrayToStructure<permItem>(buffer);

                    int selJobID = permSor.permission;

                    if (selJobID > 0 && selJobID < 13)
                    {
                        permissionArray[selJobID] = permissionArray[selJobID] + "|" + permSor.userID;
                    }
                }

                reader.Close();
                fnum.Close();
            }
            catch (Exception ex)
            {
                if (fnum != null)
                    fnum.Close();
                ErrorLogWrite("ERR", "readPermissions: " + ex.Message);
            }
        }

        public static void createPermissionArrayFileOfNotExists()
        {
            FileStream fnum = null;
            try
            {
                string file_name = defCommonDataPath + "permissions.per";

                fnum = new FileStream(file_name, FileMode.OpenOrCreate, FileAccess.ReadWrite);
                BinaryWriter writer = new BinaryWriter(fnum);
                BinaryReader reader = new BinaryReader(fnum);

                int recordSize = System.Runtime.InteropServices.Marshal.SizeOf(typeof(permItem));
                long where = fnum.Length / recordSize;

                for (int appID = 1;
