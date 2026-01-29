Based on the VB6 code provided, I'll convert this to clean C# for .NET 9. This is a complex Media Asset Management metadata form with extensive UI logic. I'll focus on extracting the business logic and data operations while maintaining Hungarian comments.

```csharp
using System;
using System.Data;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Data.SqlClient;
using System.Drawing;

namespace Surfer.Core.LegacyLogic
{
    // Metadata form alap osztály - Media Asset Management
    public class MetaDataFormLogic
    {
        // Flag típusok: D=Dal, S=Szignál, C=CLX, V=Voice, R=Reklám
        private string _metaDataFlagIs;
        private long _metaDataActualID_Song;
        private long _metaDataActualID_Song_DataID;
        private long _metaDataActualID_Jingle;
        private long _metaDataActualID_CLX;
        private long _metaDataActualID_Voice;
        private long _metaDataActualID_Ads;
        private string _metaDataTableIs;
        private bool _metaDataAddNew;
        private bool _extIDProblem;
        
        private string _selectedDatabaseEdit;
        private int _selectedDatabaseCBO;
        
        // Rádió tulajdonos ID-k
        private long[] _metaDataRadioOwnerIs = new long[6];
        
        // Constructor
        public MetaDataFormLogic()
        {
            _metaDataFlagIs = string.Empty;
            _metaDataTableIs = string.Empty;
            _extIDProblem = false;
        }

        // Külső ID ellenőrzés létező adatokkal szemben
        public void CheckExistingExtID(string selExtID, long thisDataID_Song, long thisDataID_Jingle, 
            string[] extIDArray_Songs, string[] extIDArray_Jingles)
        {
            try
            {
                bool existingValueFound = false;
                
                // Dalok ellenőrzése
                if (extIDArray_Songs != null)
                {
                    for (int i = 0; i < extIDArray_Songs.Length; i++)
                    {
                        if (i != thisDataID_Song)
                        {
                            string thisValue = extIDArray_Songs[i]?.Trim().ToLower();
                            if (thisValue == selExtID.ToLower())
                            {
                                existingValueFound = true;
                                break;
                            }
                        }
                    }
                }

                // Szignálok ellenőrzése
                if (!existingValueFound && extIDArray_Jingles != null)
                {
                    for (int i = 0; i < extIDArray_Jingles.Length; i++)
                    {
                        if (i != thisDataID_Jingle)
                        {
                            string thisValue = extIDArray_Jingles[i]?.Trim().ToLower();
                            if (thisValue == selExtID.ToLower())
                            {
                                existingValueFound = true;
                                break;
                            }
                        }
                    }
                }

                if (existingValueFound)
                {
                    _extIDProblem = true;
                    throw new InvalidOperationException($"Már foglalt külső ID: {selExtID}");
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"checkExistingExtID hiba: {ex.Message}", ex);
            }
        }

        // Új metadata külső adat hozzáadása
        public long AddNewMetaDataForeignData(string dataType, string newValue, string connectionString)
        {
            try
            {
                string tableName = GetTableNameForDataType(dataType);
                if (string.IsNullOrEmpty(tableName))
                    return 0;

                using (var connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    
                    string sql = $@"
                        INSERT INTO {tableName} (Title) 
                        VALUES (@Title);
                        SELECT CAST(SCOPE_IDENTITY() AS bigint);";

                    using (var command = new SqlCommand(sql, connection))
                    {
                        command.Parameters.AddWithValue("@Title", newValue);
                        object result = command.ExecuteScalar();
                        return result != null ? Convert.ToInt64(result) : 0;
                    }
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"AddNewMetaDataForeignData hiba ({dataType}): {ex.Message}", ex);
            }
        }

        // Táblázat név meghatározása adat típus alapján
        private string GetTableNameForDataType(string dataType)
        {
            return dataType switch
            {
                "00_Language" => "MetaDataLanguage",
                "00_Performer1" or "00_Performer2" or "00_Performer3" => "MetaDataPerformer",
                "00_Album" => "MetaDataMedia",
                "00_Publisher" => "MetaDataPublisher",
                "00_Author1" or "00_Author2" or "00_Author3" => "MetaDataAuthor",
                "01_Genre" => "MetaDataGenre",
                "02_Contributor" => "MetaDataContributor",
                "03_Source" => "MetaDataSource",
                "03_SourceHolder" => "MetaDataSourceHolder",
                "03_Quality" => "MetaDataQuality",
                "05_ContactType" => "MetaDataContactType",
                "05_OriginPlace" => "MetaDataOriginPlace",
                "05_OriginTime" => "MetaDataOriginTime",
                "05_Rights" => "MetaDataRights",
                "05_PermissionInternal" => "MetaDataPermissionInternal",
                "05_PermissionExternal" => "MetaDataPermissionExternal",
                "07_Style" => "MetaDataSongStyle",
                "07_Tempo" => "MetaDataSongTempo",
                _ => string.Empty
            };
        }

        // Dal metadata mentése
        public bool SaveSongMetaData(SongMetaData metaData, string connectionString)
        {
            try
            {
                using (var connection = new SqlConnection(connectionString))
                {
                    connection.Open();

                    string sql = metaData.ID > 0 
                        ? BuildUpdateSongQuery() 
                        : BuildInsertSongQuery();

                    using (var command = new SqlCommand(sql, connection))
                    {
                        AddSongParameters(command, metaData);
                        
                        if (metaData.ID > 0)
                        {
                            command.Parameters.AddWithValue("@ID", metaData.ID);
                            command.ExecuteNonQuery();
                        }
                        else
                        {
                            object result = command.ExecuteScalar();
                            metaData.ID = result != null ? Convert.ToInt64(result) : 0;
                        }
                        
                        return metaData.ID > 0;
                    }
                }
            }
            catch (Exception ex)
            {
                throw new Exception($"SaveSongMetaData hiba: {ex.Message}", ex);
            }
        }

        private string BuildInsertSongQuery()
        {
            return @"
                INSERT INTO Songs (
                    Title, TitleTranslated, AlternativeTitle, ItemTitle, Version,
                    ExtID, OpusNr, Classification, LanguageID, OriginType,
                    Ages, MttvPublicService, OwnProduction, ProgramType,
                    Performer1ID, Performer2ID, Performer3ID, Collab1, Collab2,
                    PerformanceMode, AdditionalPerformers, AdditionalAuthors,
                    AlbumID, TrackNr, Year, Month, PublisherID,
                    Author1ID, Author2ID, Author3ID, AuthorRole,
                    FirstDay, LastDay, DayOfDeletion,
                    CreatedDate, CreatedUser, ModifiedDate, ModifiedUser
                ) VALUES (
                    @Title, @TitleTranslated, @AlternativeTitle, @ItemTitle, @Version,
                    @ExtID, @OpusNr, @Classification, @LanguageID, @OriginType,
                    @Ages, @MttvPublicService, @OwnProduction, @ProgramType,
                    @Performer1ID, @Performer2ID, @Performer3ID, @Collab1, @Collab2,
                    @PerformanceMode, @AdditionalPerformers, @AdditionalAuthors,
                    @AlbumID, @TrackNr, @Year, @Month, @PublisherID,
                    @Author1ID, @Author2ID, @Author3ID, @AuthorRole,
                    @FirstDay, @LastDay, @DayOfDeletion,
                    GETDATE(), @CreatedUser, GETDATE(), @ModifiedUser
                );
                SELECT CAST(SCOPE_IDENTITY() AS bigint);";
        }

        private string BuildUpdateSongQuery()
        {
            return @"
                UPDATE Songs SET
                    Title = @Title, TitleTranslated = @TitleTranslated,
                    AlternativeTitle = @AlternativeTitle, ItemTitle = @ItemTitle,
                    Version = @Version, ExtID = @ExtID, OpusNr = @OpusNr,
                    Classification = @Classification, LanguageID = @LanguageID,
                    OriginType = @OriginType, Ages = @Ages,
                    MttvPublicService = @MttvPublicService, OwnProduction = @OwnProduction,
                    ProgramType = @ProgramType, Performer1ID = @Performer1ID,
                    Performer2ID = @Performer2ID, Performer3ID = @Performer3ID,
                    Collab1 = @Collab1, Collab2 = @Collab2,
                    PerformanceMode = @PerformanceMode, AdditionalPerformers = @AdditionalPerformers,
                    AdditionalAuthors = @AdditionalAuthors, AlbumID = @AlbumID,
                    TrackNr = @TrackNr, Year = @Year, Month = @Month,
                    PublisherID = @PublisherID, Author1ID = @Author1ID,
                    Author2ID = @Author2ID, Author3ID = @Author3ID,
                    AuthorRole = @AuthorRole, FirstDay = @FirstDay,
                    LastDay = @LastDay, DayOfDeletion = @DayOfDeletion,
                    ModifiedDate = GETDATE(), ModifiedUser = @ModifiedUser
                WHERE ID = @ID";
        }

        private void AddSongParameters(SqlCommand command, SongMetaData metaData)
        {
            command.Parameters.AddWithValue("@Title", metaData.Title ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@TitleTranslated", metaData.TitleTranslated ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@AlternativeTitle", metaData.AlternativeTitle ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@ItemTitle", metaData.ItemTitle ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@Version", metaData.Version ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@ExtID", metaData.ExtID ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@OpusNr", metaData.OpusNr ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@Classification", metaData.Classification);
            command.Parameters.AddWithValue("@LanguageID", metaData.LanguageID > 0 ? metaData.LanguageID : DBNull.Value);
            command.Parameters.AddWithValue("@OriginType", metaData.OriginType);
            command.Parameters.AddWithValue("@Ages", metaData.Ages);
            command.Parameters.AddWithValue("@MttvPublicService", metaData.MttvPublicService);
            command.Parameters.AddWithValue("@OwnProduction", metaData.OwnProduction);
            command.Parameters.AddWithValue("@ProgramType", metaData.ProgramType);
            command.Parameters.AddWithValue("@Performer1ID", metaData.Performer1ID > 0 ? metaData.Performer1ID : DBNull.Value);
            command.Parameters.AddWithValue("@Performer2ID", metaData.Performer2ID > 0 ? metaData.Performer2ID : DBNull.Value);
            command.Parameters.AddWithValue("@Performer3ID", metaData.Performer3ID > 0 ? metaData.Performer3ID : DBNull.Value);
            command.Parameters.AddWithValue("@Collab1", metaData.Collab1 ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@Collab2", metaData.Collab2 ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@PerformanceMode", metaData.PerformanceMode ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@AdditionalPerformers", metaData.AdditionalPerformers ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@AdditionalAuthors", metaData.AdditionalAuthors ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@AlbumID", metaData.AlbumID > 0 ? metaData.AlbumID : DBNull.Value);
            command.Parameters.AddWithValue("@TrackNr", metaData.TrackNr ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@Year", metaData.Year ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@Month", metaData.Month ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@PublisherID", metaData.PublisherID > 0 ? metaData.PublisherID : DBNull.Value);
            command.Parameters.AddWithValue("@Author1ID", metaData.Author1ID > 0 ? metaData.Author1ID : DBNull.Value);
            command.Parameters.AddWithValue("@Author2ID", metaData.Author2ID > 0 ? metaData.Author2ID : DBNull.Value);
            command.Parameters.AddWithValue("@Author3ID", metaData.Author3ID > 0 ? metaData.Author3ID : DBNull.Value);
            command.Parameters.AddWithValue("@AuthorRole", metaData.AuthorRole ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@FirstDay", metaData.FirstDay.HasValue ? metaData.FirstDay.Value : DBNull.Value);
            command.Parameters.AddWithValue("@LastDay", metaData.LastDay.HasValue ? metaData.LastDay.Value : DBNull.Value);
            command.Parameters.AddWithValue("@DayOfDeletion", metaData.DayOfDeletion.HasValue ? metaData.DayOfDeletion.Value : DBNull.Value);
            command.Parameters.AddWithValue("@CreatedUser", metaData.CreatedUser ?? (object)DBNull.Value);
            command.Parameters.AddWithValue("@ModifiedUser", metaData.ModifiedUser ?? (object)DBNull.Value);
        }

        // Dal metadata betöltése
        public SongMetaData LoadSongMetaData(long songID, string connectionString)
        {
            try
            {
                using (var connection =
