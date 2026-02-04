

Module modComFunctions_SocialMedia

    Public GLOBAL_PROPERTY_YOUTUBE_CATEGORY As New System.Collections.Generic.List(Of CLASS_PROPERTY_YOUTUBE_CATEGORIES)()

    Public Class CLASS_PROPERTY_YOUTUBE_CATEGORIES
        Public Property PROPERTY_YOUTUBE_CATEGORY_ID As Long
        Public Property PROPERTY_YOUTUBE_CATEGORY_KEY As String
        Public Property PROPERTY_YOUTUBE_CATEGORY_ENGLISH As String
        Public Property PROPERTY_YOUTUBE_CATEGORY_HUNGARIAN As String
    End Class

    Private Sub AddThisYouTubeCategory(ByVal selID As Long, ByVal selKey As String,
                                      ByVal selTitleEnglish As String, ByVal selTitleHungaryan As String)
        Try
            Dim LOCAL_OBJ As CLASS_PROPERTY_YOUTUBE_CATEGORIES = New CLASS_PROPERTY_YOUTUBE_CATEGORIES()

            With LOCAL_OBJ
                .PROPERTY_YOUTUBE_CATEGORY_ID = selID
                .PROPERTY_YOUTUBE_CATEGORY_KEY = selKey
                .PROPERTY_YOUTUBE_CATEGORY_ENGLISH = selTitleEnglish
                .PROPERTY_YOUTUBE_CATEGORY_HUNGARIAN = selTitleHungaryan

                GLOBAL_PROPERTY_YOUTUBE_CATEGORY.Add(LOCAL_OBJ)
            End With

        Catch ex As Exception
            clsComLog.ErrorLogWrite("", "AddThisRadioToListbox: " & ex.ToString)
        End Try
    End Sub

    Public Sub createYouTubeCategoryList()
        Try

            'http://gdata.youtube.com/schemas/2007/categories.cat?hl=en
            'http://gdata.youtube.com/schemas/2007/categories.cat?hl=hu


            AddThisYouTubeCategory(1, "Film", "Film & Animation", "Film és animáció")
            AddThisYouTubeCategory(2, "Autos", "Autos & Vehicles", "Autók és más járművek")
            AddThisYouTubeCategory(3, "Music", "Music", "Zene")
            AddThisYouTubeCategory(4, "Animals", "Pets & Animals", "Házi és egyéb állatok")
            AddThisYouTubeCategory(5, "Sports", "Sports", "Sport")
            AddThisYouTubeCategory(6, "Shortmov", "Short Movies", "Rövidfilmek")
            AddThisYouTubeCategory(7, "Travel", "Travel & Events", "Utazás és események")
            AddThisYouTubeCategory(8, "Games", "Gaming", "Játék")
            AddThisYouTubeCategory(9, "Videoblog", "Videoblogging", "Videoblogolás")
            AddThisYouTubeCategory(10, "People", "People & Blogs", "Emberek és blogok")

            AddThisYouTubeCategory(11, "Comedy", "Comedy", "Humor")
            AddThisYouTubeCategory(12, "Entertainment", "Entertainment", "Szórakozás")
            AddThisYouTubeCategory(13, "News", "News & Politics", "Hírek és politika")
            AddThisYouTubeCategory(14, "Howto", "Howto & Style", "Útmutatók és stí­lus")
            AddThisYouTubeCategory(15, "Education", "Education", "Oktatás")
            AddThisYouTubeCategory(16, "Tech", "Science & Technology", "Tudomány és technika")
            AddThisYouTubeCategory(17, "Nonprofit", "Nonprofits & Activism", "Nonprofit szervezetek és aktivisták")
            AddThisYouTubeCategory(18, "Movies", "Movies", "Filmek")
            AddThisYouTubeCategory(19, "Movies_anime_animation", "Anime/Animation", "Anime/animációs film")
            AddThisYouTubeCategory(20, "Movies_action_adventure", "Action/Adventure", "Akció/kaland")

            AddThisYouTubeCategory(21, "Movies_classics", "Classics", "Film klasszikusok")
            AddThisYouTubeCategory(22, "Movies_comedy", "Comedy", "Film Humor")
            AddThisYouTubeCategory(23, "Movies_documentary", "Documentary", "Dokumentumfilm")
            AddThisYouTubeCategory(24, "Movies_drama", "Drama", "Dráma")
            AddThisYouTubeCategory(25, "Movies_family", "Family", "Családi filmek")
            AddThisYouTubeCategory(26, "Movies_foreign", "Foreign", "Külföldi filmek")
            AddThisYouTubeCategory(27, "Movies_horror", "Horror", "Horror")
            AddThisYouTubeCategory(28, "Movies_sci_fi_fantasy", "Sci-Fi/Fantasy", "Sci-fi/fantasy")
            AddThisYouTubeCategory(29, "Movies_thriller", "Thriller", "Thriller")
            AddThisYouTubeCategory(30, "Movies_shorts", "Shorts", "Rövidfilmek")

            AddThisYouTubeCategory(31, "Shows", "Shows", "Műsorok")
            AddThisYouTubeCategory(32, "Trailers", "Trailers", "Előzetesek")


        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "createYouTubeCategoryList: " & ex.ToString)
        End Try
    End Sub

    Public Function getSocialMediaCboItemValue(cbo As ComboBox) As Integer
        Dim intReturnValue As Integer = 0

        Try
            With cbo
                If .SelectedIndex <> -1 Then
                    intReturnValue = CType(.SelectedItem, clsComDescriptionPair).Value()
                End If
            End With

            Return intReturnValue

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "getSocialMediaCboItemValue: " & ex.ToString)
            Return 0
        End Try
    End Function

    Public Sub FillCboYouTubeCategories(cbo As ComboBox)
        Try
            Dim LOCAL_OBJ As CLASS_PROPERTY_YOUTUBE_CATEGORIES = New CLASS_PROPERTY_YOUTUBE_CATEGORIES

            With cbo
                Select Case defSelectedLanguageCode
                    Case "en"
                        For Each LOCAL_OBJ In GLOBAL_PROPERTY_YOUTUBE_CATEGORY
                            AddListBoxElementToComboBox(cbo, LOCAL_OBJ.PROPERTY_YOUTUBE_CATEGORY_ID, LOCAL_OBJ.PROPERTY_YOUTUBE_CATEGORY_ENGLISH)
                        Next
                    Case "hu"
                        For Each LOCAL_OBJ In GLOBAL_PROPERTY_YOUTUBE_CATEGORY
                            AddListBoxElementToComboBox(cbo, LOCAL_OBJ.PROPERTY_YOUTUBE_CATEGORY_ID, LOCAL_OBJ.PROPERTY_YOUTUBE_CATEGORY_HUNGARIAN)
                        Next
                End Select
            End With

        Catch ex As Exception
            Call clsComLog.ErrorLogWrite("ERR", "FillCboYouTubeCategories: " & ex.ToString)
        End Try
    End Sub


    


End Module
