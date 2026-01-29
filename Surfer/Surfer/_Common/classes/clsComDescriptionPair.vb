Public Class clsComDescriptionPair
    Public Value As Object
    Public Description As String

    Public Sub New(ByVal NewValue As Object, ByVal NewDescription As String)
        Value = NewValue
        Description = NewDescription
    End Sub

    Public Overrides Function ToString() As String
        Return Description
    End Function
End Class

Public Class clsComListBoxObjectPair
    Public strType As String
    Public ucObject As UserControl

    Public Sub New(ByVal newObject As UserControl, ByVal newType As String)
        ucObject = newObject
        strType = newType
    End Sub
End Class

Public Class clsComUserControlListBox
    Public ucUserControl As UserControl

    Public Sub New(ByVal newObject As UserControl)
        ucUserControl = newObject
    End Sub
End Class
