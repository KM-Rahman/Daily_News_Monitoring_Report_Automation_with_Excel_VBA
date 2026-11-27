Attribute VB_Name = "HyperlinkFunctions"

Function GetURL(rng As Range) As String

    On Error GoTo NoLink

    If rng.Hyperlinks.Count > 0 Then
        GetURL = rng.Hyperlinks(1).Address
    Else
        GetURL = ""
    End If

    Exit Function

NoLink:
    GetURL = ""

End Function

