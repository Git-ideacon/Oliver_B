Attribute VB_Name = "modSelect"
'==============================================================================
' Ideacon Tools - AUSWÄHLEN
' Markiert auf der aktuellen Folie alle passenden Objekte.
'==============================================================================
Option Explicit

Public Enum SelectMode
    slSameType = 1
    slSameColor = 2
    slTextBoxes = 3
End Enum

Public Sub SelectSimilar(ByVal mode As SelectMode)
    Dim sld As Object, sr As ShapeRange, ref As Shape, shp As Shape
    Dim refColor As Long, shpColor As Long
    Dim hits() As Variant, n As Long, i As Long, match As Boolean

    Set sld = CurrentSlide()
    If sld Is Nothing Then Exit Sub

    If mode <> slTextBoxes Then
        Set sr = GetSelection(1)
        If sr Is Nothing Then Exit Sub
        Set ref = sr(sr.Count)
        If mode = slSameColor Then
            If Not TryGetFillColor(ref, refColor) Then
                MsgBox "Das markierte Objekt hat keine einfarbige Füllung.", vbInformation, APP_NAME
                Exit Sub
            End If
        End If
    End If

    ReDim hits(0 To sld.Shapes.Count - 1)
    For i = 1 To sld.Shapes.Count
        Set shp = sld.Shapes(i)
        match = False
        If shp.Visible = msoTrue Then
            Select Case mode
                Case slSameType
                    match = (shp.Type = ref.Type)
                    If match And ref.Type = msoAutoShape Then match = (shp.AutoShapeType = ref.AutoShapeType)
                Case slSameColor
                    If TryGetFillColor(shp, shpColor) Then match = (shpColor = refColor)
                Case slTextBoxes
                    match = (shp.Type = msoTextBox)
            End Select
        End If
        If match Then
            hits(n) = i
            n = n + 1
        End If
    Next i

    If n = 0 Then
        MsgBox "Keine passenden Objekte auf dieser Folie gefunden.", vbInformation, APP_NAME
        Exit Sub
    End If

    ReDim Preserve hits(0 To n - 1)
    sld.Shapes.Range(hits).Select
End Sub

' Aktuelle Folie (auch Layout/Master in der Masteransicht), sonst Nothing.
Private Function CurrentSlide() As Object
    On Error Resume Next
    Set CurrentSlide = ActiveWindow.View.Slide
    On Error GoTo 0
    If CurrentSlide Is Nothing Then
        MsgBox "Bitte in der Normalansicht eine Folie öffnen.", vbInformation, APP_NAME
    End If
End Function

' Liefert die Füllfarbe, wenn das Objekt eine sichtbare einfarbige Füllung hat.
Private Function TryGetFillColor(ByVal shp As Shape, ByRef color As Long) As Boolean
    On Error GoTo NoFill
    If shp.Fill.Visible <> msoTrue Then Exit Function
    If shp.Fill.Type <> msoFillSolid Then Exit Function
    color = shp.Fill.ForeColor.RGB
    TryGetFillColor = True
    Exit Function
NoFill:
End Function
