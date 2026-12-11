Attribute VB_Name = "modAlign"
'==============================================================================
' Ideacon Tools - AUSRICHTEN, GRÖSSE, STRECKEN
' Referenz ist immer das ZULETZT markierte Objekt.
'==============================================================================
Option Explicit

Public Enum AlignMode
    amLeft = 1
    amCenter = 2
    amRight = 3
    amTop = 4
    amMiddle = 5
    amBottom = 6
End Enum

Public Enum SizeMode
    szSameHeight = 1
    szSameWidth = 2
    szSameSize = 3
    szWidthAsHeight = 4
    szHeightAsWidth = 5
End Enum

Public Enum StretchMode
    stLeft = 1
    stRight = 2
    stTop = 3
    stBottom = 4
End Enum

'------------------------------------------------------------------------------
' AUSRICHTEN an der Referenz (anders als PowerPoint: nicht am äußersten Objekt)
'------------------------------------------------------------------------------
Public Sub AlignToReference(ByVal mode As AlignMode)
    Dim sr As ShapeRange, ref As Shape, shp As Shape
    Dim i As Long

    Set sr = GetSelection(2)
    If sr Is Nothing Then Exit Sub
    BeginUndo

    Set ref = sr(sr.Count)
    For i = 1 To sr.Count - 1
        Set shp = sr(i)
        Select Case mode
            Case amLeft:   shp.Left = ref.Left
            Case amCenter: shp.Left = ref.Left + (ref.Width - shp.Width) / 2
            Case amRight:  shp.Left = ref.Left + ref.Width - shp.Width
            Case amTop:    shp.Top = ref.Top
            Case amMiddle: shp.Top = ref.Top + (ref.Height - shp.Height) / 2
            Case amBottom: shp.Top = ref.Top + ref.Height - shp.Height
        End Select
    Next i
End Sub

'------------------------------------------------------------------------------
' GRÖSSE
'   Gleiche Höhe / Breite: respektiert "Seitenverhältnis sperren" -> Bilder
'                          werden nicht verzerrt.
'   Gleiche Größe:         erzwingt Breite UND Höhe der Referenz (verzerrt Bilder!).
'   Breite = Höhe / Höhe = Breite: wirkt auf jedes markierte Objekt einzeln.
'------------------------------------------------------------------------------
Public Sub ApplySize(ByVal mode As SizeMode)
    Dim sr As ShapeRange, ref As Shape, shp As Shape
    Dim i As Long

    Select Case mode
        Case szWidthAsHeight, szHeightAsWidth
            Set sr = GetSelection(1)
            If sr Is Nothing Then Exit Sub
            BeginUndo
            For i = 1 To sr.Count
                Set shp = sr(i)
                If mode = szWidthAsHeight Then
                    SetSize shp, newWidth:=shp.Height
                Else
                    SetSize shp, newHeight:=shp.Width
                End If
            Next i

        Case Else
            Set sr = GetSelection(2)
            If sr Is Nothing Then Exit Sub
            BeginUndo
            Set ref = sr(sr.Count)
            For i = 1 To sr.Count - 1
                Set shp = sr(i)
                Select Case mode
                    Case szSameHeight: shp.Height = ref.Height
                    Case szSameWidth:  shp.Width = ref.Width
                    Case szSameSize:   SetSize shp, ref.Width, ref.Height
                End Select
            Next i
    End Select
End Sub

'------------------------------------------------------------------------------
' STRECKEN: zieht eine Kante aller Objekte bis zur gleichen Kante der Referenz.
' Die gegenüberliegende Kante bleibt stehen.
'------------------------------------------------------------------------------
Public Sub StretchToReference(ByVal mode As StretchMode)
    Dim sr As ShapeRange, ref As Shape, shp As Shape
    Dim i As Long, edge As Single, opposite As Single, skipped As Long

    Set sr = GetSelection(2)
    If sr Is Nothing Then Exit Sub
    BeginUndo

    Set ref = sr(sr.Count)
    For i = 1 To sr.Count - 1
        Set shp = sr(i)
        Select Case mode
            Case stLeft
                edge = ref.Left
                opposite = shp.Left + shp.Width
                If opposite > edge Then
                    SetSize shp, newWidth:=opposite - edge
                    shp.Left = edge
                Else
                    skipped = skipped + 1
                End If

            Case stRight
                edge = ref.Left + ref.Width
                If edge > shp.Left Then
                    SetSize shp, newWidth:=edge - shp.Left
                Else
                    skipped = skipped + 1
                End If

            Case stTop
                edge = ref.Top
                opposite = shp.Top + shp.Height
                If opposite > edge Then
                    SetSize shp, newHeight:=opposite - edge
                    shp.Top = edge
                Else
                    skipped = skipped + 1
                End If

            Case stBottom
                edge = ref.Top + ref.Height
                If edge > shp.Top Then
                    SetSize shp, newHeight:=edge - shp.Top
                Else
                    skipped = skipped + 1
                End If
        End Select
    Next i

    If skipped > 0 Then
        MsgBox skipped & " Objekt(e) lagen auf der falschen Seite der Referenz und wurden nicht verändert.", _
               vbInformation, APP_NAME
    End If
End Sub
