Attribute VB_Name = "modPosition"
'==============================================================================
' Ideacon Tools - POSITION und ABSTAND
'==============================================================================
Option Explicit

Public Enum StapleDir
    sdDown = 1
    sdUp = 2
    sdRight = 3
    sdLeft = 4
End Enum

'------------------------------------------------------------------------------
' ANHEFTEN: setzt die Objekte in MARKIERUNGSREIHENFOLGE lückenlos aneinander.
' Das zuerst markierte Objekt bleibt stehen.
'------------------------------------------------------------------------------
Public Sub StapleShapes(ByVal direction As StapleDir)
    Dim sr As ShapeRange, prev As Shape, shp As Shape
    Dim i As Long

    Set sr = GetSelection(2)
    If sr Is Nothing Then Exit Sub
    BeginUndo

    For i = 2 To sr.Count
        Set prev = sr(i - 1)
        Set shp = sr(i)
        Select Case direction
            Case sdDown:  shp.Top = prev.Top + prev.Height
            Case sdUp:    shp.Top = prev.Top - shp.Height
            Case sdRight: shp.Left = prev.Left + prev.Width
            Case sdLeft:  shp.Left = prev.Left - shp.Width
        End Select
    Next i
End Sub

'------------------------------------------------------------------------------
' GLEICHE ABSTÄNDE: ordnet die Objekte nach ihrer Lage (links->rechts bzw.
' oben->unten) und setzt zwischen allen exakt den Abstand aus dem Feld
' "Abstand (mm)". Das erste Objekt bleibt stehen.
'------------------------------------------------------------------------------
Public Sub DistributeWithGap(ByVal horizontal As Boolean)
    Dim sr As ShapeRange, prev As Shape, shp As Shape
    Dim order() As Long
    Dim i As Long, gap As Single

    Set sr = GetSelection(2)
    If sr Is Nothing Then Exit Sub
    BeginUndo

    gap = MmToPt(GetGapMm())
    order = SortedIndices(sr, horizontal)

    For i = 2 To sr.Count
        Set prev = sr(order(i - 1))
        Set shp = sr(order(i))
        If horizontal Then
            shp.Left = prev.Left + prev.Width + gap
        Else
            shp.Top = prev.Top + prev.Height + gap
        End If
    Next i
End Sub

' Indizes der ShapeRange, sortiert nach Left (bzw. Top). Einfacher Insertion Sort.
Private Function SortedIndices(ByVal sr As ShapeRange, ByVal byLeft As Boolean) As Long()
    Dim idx() As Long
    Dim i As Long, j As Long, cur As Long

    ReDim idx(1 To sr.Count)
    For i = 1 To sr.Count
        idx(i) = i
    Next i

    For i = 2 To sr.Count
        cur = idx(i)
        j = i - 1
        Do While j >= 1
            If Not ComesAfter(sr(idx(j)), sr(cur), byLeft) Then Exit Do
            idx(j + 1) = idx(j)
            j = j - 1
        Loop
        idx(j + 1) = cur
    Next i

    SortedIndices = idx
End Function

Private Function ComesAfter(ByVal a As Shape, ByVal b As Shape, ByVal byLeft As Boolean) As Boolean
    If byLeft Then
        If a.Left <> b.Left Then ComesAfter = (a.Left > b.Left) Else ComesAfter = (a.Top > b.Top)
    Else
        If a.Top <> b.Top Then ComesAfter = (a.Top > b.Top) Else ComesAfter = (a.Left > b.Left)
    End If
End Function

'------------------------------------------------------------------------------
' TAUSCHEN: vertauscht die Positionen von genau zwei Objekten -
' wahlweise nach der linken oberen Ecke oder nach dem Mittelpunkt.
'------------------------------------------------------------------------------
Public Sub SwapPositions(ByVal byCenter As Boolean)
    Dim sr As ShapeRange, a As Shape, b As Shape
    Dim x1 As Single, y1 As Single, x2 As Single, y2 As Single

    Set sr = GetSelection(2)
    If sr Is Nothing Then Exit Sub
    If sr.Count <> 2 Then
        MsgBox "Bitte genau zwei Objekte markieren.", vbInformation, APP_NAME
        Exit Sub
    End If
    BeginUndo

    Set a = sr(1)
    Set b = sr(2)

    If byCenter Then
        x1 = a.Left + a.Width / 2:  y1 = a.Top + a.Height / 2
        x2 = b.Left + b.Width / 2:  y2 = b.Top + b.Height / 2
        a.Left = x2 - a.Width / 2:  a.Top = y2 - a.Height / 2
        b.Left = x1 - b.Width / 2:  b.Top = y1 - b.Height / 2
    Else
        x1 = a.Left: y1 = a.Top
        a.Left = b.Left: a.Top = b.Top
        b.Left = x1:     b.Top = y1
    End If
End Sub

'------------------------------------------------------------------------------
' KLONEN: erzeugt eine exakte Kopie an derselben Position (liegt obenauf und
' ist danach markiert). Praktisch z.B. für Kreispfeile.
'------------------------------------------------------------------------------
Public Sub CloneInPlace()
    Dim sr As ShapeRange, shp As Shape, dup As ShapeRange
    Dim clones As Collection, c As Variant
    Dim i As Long, first As Boolean

    Set sr = GetSelection(1)
    If sr Is Nothing Then Exit Sub
    BeginUndo

    Set clones = New Collection
    For i = 1 To sr.Count
        Set shp = sr(i)
        Set dup = shp.Duplicate
        dup.Left = shp.Left
        dup.Top = shp.Top
        clones.Add dup(1)
    Next i

    first = True
    For Each c In clones
        c.Select IIf(first, msoTrue, msoFalse)
        first = False
    Next c
End Sub
