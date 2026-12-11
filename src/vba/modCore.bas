Attribute VB_Name = "modCore"
'==============================================================================
' Ideacon Tools - Kernfunktionen
' Gemeinsame Hilfsfunktionen: Markierung lesen, Einheiten, Einstellungen, Undo.
'==============================================================================
Option Explicit

Public Const APP_NAME As String = "Ideacon Tools"
Public Const APP_VERSION As String = "0.1.0"
Public Const APP_REGKEY As String = "IdeaconTools"

Public Const PT_PER_MM As Double = 2.83464566929134   ' 72 pt / 25,4 mm

'------------------------------------------------------------------------------
' Liefert die markierten Objekte in MARKIERUNGSREIHENFOLGE.
' Konvention: das ZULETZT markierte Objekt (sr(sr.Count)) ist die Referenz.
' Gibt Nothing zurueck (und zeigt einen Hinweis), wenn zu wenig markiert ist.
'------------------------------------------------------------------------------
Public Function GetSelection(ByVal minCount As Long) As ShapeRange
    Dim sel As Selection
    Dim sr As ShapeRange

    Set GetSelection = Nothing

    On Error Resume Next
    Set sel = ActiveWindow.Selection
    On Error GoTo 0
    If sel Is Nothing Then GoTo NotEnough

    If sel.Type <> ppSelectionShapes And sel.Type <> ppSelectionText Then GoTo NotEnough

    If sel.HasChildShapeRange Then
        Set sr = sel.ChildShapeRange      ' Objekte innerhalb einer Gruppe
    Else
        Set sr = sel.ShapeRange
    End If

    If sr.Count < minCount Then GoTo NotEnough

    Set GetSelection = sr
    Exit Function

NotEnough:
    If minCount <= 1 Then
        MsgBox "Bitte zuerst mindestens ein Objekt markieren.", vbInformation, APP_NAME
    Else
        MsgBox "Bitte mindestens " & minCount & " Objekte markieren." & vbCrLf & vbCrLf & _
               "Das ZULETZT markierte Objekt ist die Referenz.", vbInformation, APP_NAME
    End If
End Function

'------------------------------------------------------------------------------
' Fasst alle folgenden Aenderungen zu EINEM Rueckgaengig-Schritt (Strg+Z) zusammen.
'------------------------------------------------------------------------------
Public Sub BeginUndo()
    On Error Resume Next
    Application.StartNewUndoEntry
End Sub

'------------------------------------------------------------------------------
' Setzt Breite und/oder Hoehe, ohne dass "Seitenverhaeltnis sperren" stoert.
' Ein Wert < 0 bedeutet: diese Dimension nicht aendern.
'------------------------------------------------------------------------------
Public Sub SetSize(ByVal shp As Shape, _
                   Optional ByVal newWidth As Single = -1, _
                   Optional ByVal newHeight As Single = -1)
    Dim lockState As MsoTriState
    Dim canLock As Boolean

    On Error Resume Next
    lockState = shp.LockAspectRatio
    canLock = (Err.Number = 0)
    If canLock Then shp.LockAspectRatio = msoFalse
    Err.Clear
    On Error GoTo 0

    If newWidth >= 0 Then shp.Width = newWidth
    If newHeight >= 0 Then shp.Height = newHeight

    If canLock Then
        On Error Resume Next
        shp.LockAspectRatio = lockState
        On Error GoTo 0
    End If
End Sub

'------------------------------------------------------------------------------
' Einheiten
'------------------------------------------------------------------------------
Public Function MmToPt(ByVal mm As Double) As Single
    MmToPt = CSng(mm * PT_PER_MM)
End Function

' Liest eine Zahl, akzeptiert Komma und Punkt als Dezimaltrenner.
Public Function TryParseNumber(ByVal text As String, ByRef result As Double) As Boolean
    Dim t As String
    t = Trim$(Replace(text, ",", "."))
    If Len(t) = 0 Then Exit Function
    If Not t Like "*[!0-9.]*" Then
        If (Len(t) - Len(Replace(t, ".", ""))) <= 1 And t <> "." Then
            result = Val(t)
            TryParseNumber = True
        End If
    End If
End Function

Public Function FormatNumberDe(ByVal value As Double) As String
    FormatNumberDe = Replace(CStr(Round(value, 2)), ".", ",")
End Function

'------------------------------------------------------------------------------
' Einstellungen (pro Benutzer in der Registry unter HKCU\Software\VB and VBA Program Settings)
'------------------------------------------------------------------------------
Public Function GetGapMm() As Double
    Dim v As Double
    If TryParseNumber(GetSetting(APP_REGKEY, "Settings", "GapMm", "5"), v) Then
        GetGapMm = v
    Else
        GetGapMm = 5
    End If
End Function

Public Sub SetGapMm(ByVal mm As Double)
    SaveSetting APP_REGKEY, "Settings", "GapMm", Replace(CStr(mm), ",", ".")
End Sub

'------------------------------------------------------------------------------
' Info-Dialog
'------------------------------------------------------------------------------
Public Sub ShowInfo()
    MsgBox APP_NAME & "  Version " & APP_VERSION & vbCrLf & vbCrLf & _
           "Grundregel: Das ZULETZT markierte Objekt ist die Referenz." & vbCrLf & _
           "Mit Strg+Z lässt sich jede Funktion in einem Schritt rückgängig machen.", _
           vbInformation, APP_NAME
End Sub
