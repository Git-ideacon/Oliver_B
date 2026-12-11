Attribute VB_Name = "modRibbon"
'==============================================================================
' Ideacon Tools - Ribbon-Callbacks
' Alle Buttons rufen Ribbon_OnAction auf; die Zuordnung erfolgt über die
' Control-ID aus src/ribbon/customUI14.xml.
'==============================================================================
Option Explicit

Private mRibbon As IRibbonUI

Public Sub Ribbon_OnLoad(ribbon As IRibbonUI)
    Set mRibbon = ribbon
End Sub

Public Sub Ribbon_OnAction(control As IRibbonControl)
    On Error GoTo EH

    Select Case control.ID
        ' --- Ausrichten -------------------------------------------------------
        Case "btnAlignLeft":        AlignToReference amLeft
        Case "btnAlignCenter":      AlignToReference amCenter
        Case "btnAlignRight":       AlignToReference amRight
        Case "btnAlignTop":         AlignToReference amTop
        Case "btnAlignMiddle":      AlignToReference amMiddle
        Case "btnAlignBottom":      AlignToReference amBottom

        ' --- Größe ------------------------------------------------------------
        Case "btnSameHeight":       ApplySize szSameHeight
        Case "btnSameWidth":        ApplySize szSameWidth
        Case "btnSameSize":         ApplySize szSameSize
        Case "btnWidthAsHeight":    ApplySize szWidthAsHeight
        Case "btnHeightAsWidth":    ApplySize szHeightAsWidth

        ' --- Strecken ---------------------------------------------------------
        Case "btnStretchLeft":      StretchToReference stLeft
        Case "btnStretchRight":     StretchToReference stRight
        Case "btnStretchTop":       StretchToReference stTop
        Case "btnStretchBottom":    StretchToReference stBottom

        ' --- Position ---------------------------------------------------------
        Case "btnStapleDown":       StapleShapes sdDown
        Case "btnStapleUp":         StapleShapes sdUp
        Case "btnStapleRight":      StapleShapes sdRight
        Case "btnStapleLeft":       StapleShapes sdLeft
        Case "btnSwapCorner":       SwapPositions False
        Case "btnSwapCenter":       SwapPositions True
        Case "btnClone":            CloneInPlace

        ' --- Abstand ----------------------------------------------------------
        Case "btnDistributeH":      DistributeWithGap True
        Case "btnDistributeV":      DistributeWithGap False

        ' --- Auswählen --------------------------------------------------------
        Case "btnSelectSameType":   SelectSimilar slSameType
        Case "btnSelectSameColor":  SelectSimilar slSameColor
        Case "btnSelectTextBoxes":  SelectSimilar slTextBoxes

        ' --- Info -------------------------------------------------------------
        Case "btnInfo":             ShowInfo

        Case Else
            MsgBox "Diese Funktion ist noch nicht belegt: " & control.ID, vbInformation, APP_NAME
    End Select
    Exit Sub

EH:
    MsgBox "Fehler bei '" & control.ID & "':" & vbCrLf & Err.Description, vbExclamation, APP_NAME
End Sub

'------------------------------------------------------------------------------
' Eingabefeld "Abstand (mm)"
'------------------------------------------------------------------------------
Public Sub Ribbon_GetGapText(control As IRibbonControl, ByRef returnedVal)
    returnedVal = FormatNumberDe(GetGapMm())
End Sub

Public Sub Ribbon_OnGapChange(control As IRibbonControl, text As String)
    Dim v As Double
    If TryParseNumber(text, v) Then
        SetGapMm v
    Else
        MsgBox "Bitte eine Zahl in Millimetern eingeben, z.B. 5 oder 2,5.", vbInformation, APP_NAME
    End If
    If Not mRibbon Is Nothing Then mRibbon.InvalidateControl control.ID
End Sub
