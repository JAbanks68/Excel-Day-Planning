Option Explicit

' === ABOUT DIALOG ===
Private Sub About(ByVal control As IRibbonControl)

    ' ===============================================================
    ' Author:        John Banks
    ' Description:   About dialog
    ' Last Modified: 15 Aug 2025 14:35:46
    ' ===============================================================

    Dim MyVersion                   As String
    Dim myText                      As String

    MyVersion = "1.0 - 12 Aug 2025"
    
    myText = MsgBox("Microsoft Excel® VBA Macros created:" & vbCr & vbCr & "J. A. Banks AFC, BA(Hons), IEng MRAeS." & vbCr & vbCr & "Version: " & MyVersion & vbCr & vbCr & "DISCLAIMER:" & vbCr & "It is not guaranteed that the macros are free from defects." & vbCr & "They are provided as is, and you use them at your own risk." & vbCr & _
             "There are no warranties as to performance, merchantability," & vbCr & "fitness for a particular purpose, or any other warranties whether expressed or implied." & vbCr & vbCr & "Under no circumstances shall the author be liable for direct, indirect, special, incidental, or consequential damages resulting from the use, misuse, or inability to use this software." & vbCr & vbCr & "If there are any issues or suggestions then please contact the author john.a.banks@global.lmco.com." & vbCr & vbCr & "© J A Banks, Aug 2025", vbOKOnly + vbInformation, "About - Developed by JA Banks")
End Sub

' === HELPER: Choose Fill Color ===
Private Function GetFillColor() As Long
    Dim fillColorChoice             As Variant

    fillColorChoice = Application.InputBox( _
                      Prompt:="Choose a fill color:" & vbCrLf & _
                      "1 = Yellow" & vbCrLf & _
                      "2 = Light Green" & vbCrLf & _
                      "3 = Pink" & vbCrLf & _
                      "4 = Blue" & vbCrLf & _
                      "5 = Brown" & vbCrLf & _
                      "6 = Cream" & vbCrLf & _
                      "7 = Dark Pink" & vbCrLf & _
                      "8 = Grey" & vbCrLf & _
                      "9 = Light Blue" & vbCrLf & _
                      "10 = Black", _
                      Title:="Select Shape Color", Type:=1)
    
    If fillColorChoice = False Then
        GetFillColor = -1
        Exit Function
    End If
    
    Select Case fillColorChoice
        Case 1: GetFillColor = RGB(225, 225, 0)
        Case 2: GetFillColor = RGB(218, 242, 208)
        Case 3: GetFillColor = RGB(242, 206, 239)
        Case 4: GetFillColor = RGB(77, 147, 217)
        Case 5: GetFillColor = RGB(190, 80, 20)
        Case 6: GetFillColor = RGB(251, 226, 213)
        Case 7: GetFillColor = RGB(216, 109, 205)
        Case 8: GetFillColor = RGB(208, 208, 208)
        Case 9: GetFillColor = RGB(218, 233, 248)
        Case 10: GetFillColor = RGB(0, 0, 0)
        Case Else: GetFillColor = -1
    End Select
End Function

' === HELPER: Choose Rectangle Width ===
Private Function GetRectangleWidth() As Double
    Dim lengthChoice                As Variant

    lengthChoice = Application.InputBox( _
                   Prompt:="Choose a rectangle width (in number of columns):" & vbCrLf & _
                   "1 -> 1 Hour" & vbCrLf & _
                   "2 -> 2 Hours" & vbCrLf & _
                   "3 -> 3 Hours" & vbCrLf & _
                   "4 -> 4 Hours" & vbCrLf & _
                   "5 -> 5 Hours" & vbCrLf & _
                   "6 -> 6 Hours" & vbCrLf & _
                   "7 -> All Day", _
                   Title:="Day Plan - Developed by JA Banks", Type:=1)
    
    If lengthChoice = False Then
        GetRectangleWidth = -1
        Exit Function
    End If
    
    Select Case lengthChoice
        Case 1: GetRectangleWidth = Range("I1:I1").Width
        Case 2: GetRectangleWidth = Range("I1:K1").Width
        Case 3: GetRectangleWidth = Range("I1:M1").Width
        Case 4: GetRectangleWidth = Range("I1:O1").Width
        Case 5: GetRectangleWidth = Range("I1:Q1").Width
        Case 6: GetRectangleWidth = Range("I1:T1").Width
        Case 7: GetRectangleWidth = Range("G1:Y1").Width
        Case Else: GetRectangleWidth = -1
    End Select
End Function

' === HELPER: Set Font Color for Contrast ===
Private Sub ApplyTextColor(shp As Shape, fillColor As Long)
    If fillColor = RGB(0, 0, 0) Then
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255) ' White text
    Else
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0) ' Black text
    End If
End Sub

' === PLAN (Rounded Rectangle) ===
Sub Plan(control As IRibbonControl)
    Dim ws                          As Worksheet
    Dim shp                         As Shape
    Dim fillColor                   As Long
    Dim widthPoints                 As Double, heightPoints As Double
    Dim leftPos                     As Single, topPos As Single
    Dim wasProtected                As Boolean

    On Error GoTo ErrHandler
    
    ' Set active sheet
    Set ws = ActiveSheet
    
    ' Validate cell references
    On Error GoTo SafeExit
    leftPos = ws.Range("C2").Left
    topPos = ws.Range("C2").Top
    heightPoints = ws.Range("Q1").Height * 3
    On Error GoTo ErrHandler
    
    ' Get fill color
    fillColor = GetFillColor()
    If fillColor < 0 Or fillColor > 16777215 Then
        MsgBox "Invalid fill color.", vbExclamation, "Day Plan - Developed by JA Banks"
        GoTo SafeExit
    End If
    
    ' Get width
    widthPoints = GetRectangleWidth()
    If widthPoints <= 0 Then
        MsgBox "Invalid width selected.", vbExclamation, "Day Plan - Developed by JA Banks"
        GoTo SafeExit
    End If
    
    ' Add shape
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos, topPos, widthPoints, heightPoints)
    
    ' Format shape
    With shp
        .Fill.ForeColor.RGB = fillColor
        .Line.Visible = msoFalse
        .Shadow.Type = msoShadow21
        .TextFrame2.TextRange.Text = ""
        .TextFrame2.TextRange.Font.Name = "Tahoma"
        .TextFrame2.TextRange.Font.Size = 12
        ApplyTextColor shp, fillColor
        .TextFrame2.HorizontalAnchor = msoAnchorCenter
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
    End With
    
SafeExit:
    Exit Sub
ErrHandler:
    ErrorHandler ws
End Sub

' === MILESTONE (5-Point Star) ===
Sub Milestone(control As IRibbonControl)
    Dim ws                          As Worksheet, shp As Shape
    Dim fillColor                   As Long, sizePoints As Double
    Dim leftPos                     As Single, topPos As Single

    On Error GoTo ErrHandler
    
    fillColor = GetFillColor()
    If fillColor = -1 Then Exit Sub
    
    Set ws = ActiveSheet
    
    sizePoints = Application.CentimetersToPoints(1.5)
    leftPos = ws.Range("c2").Left
    topPos = ws.Range("c2").Top
    
    Set shp = ws.Shapes.AddShape(msoShape5pointStar, leftPos, topPos, sizePoints, sizePoints)
    
    With shp
        .Fill.ForeColor.RGB = fillColor
        .Line.Visible = msoFalse
        .Shadow.Type = msoShadow21
        .TextFrame2.TextRange.Text = ""
        .TextFrame2.TextRange.Font.Name = "Tahoma"
        .TextFrame2.TextRange.Font.Size = 12
        ApplyTextColor shp, fillColor
        .TextFrame2.HorizontalAnchor = msoAnchorCenter
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
    End With
    Exit Sub
ErrHandler:
    ErrorHandler ws
End Sub

' === COMMENT (Speech Bubble) ===
Sub Comment(control As IRibbonControl)
    Dim ws                          As Worksheet, shp As Shape
    Dim fillColor                   As Long, widthPoints As Double, heightPoints As Double
    Dim leftPos                     As Single, topPos As Single

    On Error GoTo ErrHandler
    
    Set ws = ActiveSheet
    
    fillColor = GetFillColor()
    If fillColor = -1 Then Exit Sub
    
    widthPoints = Application.CentimetersToPoints(4)
    heightPoints = Application.CentimetersToPoints(2.5)
    leftPos = ws.Range("B2").Left
    topPos = ws.Range("B2").Top
    
    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangularCallout, leftPos, topPos, widthPoints, heightPoints)
    
    With shp
        .Fill.ForeColor.RGB = fillColor
        .Line.Visible = msoFalse
        .Shadow.Type = msoShadow21
        .TextFrame2.TextRange.Text = ""
        .TextFrame2.TextRange.Font.Name = "Tahoma"
        .TextFrame2.TextRange.Font.Size = 12
        ApplyTextColor shp, fillColor
        .TextFrame2.HorizontalAnchor = msoAnchorCenter
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
    End With
    Exit Sub
ErrHandler:
    ErrorHandler ws
    
End Sub

' === EXPORT (Copy as Picture) ===
Sub Export(control As IRibbonControl)
    Dim myExport                    As Range
    Dim ws                          As Worksheet

    On Error GoTo ErrHandler
    
    Application.ScreenUpdating = False
    Set myExport = Range("B1:AA17")
    
    Range("AD16").Select
    myExport.CopyPicture xlScreen, xlPicture
    Range("C9").Select
    
    Application.ScreenUpdating = True
    MsgBox "Plan Copied to Clipboard", vbInformation, "Day Plan - Developed by JA Banks"
    Exit Sub
ErrHandler:
    ErrorHandler ws
End Sub

' === DELETE ALL SHAPES ===
Sub Delete(control As IRibbonControl)
    Dim shp                         As Shape, myResponse As VbMsgBoxResult
    Dim ws                          As Worksheet

    On Error GoTo ErrHandler
    
    Set ws = ActiveSheet
    
    myResponse = MsgBox("Confirm Delete?", vbYesNo + vbQuestion, "Day Plan - Developed by JA Banks")
    
    If myResponse = vbYes Then
        If ws.ProtectContents Then ws.Unprotect
        For Each shp In ws.Shapes
            shp.Delete
        Next shp
    End If
    
    ws.Range("C9").Select
    Exit Sub
ErrHandler:
    ErrorHandler ws
End Sub

' === ZOOM TO CONTENTS ===
Sub Zoom(control As IRibbonControl)
    Dim ws                          As Worksheet

    On Error GoTo ErrHandler
    
    Application.ScreenUpdating = False
    
    Set ws = ActiveSheet
    
    If Not ws.UsedRange Is Nothing Then
        ws.UsedRange.Select
        ActiveWindow.Zoom = True
    End If
    
    ws.Range("C9").Select
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    ErrorHandler ws
End Sub

' === ALIGN SHAPE ===
Sub Align(control As IRibbonControl)
    Dim i                           As Long, refTop As Single
    Dim shpRange                    As ShapeRange
    Dim ws                          As Worksheet
    
    Dim shp As Shape
    Dim rng As Range
    
    ' Check if a shape is selected
    On Error GoTo NotShape
    Set shp = Selection.ShapeRange(1)
    
    ' Get the cell under the shape's top-left corner
    Set rng = shp.TopLeftCell
    
    ' Keep current Left position, adjust Top only
    shp.Top = rng.Top + (rng.Height - shp.Height) / 2
    Exit Sub
    
NotShape:
    MsgBox "Please select a shape first.", vbExclamation, "Day Plan - Developed by JA Banks"
End Sub

' === SET MONTH & DATE ===
Sub Day(control As IRibbonControl)
    Dim ws                          As Worksheet
    Dim shp                         As Shape
    Dim wasProtected                As Boolean
    Dim myMonth                     As String, myDay As String
    Dim lockstate                   As Boolean
    Dim monthList                   As Variant
    Dim i                           As Long
    Dim validMonth                  As Boolean

    Set ws = ActiveSheet
    
    On Error GoTo ErrHandler
    
    ' Month list
    monthList = Array("January", "February", "March", "April", "May", "June", _
                "July", "August", "September", "October", "November", "December")
    
    ' === Select month from list ===
    Do
        myMonth = Application.InputBox( _
                  Prompt:="Select month number (1 to 12):", _
        Title:="Set Month", Type:=1)              ' Type 1 = Number only
        If myMonth = "False" Then GoTo cleanup    ' User cancelled
        If myMonth >= 1 And myMonth <= 12 Then
            validMonth = True
            myMonth = monthList(myMonth - 1)
        Else
            MsgBox "Please enter a number between 1 and 12.", vbExclamation, "Day Plan - Developed by JA Banks"
        End If
    Loop Until validMonth
    
    ' === Get numeric date ===
    Do
        myDay = Application.InputBox( _
                Prompt:="Enter day (1 to 31):", _
        Title:="Set Day", Type:=1)                ' Type 1 = Number only
        If myDay = "False" Then GoTo cleanup      ' User cancelled
        If myDay >= 1 And myDay <= 31 Then Exit Do
        MsgBox "Please enter a number between 1 and 31.", vbExclamation, "Day Plan - Developed by JA Banks"
    Loop
    
    ' Write to cells
    ws.Range("C9").Value = myMonth
    ws.Range("D10").Value = myDay
    
cleanup:
    ws.Range("C9").Select
    Exit Sub
    
ErrHandler:
    ErrorHandler ws
End Sub

' === Error Handler ===
Sub ErrorHandler(ByRef ws As Worksheet)
    If Err.Number = 1004 Then
        MsgBox "Check that the Worksheet is not protected." & vbCr & "Select OK to remove protection.", vbInformation + vbOKCancel, "Day Plan - Developed by JA Banks"
        If vbOK Then
            ws.Unprotect
        End If
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Day Plan - Developed by JA Banks"
    End If
End Sub