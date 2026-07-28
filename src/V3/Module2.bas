Attribute VB_Name = "Module2"
Public Sub GenerateSingleGroup()

    Dim ws As Worksheet
    Dim wsInputs As Worksheet
    Dim N As Long, n_g As Long
    Dim i As Long, j As Long, r As Long
    Dim baseRow As Long
    
    Dim aPost As Double, mPost As Double, bPost As Double
    Dim aSize As Double, mSize As Double, bSize As Double
    
    Dim U As Double, delta As Double, phi As Double
    Dim firstPoll As Double, lastPoll As Double, numPolls As Long
    
    Dim totalPolls As Long, totalCaptured As Long
    Dim totalDups As Long, totalBytes As Double
    
    Set ws = ThisWorkbook.Worksheets("SingleCamera")
    Set wsInputs = ThisWorkbook.Worksheets("Inputs")
    
    
    N = CLng(wsInputs.Range("B21").Value)      ' images
    n_g = CLng(wsInputs.Range("B24").Value)   ' cameras per group
    U = CDbl(wsInputs.Range("B3").Value)      ' poll interval
    
    delta = U / n_g ' calculated offset
    
    ' image parameters for triangle
    aPost = wsInputs.Range("B16").Value
    mPost = wsInputs.Range("B17").Value
    bPost = wsInputs.Range("B18").Value
    
    ' Image size triangular parameters
    aSize = wsInputs.Range("B12").Value
    mSize = wsInputs.Range("B13").Value
    bSize = wsInputs.Range("B14").Value
    
    baseRow = 11 ' offset row
    
    Application.ScreenUpdating = False
    
    ' Clear old data
    ws.Range("A11:O" & ws.Rows.Count).ClearContents
    ws.Range("Q11:U" & ws.Rows.Count).ClearContents
    ws.Range("M2:P2").ClearContents
    
    totalPolls = 0
    totalCaptured = 0
    totalDups = 0
    totalBytes = 0
    
    r = baseRow
    
    
    For j = 1 To n_g
        
        phi = (j - 1) * delta
        
        For i = 1 To N
            
            ws.Cells(r, "A").Value = 1          ' Group ID (always 1 here)
            ws.Cells(r, "B").Value = j          ' Camera in Group
            ws.Cells(r, "D").Value = i          ' Publish ID
            
            If i = 1 Then
                ws.Cells(r, "E").Value = TriangularDist(aPost, mPost, bPost)
                ws.Cells(r, "F").Value = ws.Cells(r, "E").Value ' image time
            Else
                ws.Cells(r, "E").Value = TriangularDist(aPost, mPost, bPost)
                ws.Cells(r, "F").Value = ws.Cells(r - 1, "G").Value
            End If
            
            ws.Cells(r, "G").Value = ws.Cells(r, "F").Value + ws.Cells(r, "E").Value ' next pub time
            ws.Cells(r, "H").Value = TriangularDist(aSize, mSize, bSize) ' image size
            ws.Cells(r, "I").Value = phi ' phase shift amoutn
            
            firstPoll = phi + WorksheetFunction.Ceiling((ws.Cells(r, "F").Value - phi) / U, 1) * U
            lastPoll = phi + WorksheetFunction.Floor((ws.Cells(r, "G").Value - phi) / U, 1) * U
            
            ws.Cells(r, "J").Value = firstPoll
            ws.Cells(r, "K").Value = lastPoll
            
            If lastPoll < firstPoll Then
                numPolls = 0
            Else
                numPolls = CLng((lastPoll - firstPoll) / U) + 1
            End If
            
            ws.Cells(r, "L").Value = numPolls
            
            If numPolls >= 1 Then
                ws.Cells(r, "M").Value = 1
                ws.Cells(r, "N").Value = 0 'forced duplicates to zero so downstream metrics update
            Else
                ws.Cells(r, "M").Value = 0
                ws.Cells(r, "N").Value = 0
            End If
            'v3 duplicate logic
            If numPolls >= 1 Then
    ws.Cells(r, "O").Value = ws.Cells(r, "H").Value
Else
    ws.Cells(r, "O").Value = 0
End If

            
            ' total group
            totalPolls = totalPolls + numPolls
            totalCaptured = totalCaptured + ws.Cells(r, "M").Value
            totalDups = totalDups + ws.Cells(r, "N").Value
            totalBytes = totalBytes + ws.Cells(r, "O").Value
            
            r = r + 1
            
        Next i
        
    Next j
    
    ' per camera numbers
    For j = 1 To n_g
        
        ws.Cells(10 + j, "Q").Value = j
        
        ws.Cells(10 + j, "R").Value = _
            WorksheetFunction.SumIf(ws.Range("B11:B" & r - 1), j, ws.Range("L11:L" & r - 1))
        
        ws.Cells(10 + j, "S").Value = _
            WorksheetFunction.SumIf(ws.Range("B11:B" & r - 1), j, ws.Range("M11:M" & r - 1))
        
        ws.Cells(10 + j, "T").Value = _
            WorksheetFunction.SumIf(ws.Range("B11:B" & r - 1), j, ws.Range("N11:N" & r - 1))
        
        ws.Cells(10 + j, "U").Value = _
            WorksheetFunction.SumIf(ws.Range("B11:B" & r - 1), j, ws.Range("O11:O" & r - 1))
        
    Next j
    
    ' multicam group totals
    ws.Range("M2").Value = totalPolls
    ws.Range("N2").Value = totalCaptured
    ws.Range("O2").Value = totalDups
    ws.Range("P2").Value = totalBytes
    
    Application.ScreenUpdating = True

End Sub



'attempted to seed it, single camera seed works well but multicamera seed still has some issues...
Public Sub SetUserSeed()

    Dim wsInputs As Worksheet
    Dim userSeed As Long
    
    Set wsInputs = ThisWorkbook.Worksheets("Inputs")
    
    userSeed = CLng(wsInputs.Range("B22").Value)

    ' trying to follow what bcnn does
    VBA.Rnd -userSeed
    VBA.Randomize userSeed
    
End Sub
Public Sub RunSingleCameraWithSeed() ' button in single camera

    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False

    Call SetUserSeed
    Call GenerateSingleGroup

    ' forces seeding?
    ThisWorkbook.Worksheets("SingleCamera").Calculate

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

End Sub

Public Function TriangularDist(a As Double, m As Double, b As Double) As Double
    ' a min, b max, m mode this is my triangle distribution function
    ' Generates one random draw from a triangular distribution

    Dim U As Double
    U = VBA.Rnd()   ' seems to be working seeding for the distribution

    If U < (m - a) / (b - a) Then
        TriangularDist = a + Sqr(U * (b - a) * (m - a))
    Else
        TriangularDist = b - Sqr((1 - U) * (b - a) * (b - m))
    End If
End Function
Public Sub RunMultiCamera_V2_Groups()
' run as many cameras/groups as you want
    Dim wsMC As Worksheet
    Dim wsInputs As Worksheet
    Dim wsSG As Worksheet
    
    Dim totalCameras As Long
    Dim camsPerGroup As Long
    Dim numGroups As Long
    Dim grp As Long
    
    Dim baseSeed As Long
    Dim groupSeed As Long
    
    Set wsMC = ThisWorkbook.Worksheets("MultiCamera")
    Set wsInputs = ThisWorkbook.Worksheets("Inputs")
    Set wsSG = ThisWorkbook.Worksheets("SingleCamera")
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    ' inputs
    totalCameras = CLng(wsInputs.Range("B23").Value)
    camsPerGroup = CLng(wsInputs.Range("B24").Value)
    baseSeed = CLng(wsInputs.Range("B22").Value)
    
    numGroups = WorksheetFunction.Ceiling(totalCameras / camsPerGroup, 1)
    
    ' clear old data
    wsMC.Range("A2:K" & wsMC.Rows.Count).ClearContents
    
    ' group loop
    For grp = 1 To numGroups
        
        groupSeed = baseSeed + grp - 1
        
        ' seed
        wsInputs.Range("B22").Value = groupSeed
        Call SetUserSeed
        
        ' run a single group
        Call GenerateSingleGroup
        
        ' get group data
        wsMC.Cells(grp + 1, "A").Value = grp                           ' Group ID
        wsMC.Cells(grp + 1, "B").Value = wsSG.Range("M2").Value        ' Total Polls
        wsMC.Cells(grp + 1, "C").Value = wsSG.Range("N2").Value        ' Total Captured
        wsMC.Cells(grp + 1, "D").Value = wsSG.Range("O2").Value        ' Total Duplicates
        wsMC.Cells(grp + 1, "E").Value = wsSG.Range("P2").Value        ' Total Bytes
        wsMC.Cells(grp + 1, "F").Value = camsPerGroup * wsInputs.Range("B21").Value
        
    Next grp
    
    ' totals from all groups
    wsMC.Range("N1").Value = WorksheetFunction.Sum(wsMC.Range("B2:B" & numGroups + 1))
    wsMC.Range("N2").Value = WorksheetFunction.Sum(wsMC.Range("C2:C" & numGroups + 1))
    wsMC.Range("N3").Value = WorksheetFunction.Sum(wsMC.Range("D2:D" & numGroups + 1))
    wsMC.Range("N4").Value = WorksheetFunction.Sum(wsMC.Range("E2:E" & numGroups + 1))
    
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

End Sub

Public Sub BuildPerCameraMetrics()
' dynamic updating for tables, aggregate
    Dim ws As Worksheet
    Dim wsInputs As Worksheet
    Dim totalCameras As Long
    Dim camsPerGroup As Long
    Dim numGroups As Long
    Dim lastRow As Long
    
    Set ws = ThisWorkbook.Worksheets("MultiCamera")
    Set wsInputs = ThisWorkbook.Worksheets("Inputs")
    
    totalCameras = CLng(wsInputs.Range("B23").Value)
    camsPerGroup = CLng(wsInputs.Range("B24").Value)
    
    numGroups = WorksheetFunction.Ceiling(totalCameras / camsPerGroup, 1)
    ' offset for headesr
    lastRow = 1 + numGroups
    
    ' clear old data
    ws.Range("G2:K" & ws.Rows.Count).ClearContents
    
    ' per group changes
    
    ' Capture Efficiency
    ws.Range("G2:G" & lastRow).Formula = "=IF(F2=0,"""",C2/F2)"
    
    ' Duplicate Rate
    ws.Range("H2:H" & lastRow).Formula = "=IF(B2=0,"""",D2/B2)"
    
    ' Poll Efficiency
    ws.Range("I2:I" & lastRow).Formula = "=IF(B2=0,"""",C2/B2)"
    
    ' Bytes per Capture
    ws.Range("J2:J" & lastRow).Formula = "=IF(C2=0,"""",E2/C2)"
    
    ' Waste Factor
    ws.Range("K2:K" & lastRow).Formula = "=IF(C2=0,"""",B2/C2)"
    
    ws.Calculate

End Sub


Public Sub BuildMultiCameraMetrics()
' build metrics for multi cam
    Dim ws As Worksheet
    Dim wsInputs As Worksheet
    Dim totalCameras As Long
    Dim camsPerGroup As Long
    Dim numGroups As Long
    Dim lastRow As Long
    
    Set ws = ThisWorkbook.Worksheets("MultiCamera")
    Set wsInputs = ThisWorkbook.Worksheets("Inputs")
    
    totalCameras = CLng(wsInputs.Range("B23").Value)
    camsPerGroup = CLng(wsInputs.Range("B24").Value)
    
    numGroups = WorksheetFunction.Ceiling(totalCameras / camsPerGroup, 1)
    
    lastRow = 1 + numGroups
    
    ' totals
    ws.Range("N1").Formula = "=SUM(B2:B" & lastRow & ")"
    ws.Range("N2").Formula = "=SUM(C2:C" & lastRow & ")"
    ws.Range("N3").Formula = "=SUM(D2:D" & lastRow & ")"
    ws.Range("N3").Formula = "=SUM(D2:D" & lastRow & ")"
    ws.Range("N4").Formula = "=SUM(E2:E" & lastRow & ")"
    ws.Range("N5").Formula = "=SUM(F2:F" & lastRow & ")"
    
    ' metrics for group
    ws.Range("N6").Formula = "=IF(N5=0,"""",N2/N5)"   ' Capture Efficiency
    ws.Range("N7").Formula = "=IF(N1=0,"""",N3/N1)"   ' Duplicate Rate
    ws.Range("N8").Formula = "=IF(N1=0,"""",N2/N1)"   ' Poll Efficiency
    ws.Range("N9").Formula = "=IF(N2=0,"""",N4/N2)"   ' Bytes per Capture
    ws.Range("N10").Formula = "=IF(N2=0,"""",N1/N2)"  ' Waste Factor
    
    ws.Calculate

End Sub

Public Sub RunMultiCamera()
'wrapper for a button
    Application.ScreenUpdating = False
    
    Call RunMultiCamera_V2_Groups
    Call BuildPerCameraMetrics
    Call BuildMultiCameraMetrics
    
    Application.ScreenUpdating = True

End Sub

Public Sub BuildBurst_Standalone()
'struggled to integrate this into the multicam sub, easier to do in v1
    Dim wsSC As Worksheet
    Dim wsMC As Worksheet
    Dim wsInputs As Worksheet
    
    Dim lastRow As Long
    Dim r As Long
    Dim p As Long
    
    Dim U_poll As Double
    Dim binWidth As Double
    
    Dim firstPoll As Double
    Dim numPolls As Long
    Dim imageSize As Double
    
    Dim pollTime As Double
    Dim pollIndex As Long
    
    Dim intervalIndex As Long
    Dim intervalTime As Double
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    Set wsSC = ThisWorkbook.Worksheets("SingleCamera")
    Set wsMC = ThisWorkbook.Worksheets("MultiCamera")
    Set wsInputs = ThisWorkbook.Worksheets("Inputs")
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    ' inputs
    U_poll = CDbl(wsInputs.Range("B3").Value)
    binWidth = 0.25   ' helps to build line graph late
    
    ' clear old data
    wsMC.Range("R2:V" & wsMC.Rows.Count).ClearContents
    
    pollIndex = 0
    
    lastRow = wsSC.Cells(wsSC.Rows.Count, "J").End(xlUp).Row
    
    ' looks through a single groups worth of cameras
    For r = 11 To lastRow
        
        numPolls = CLng(wsSC.Cells(r, "L").Value)
        
        If numPolls > 0 Then
            
            firstPoll = CDbl(wsSC.Cells(r, "J").Value)
            imageSize = CDbl(wsSC.Cells(r, "H").Value)
            
            pollTime = firstPoll
            
            For p = 1 To numPolls
                
                pollIndex = pollIndex + 1
                
                ' poll data
                wsMC.Cells(pollIndex + 1, "R").Value = pollIndex
                wsMC.Cells(pollIndex + 1, "S").Value = pollTime
                wsMC.Cells(pollIndex + 1, "T").Value = imageSize
                
                ' binning
                intervalIndex = CLng(pollTime / binWidth)
                intervalTime = intervalIndex * binWidth
                
                If dict.Exists(intervalTime) Then
                    dict(intervalTime) = dict(intervalTime) + imageSize
                Else
                    dict.Add intervalTime, imageSize
                End If
                
                pollTime = pollTime + U_poll
                
            Next p
            
        End If
        
    Next r
    
    ' create a secondary table, sanity plus graphs easier
    Dim i As Long
    i = 2
    
    Dim key As Variant
    For Each key In dict.Keys
        
        wsMC.Cells(i, "U").Value = key          ' 0.25 bin
        wsMC.Cells(i, "V").Value = dict(key)   ' bytes in that bin
        i = i + 1
        
    Next key
    
    wsMC.Calculate
Dim lastBurstRow As Long

lastBurstRow = wsMC.Cells(wsMC.Rows.Count, "S").End(xlUp).Row

With wsMC.Sort 'sanity check, when looking at the data by group and not in order its not approachable
    .SortFields.Clear
    .SortFields.Add key:=wsMC.Range("S2:S" & lastBurstRow), _
        SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    
    .SetRange wsMC.Range("R1:V" & lastBurstRow)
    .Header = xlYes
    .MatchCase = False
    .Orientation = xlTopToBottom
    .Apply
End With

    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

End Sub


