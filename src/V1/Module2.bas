Attribute VB_Name = "Module2"
Public Sub GenerateSingleCamera()

    Dim ws As Worksheet
    Dim wsInputs As Worksheet
    Dim N As Long
    Dim r As Long
    
    Dim aPost As Double, mPost As Double, bPost As Double
    Dim aSize As Double, mSize As Double, bSize As Double
    
    Set ws = ThisWorkbook.Worksheets("SingleCamera")
    Set wsInputs = ThisWorkbook.Worksheets("Inputs")
    
    ' number of images
    N = CLng(wsInputs.Range("B21").Value)
    
    ' image parameters for triangle
    aPost = wsInputs.Range("B16").Value
    mPost = wsInputs.Range("B17").Value
    bPost = wsInputs.Range("B18").Value
    
    ' Image size triangular parameters
    aSize = wsInputs.Range("B12").Value
    mSize = wsInputs.Range("B13").Value
    bSize = wsInputs.Range("B14").Value
    
    Application.ScreenUpdating = False
    
    ' Clear old data
    ws.Range("A2:K" & ws.Rows.Count).ClearContents
    
    'offset for headers
    r = 2
    
    ws.Cells(r, "A").Value = 1 ' publish_id
    ws.Cells(r, "B").Value = TriangularDist(aPost, mPost, bPost) ' Interpost time
    ws.Cells(r, "C").Formula = "=B2" ' publish time
    ws.Cells(r, "D").Formula = "=C2 + B2" ' next publish time
    ws.Cells(r, "E").Value = TriangularDist(aSize, mSize, bSize) 'image size
    
    ws.Cells(r, "F").Formula = _
        "=Inputs!$B$7*Inputs!$B$3 + CEILING((C2 - Inputs!$B$7*Inputs!$B$3)/Inputs!$B$3,1)*Inputs!$B$3" ' first poll time
    
    ws.Cells(r, "G").Formula = _
        "=Inputs!$B$7*Inputs!$B$3 + FLOOR((D2 - Inputs!$B$7*Inputs!$B$3)/Inputs!$B$3,1)*Inputs!$B$3" ' last poll time
    
    ws.Cells(r, "H").Formula = _
        "=IF(G2 < F2, 0, FLOOR((G2 - F2)/Inputs!$B$3,1)+1)" ' number of polls
    
    ws.Cells(r, "I").Formula = "=IF(H2>=1,1,0)" ' captured flag(did i actually get the image)
    ws.Cells(r, "J").Formula = "=MAX(H2-1,0)" ' dup count
    ws.Cells(r, "K").Formula = "=H2*E2" 'bytes downloaded
    
    ' row 3 onwards, probably redundant but i had a few columns with specific row 2 to row 3 diffs
    For r = 3 To N + 1
        
        ws.Cells(r, "A").Value = r - 1
        ws.Cells(r, "B").Value = TriangularDist(aPost, mPost, bPost)
        ws.Cells(r, "C").Formula = "=D" & (r - 1)
        ws.Cells(r, "D").Formula = "=C" & r & " + B" & r
        ws.Cells(r, "E").Value = TriangularDist(aSize, mSize, bSize)
        
        ws.Cells(r, "F").Formula = _
            "=Inputs!$B$7*Inputs!$B$3 + CEILING((C" & r & " - Inputs!$B$7*Inputs!$B$3)/Inputs!$B$3,1)*Inputs!$B$3"
        
        ws.Cells(r, "G").Formula = _
            "=Inputs!$B$7*Inputs!$B$3 + FLOOR((D" & r & " - Inputs!$B$7*Inputs!$B$3)/Inputs!$B$3,1)*Inputs!$B$3"
        
        ws.Cells(r, "H").Formula = _
            "=IF(G" & r & " < F" & r & ", 0, FLOOR((G" & r & " - F" & r & ")/Inputs!$B$3,1)+1)"
        
        ws.Cells(r, "I").Formula = "=IF(H" & r & ">=1,1,0)"
        ws.Cells(r, "J").Formula = "=MAX(H" & r & "-1,0)"
        ws.Cells(r, "K").Formula = "=H" & r & "*E" & r
        
    Next r
    
    ws.Calculate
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
    Call GenerateSingleCamera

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
Public Sub RunMultiCameraFull()
'runs as many singlecam simulations, tracks time data as well
    Dim wsMC As Worksheet
    Dim wsSC As Worksheet
    Dim wsInputs As Worksheet

    Dim NumCams As Long
    Dim BaseSeed As Long
    Dim U As Double
    Dim N As Long

    Dim cam As Long
    Dim r As Long

    Dim numPolls As Long
    Dim imageSize As Double
    Dim firstPollTime As Double

    Dim k_first As Long
    Dim k_last As Long
    Dim k As Long
    Dim maxK As Long

    Dim lastTime As Long
    Dim outRow As Long

    Dim BytesPerPoll() As Double

    Set wsMC = ThisWorkbook.Worksheets("MultiCamera")
    Set wsSC = ThisWorkbook.Worksheets("SingleCamera")
    Set wsInputs = ThisWorkbook.Worksheets("Inputs")

    NumCams = CLng(wsInputs.Range("B23").Value) ' number of cameras run
    BaseSeed = CLng(wsInputs.Range("B22").Value) ' start seed, HAVE TO RESET THIS AFTER EACH RUN IN EXCEL. but does repeatedly work!
    U = CDbl(wsInputs.Range("B3").Value) ' polling interval
    N = CLng(wsInputs.Range("B21").Value) ' total images

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    'remove old data
    wsMC.Range("A2:K" & wsMC.Rows.Count).ClearContents
    wsMC.Range("R2:V" & wsMC.Rows.Count).ClearContents

    ' a 'dynamic' solution for tracking time as long as the simulation takes less than 200000 seconds, should figure something better out
    ReDim BytesPerPoll(0 To 200000) As Double
    maxK = 0

    ' loop for running multiple cams
    For cam = 1 To NumCams

        ' best solution i could get for repeatability from a seed
        wsInputs.Range("B22").Value = BaseSeed + (cam - 1)
        Call RunSingleCameraWithSeed

        'single camera data
        wsMC.Cells(cam + 1, "A").Value = cam
        wsMC.Cells(cam + 1, "B").Value = wsSC.Range("M2").Value   ' total polls
        wsMC.Cells(cam + 1, "C").Value = wsSC.Range("N2").Value   ' total captures
        wsMC.Cells(cam + 1, "D").Value = wsSC.Range("O2").Value   ' total dups
        wsMC.Cells(cam + 1, "E").Value = wsSC.Range("P2").Value   ' total bytes
        wsMC.Cells(cam + 1, "F").Value = wsInputs.Range("B21").Value ' total image posts

        'taking 'time' data to make traffic chart
        For r = 2 To N + 1

            numPolls = CLng(wsSC.Cells(r, "H").Value)  ' number of polls

            If numPolls > 0 Then

                imageSize = CDbl(wsSC.Cells(r, "E").Value)       ' image size
                firstPollTime = CDbl(wsSC.Cells(r, "F").Value)  ' first poll time

                k_first = CLng(firstPollTime / U) 'first poll that can get image
                k_last = k_first + numPolls - 1 ' last poll that can get image

                If k_last > maxK Then maxK = k_last ' keeps track of 'time'

                For k = k_first To k_last
                    BytesPerPoll(k) = BytesPerPoll(k) + imageSize 'how many bytes
                Next k

            End If

        Next r

    Next cam

    'data table for time
    outRow = 2

    For k = 0 To maxK
        wsMC.Cells(outRow, "R").Value = k
        wsMC.Cells(outRow, "S").Value = k * U
        wsMC.Cells(outRow, "T").Value = BytesPerPoll(k)
        outRow = outRow + 1
    Next k

    'making table dynamic so chart can be dynamic for time data
    lastTime = CLng(wsMC.Cells(outRow - 1, "S").Value)
    outRow = 2

    For k = 0 To lastTime
        wsMC.Cells(outRow, "U").Value = k
        wsMC.Cells(outRow, "V").Value = _
            Application.WorksheetFunction.SumIf(wsMC.Range("S:S"), k, wsMC.Range("T:T"))
        outRow = outRow + 1
    Next k

    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True

End Sub

   


Public Sub BuildMultiCameraMetrics()
' dynamic updating of metrics table for different camera amounts or image amounts AGGREGATE
    Dim ws As Worksheet
    Dim wsInputs As Worksheet
    Dim NumCams As Long
    Dim lastRow As Long
    
    Set ws = ThisWorkbook.Worksheets("MultiCamera")
    Set wsInputs = ThisWorkbook.Worksheets("Inputs")
    
    NumCams = CLng(wsInputs.Range("B23").Value)
    
    ' row offset for headers
    lastRow = 1 + NumCams
    
    ' total polls
    ws.Range("N1").Formula = "=SUM(B2:B" & lastRow & ")"
    
    ' total captured
    ws.Range("N2").Formula = "=SUM(C2:C" & lastRow & ")"
    
    ' total duplicates
    ws.Range("N3").Formula = "=SUM(D2:D" & lastRow & ")"
    
    ' total bytes
    ws.Range("N4").Formula = "=SUM(E2:E" & lastRow & ")"
    
    ' total images posted
    ws.Range("N5").Formula = "=SUM(F2:F" & lastRow & ")"
    
    ' capture effciency
    ws.Range("N6").Formula = "=N2/N5"
    
    ' duplicate rate
    ws.Range("N7").Formula = "=N3/N1"
    
    ' poll efficiency
    ws.Range("N8").Formula = "=N2/N1"
    
    ' bytes per cap
    ws.Range("N9").Formula = "=N4/N2"
    
    ' waste factor
    ws.Range("N10").Formula = "=N1/N2"
    
    ws.Calculate
    

End Sub

Public Sub BuildPerCameraMetrics()
' nearly same as above sub but realised I needed per camera not just the aggregate
    Dim ws As Worksheet
    Dim wsInputs As Worksheet
    Dim NumCams As Long
    Dim lastRow As Long
    
    Set ws = ThisWorkbook.Worksheets("MultiCamera")
    Set wsInputs = ThisWorkbook.Worksheets("Inputs")
    
    NumCams = CLng(wsInputs.Range("B23").Value)
    
    lastRow = 1 + NumCams   ' offset
    
    ' remove old data
    ws.Range("G2:K" & ws.Rows.Count).ClearContents
    
    ' cap eff
    ws.Range("G2:G" & lastRow).Formula = "=C2/F2"
    
    ' dup rate
    ws.Range("H2:H" & lastRow).Formula = "=D2/B2"
    
    ' poll efficency
    ws.Range("I2:I" & lastRow).Formula = "=C2/B2"
    
    ' bytes per cp
    ws.Range("J2:J" & lastRow).Formula = "=E2/C2"
    
    ' waste factor
    ws.Range("K2:K" & lastRow).Formula = "=B2/C2"
    
    ws.Calculate
    

End Sub
Public Sub RunMultiCamera()
'wrapper for a button
    Application.ScreenUpdating = False
    
    Call RunMultiCameraFull
    Call BuildPerCameraMetrics
    Call BuildMultiCameraMetrics
    
    Application.ScreenUpdating = True

End Sub
