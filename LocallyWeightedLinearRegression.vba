Function LWLR(xRange As Range, yRange As Range, xRow As Long, bandwidth As Long) As Double
    'Locally weighted linear regression
    
    Dim n As Long, i As Long
    n = xRange.count
    
    Dim xVals() As Double, yVals() As Double, dist() As Double
    ReDim xVals(1 To bandwidth * 2)
    ReDim yVals(1 To bandwidth * 2)
    ReDim dist(1 To bandwidth * 2)
    
    Dim count As Long
    count = 0
    
    'Looking for valid data point
    'Before today
    For i = xRow - 1 To 1 Step -1
        If Not IsEmpty(yRange.Cells(i, 1).Value) Then
            count = count + 1
            xVals(count) = xRange.Cells(i, 1).Value
            yVals(count) = yRange.Cells(i, 1).Value
            dist(count) = Abs(xVals(count) - xRange.Cells(xRow, 1).Value)
            If count >= bandwidth Then Exit For
        End If
    Next i
    
    'after today
    For i = xRow + 1 To n
        If Not IsEmpty(yRange.Cells(i, 1).Value) Then
            count = count + 1
            xVals(count) = xRange.Cells(i, 1).Value
            yVals(count) = yRange.Cells(i, 1).Value
            dist(count) = Abs(xVals(count) - xRange.Cells(xRow, 1).Value)
            If count >= 2 * bandwidth Then Exit For
        End If
    Next i
    
    Dim h As Double 'largest distance between x0 and valid data points
    h = dist(1)
    For i = 2 To count
        If dist(i) > h Then h = dist(i)
    Next i
    
    'calculate weight
    Dim w() As Double
    ReDim w(1 To count)
    For i = 1 To count
        w(i) = (1 - (dist(i) / h) ^ 3) ^ 3
    Next i
    
    'regression
    Dim sumW As Double, xBar As Double, yBar As Double
    sumW = 0: xBar = 0: yBar = 0
    For i = 1 To count
        sumW = sumW + w(i)
        xBar = xBar + xVals(i) * w(i)
        yBar = yBar + yVals(i) * w(i)
    Next i
    
    xBar = xBar / sumW
    yBar = yBar / sumW
    
    Dim num As Double, den As Double
    num = 0: den = 0
    For i = 1 To count
        num = num + w(i) * (xVals(i) - xBar) * (yVals(i) - yBar)
        den = den + w(i) * (xVals(i) - xBar) ^ 2
    Next i
    
    Dim theta1 As Double, theta0 As Double
    If den = 0 Then
        theta1 = 0
    Else
        theta1 = num / den
    End If
    theta0 = yBar - theta1 * xBar
    
    LWLR = theta0 + theta1 * xRange.Cells(xRow, 1).Value
End Function
Sub FillBlank()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Data")
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.count, "A").End(xlUp).Row
    
    Dim xRange As Range, yRange As Range
    Set xRange = ws.Range("K2:K" & lastRow)
    
    Dim bandwidth As Long
    bandwidth = 5
    
    Dim i As Long
    Dim colNames As Variant
    colNames = Array("E", "G", "I") ' Rainfall / MaxTemp / MinTemp
    
    Dim col As Variant
    For Each col In colNames
        Set yRange = ws.Range(col & "2:" & col & lastRow)
        For i = 2 To lastRow
            If IsEmpty(ws.Cells(i, col).Value) Then
                ws.Cells(i, col).Value = LWLR(xRange, yRange, i - 1, bandwidth)
                ws.Cells(i, col).Offset(0, 1).Value = "Estimated"
            Else
                ws.Cells(i, col).Offset(0, 1).Value = "Original"
            End If
        Next i
    Next col
End Sub
