'''''''''''''''''''''''''this code analyses historical Extra 5 draws and highlights cases where consecutive series of numbers happen within a draw'''''''''''''  

Sub HighlightConsecutiveSeriesTwoColors_Fixed()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sheet1") ' << change sheet name if needed

    ' Two colors: yellow and orange
    Dim seriesColors As Variant
    seriesColors = Array(RGB(255, 255, 0), RGB(255, 165, 0)) ' yellow, orange

    Dim colorLB As Long, colorUB As Long, colorCount As Long
    colorLB = LBound(seriesColors)
    colorUB = UBound(seriesColors)
    colorCount = colorUB - colorLB + 1

    Dim lastRow As Long
    ' Find last used row in column D
    lastRow = ws.Cells(ws.Rows.Count, "D").End(xlUp).Row

    Dim r As Long, c As Long
    Dim dict As Object
    Dim cellVal As Variant
    Dim sortedNums() As Long
    Dim idx As Long

    ' Loop rows 4..lastRow
    For r = 4 To lastRow
        ' Clear previous coloring in D:H
        For c = 4 To 8
            ws.Cells(r, c).Interior.ColorIndex = xlNone
        Next c

        ' Collect unique numeric values from columns D:H into a dictionary
        Set dict = CreateObject("Scripting.Dictionary")
        For c = 4 To 8
            cellVal = ws.Cells(r, c).Value
            If Len(Trim(CStr(cellVal))) > 0 And IsNumeric(cellVal) Then
                If Not dict.Exists(CStr(CLng(cellVal))) Then
                    dict.Add CStr(CLng(cellVal)), CLng(cellVal)
                End If
            End If
        Next c

        ' If fewer than 2 unique numbers, nothing to do
        If dict.Count < 2 Then
            Set dict = Nothing
            GoTo NextRow
        End If

        ' Copy dictionary items to an array and sort
        ReDim sortedNums(1 To dict.Count)
        idx = 0
        Dim itm As Variant
        For Each itm In dict.Items
            idx = idx + 1
            sortedNums(idx) = CLng(itm)
        Next itm
        Call BubbleSortLong(sortedNums)

        ' Find consecutive series in sortedNums and highlight original cells for each series
        Dim j As Long
        j = 1
        Dim seriesIndex As Long
        seriesIndex = -1

        Do While j <= UBound(sortedNums)
            Dim startNum As Long, endNum As Long
            startNum = sortedNums(j)
            endNum = startNum

            ' extend while next number is consecutive
            Do While j < UBound(sortedNums)
                If sortedNums(j + 1) = sortedNums(j) + 1 Then
                    j = j + 1
                    endNum = sortedNums(j)
                Else
                    Exit Do
                End If
            Loop

            ' if we found a series of length >= 2
            If endNum > startNum Then
                seriesIndex = seriesIndex + 1
                Dim colorIdx As Long
                colorIdx = (seriesIndex Mod colorCount) + colorLB

                ' highlight original cells whose values fall within [startNum, endNum]
                For c = 4 To 8
                    If Len(Trim(CStr(ws.Cells(r, c).Value))) > 0 And IsNumeric(ws.Cells(r, c).Value) Then
                        Dim v As Long
                        v = CLng(ws.Cells(r, c).Value)
                        If v >= startNum And v <= endNum Then
                            ws.Cells(r, c).Interior.Color = seriesColors(colorIdx)
                        End If
                    End If
                Next c
            End If

            j = j + 1
        Loop

NextRow:
        Set dict = Nothing
    Next r

    MsgBox "Highlighting complete.", vbInformation
End Sub

' Bubble sort helper
Sub BubbleSortLong(arr() As Long)
    Dim i As Long, j As Long, tmp As Long
    For i = LBound(arr) To UBound(arr) - 1
        For j = i + 1 To UBound(arr)
            If arr(i) > arr(j) Then
                tmp = arr(j)
                arr(j) = arr(i)
                arr(i) = tmp
            End If
        Next j
    Next i
End Sub

