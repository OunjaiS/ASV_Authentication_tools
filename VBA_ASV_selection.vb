Sub SelectRepresentativeData()
    Dim lastRow As Long
    Dim i As Long, j As Long
    Dim currentID As String
    Dim lastDupRow As Long
    Dim maxNumber As Double
    Dim maxNumberRow As Long
    Dim matchFound As Boolean
    Dim validRowFound As Boolean
    
    Application.ScreenUpdating = False
    
    lastRow = Cells(Rows.Count, 2).End(xlUp).Row
    
    ' Start processing each unique project_readfile_id
    For i = 2 To lastRow
        If Cells(i, 2).Value <> "" Then
            currentID = Cells(i, 2).Value
            
            ' Find the last row for the current project_readfile_id
            For j = i To lastRow
                If Cells(j, 2).Value <> currentID Then
                    Exit For
                End If
            Next j
            lastDupRow = j - 1
            
            ' Process the current project_readfile_id
            maxNumber = -1
            maxNumberRow = -1
            matchFound = False
            validRowFound = False
            
            For j = i To lastDupRow
                If Cells(j, 12).Value = "match" Then ' Column L is the 12th column
                    matchFound = True
                    If Cells(j, 8).Value > maxNumber Then ' Column H is the 8th column
                        maxNumber = Cells(j, 8).Value
                        maxNumberRow = j
                    End If
                End If
                If Cells(j, 8).Value > 4 And (Cells(j, 11).Value > 4 Or Cells(j, 8).Value > 10) Then
                    validRowFound = True
                End If
            Next j
            
            ' Clear previous results for this ID
            For j = i To lastDupRow
                Cells(j, 13).Value = ""
            Next j
            
            If matchFound Then
                ' Only process the row with "match" in column L
                If Cells(maxNumberRow, 8).Value > 4 And (Cells(maxNumberRow, 11).Value > 4 Or Cells(maxNumberRow, 8).Value > 10) Then
                    Cells(maxNumberRow, 13).Value = "select" ' Column M is the 13th column
                Else
                    Cells(i, 13).Value = "fail" ' Put "fail" in the first row of the unique ID
                End If
            ElseIf validRowFound Then
                ' Put "check" in all rows that meet the criteria
                For j = i To lastDupRow
                    If Cells(j, 8).Value > 4 And (Cells(j, 11).Value > 4 Or Cells(j, 8).Value > 10) Then
                        Cells(j, 13).Value = "check"
                    End If
                Next j
            Else
                ' If no valid rows found, put "fail" in the first row of the unique ID
                Cells(i, 13).Value = "fail"
            End If
            
            ' Move to the next unique project_readfile_id
            i = lastDupRow
        End If
    Next i
    
    Application.ScreenUpdating = True
End Sub
