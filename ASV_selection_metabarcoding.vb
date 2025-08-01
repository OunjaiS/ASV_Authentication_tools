Sub SelectRepresentativeData()
    Dim lastRow As Long
    Dim i As Long, j As Long
    Dim currentID As String
    Dim lastDupRow As Long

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
            For j = i To lastDupRow
                ' Check if the ASV meets the criteria (>= 4 in column F and >= 4 in column I)
                If Cells(j, 6).Value >= 4 And Cells(j, 9).Value >= 4 Then
                    Cells(j, 13).Value = "select" ' Column M is the 13th column
                Else
                    Cells(j, 13).Value = "fail"
                End If
            Next j
            
            ' Move to the next unique project_readfile_id
            i = lastDupRow
        End If
    Next i

    Application.ScreenUpdating = True
End Sub
