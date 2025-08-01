Sub LabelUniqueIDsAndProcess()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim uniqueIDs As Collection
    Dim cell As Range, compareCell As Range
    Dim uniqueID As Variant
    Dim counter As Long
    Dim lowestDiff As Double
    Dim baseValue As Double
    Dim lowestDiffCell As Range
    Dim uniqueValues As Collection
    Dim uniqueCount As Long
    
    ' Set the active worksheet
    Set ws = ActiveSheet
    
    ' Find the last row with data in column C
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row
    
    ' Create a collection to store unique IDs
    Set uniqueIDs = New Collection
    
    ' Collect unique IDs from column C
    On Error Resume Next
    For Each cell In ws.Range("C2:C" & lastRow)
        uniqueIDs.Add cell.Value, CStr(cell.Value)
    Next cell
    On Error GoTo 0
    
    ' Process unique IDs
    counter = 1
    For Each uniqueID In uniqueIDs
        Set uniqueValues = New Collection
        
        ' First pass: Label unique IDs, count unique values in F, mark candidates
        For Each cell In ws.Range("C2:C" & lastRow)
            If cell.Value = uniqueID Then
                ' Label unique ID in column AU
                cell.Offset(0, 44).Value = "ID" & counter
                
                ' Collect unique values from column F
                On Error Resume Next
                uniqueValues.Add cell.Offset(0, 3).Value, CStr(cell.Offset(0, 3).Value)
                On Error GoTo 0
                
                ' Check value in column G and mark candidate in column L
                If cell.Offset(0, 4).Value < 23 Then
                    cell.Offset(0, 9).Value = "candidate"
                Else
                    cell.Offset(0, 9).Value = ""
                End If
            End If
        Next cell
        
        ' Count unique values and add to column E
        uniqueCount = uniqueValues.Count
        For Each cell In ws.Range("C2:C" & lastRow)
            If cell.Value = uniqueID Then
                cell.Offset(0, 2).Value = uniqueCount
            End If
        Next cell
        
        ' Second pass: Process all rows
        For Each cell In ws.Range("C2:C" & lastRow)
            If cell.Value = uniqueID Then
                baseValue = cell.Offset(0, 8).Value ' Column K
                lowestDiff = 9.99999999999999E+307
                Set lowestDiffCell = Nothing
                
                For Each compareCell In ws.Range("C2:C" & lastRow)
                    If compareCell.Value = uniqueID And compareCell.Address <> cell.Address Then
                        Dim diff As Double
                        diff = Abs(baseValue - compareCell.Offset(0, 8).Value)
                        If diff < lowestDiff Then
                            lowestDiff = diff
                            Set lowestDiffCell = compareCell
                        End If
                    End If
                Next compareCell
                
                ' Add values to columns M, N, O for all rows
                cell.Offset(0, 10).Value = lowestDiff ' Column M
                If Not lowestDiffCell Is Nothing Then
                    cell.Offset(0, 11).Value = lowestDiffCell.Offset(0, 8).Value ' Column N
                    cell.Offset(0, 12).Value = lowestDiffCell.Offset(0, 3).Value ' Column O
                End If
                
                ' Check for seq_error conditions (only for candidate rows)
                If cell.Offset(0, 9).Value = "candidate" Then
                    If cell.Offset(0, 10).Value < uniqueCount Or cell.Offset(0, 4).Value < 3 Then
                        cell.Offset(0, 13).Value = "seq_error" ' Column P
                    Else
                        cell.Offset(0, 13).Value = ""
                    End If
                Else
                    cell.Offset(0, 13).Value = ""
                End If
                
                ' Add "select" or "fail" to column Q
                If cell.Offset(0, 9).Value <> "candidate" And cell.Offset(0, 13).Value <> "seq_error" Then
                    cell.Offset(0, 14).Value = "select" ' Column Q
                ElseIf cell.Offset(0, 9).Value = "candidate" And cell.Offset(0, 13).Value = "seq_error" Then
                    cell.Offset(0, 14).Value = "fail" ' Column Q
                Else
                    cell.Offset(0, 14).Value = ""
                End If
            End If
        Next cell
        
        counter = counter + 1
    Next uniqueID
    
    MsgBox "Processing complete.", vbInformation
End Sub