Sub HighlightSpecificRowsAndAddYesForUniqueIDsWithCondition()
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim rng As Range
    Dim lightGrey As Long
    Dim darkGrey As Long
    Dim currentColor As Long
    Dim currentID As String
    Dim cell As Range
    Dim selectFound As Boolean
    Dim firstOccurrence As Long
    
    ' Set the worksheet to the active sheet
    Set ws = ActiveSheet
    
    ' Find the last row in column B
    lastRow = ws.Cells(ws.Rows.Count, "B").End(xlUp).Row
    
    ' Define colors
    lightGrey = RGB(211, 211, 211) ' Light Grey
    darkGrey = RGB(169, 169, 169)  ' Dark Grey
    
    ' Initialize variables
    currentColor = lightGrey
    currentID = ""
    selectFound = False
    firstOccurrence = 0
    
    ' Loop through each cell in column B
    For Each cell In ws.Range("B1:B" & lastRow)
        ' Check if the cell value is different from the current ID
        If cell.Value <> currentID Then
            ' Check if the previous unique ID had "select" in column N
            If Not selectFound And firstOccurrence > 0 Then
                ' Add "yes" to column Q for the first occurrence of the previous unique ID
                ws.Cells(firstOccurrence, "Q").Value = "yes"
            End If
            
            currentID = cell.Value
            If currentColor = lightGrey Then
                currentColor = darkGrey
            Else
                currentColor = lightGrey
            End If
            
            ' Reset selectFound and firstOccurrence for the new unique ID
            selectFound = False
            firstOccurrence = cell.Row
        End If
        
        ' Check if "select" is found in column N for the current unique ID
        If ws.Cells(cell.Row, "N").Value = "select" Then
            selectFound = True
        End If
        
        ' Highlight the row
        ws.Range("A" & cell.Row & ":D" & cell.Row).Interior.Color = currentColor
    Next cell
    
    ' Check if the last unique ID had "select" in column N
    If Not selectFound And firstOccurrence > 0 Then
        ' Add "yes" to column Q for the first occurrence of the last unique ID
        ws.Cells(firstOccurrence, "Q").Value = "yes"
    End If
    
    MsgBox "Highlighting and adding 'yes' for unique IDs based on 'select' in column N complete!", vbInformation
End Sub
