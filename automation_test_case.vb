Sub UpdateEmbeddedTestCases()
    Dim ws As Worksheet
    Dim rng As Range, cell As Range
    Dim RegEx As Object, Matches As Object, Match As Object
    Dim strInput As String
    Dim numVal As Long
    Dim i As Integer
    Dim newStr As String
    
    ' Set the worksheet (ActiveSheet)
    Set ws = ActiveSheet
    
    ' 1. SETUP REGULAR EXPRESSIONS
    ' We use Late Binding so you don't need to add manual references.
    Set RegEx = CreateObject("VBScript.RegExp")
    With RegEx
        .Global = True           ' Find ALL instances in a cell, not just the first
        .IgnoreCase = True       ' Catch "test case" or "TEST CASE"
        ' Pattern Explanation:
        ' Test Case     -> looks for the literal words
        ' \s+           -> looks for one or more spaces (handles messy extra spaces)
        ' (\d+)         -> captures the number (0-9)
        .Pattern = "Test Case\s+(\d+)"
    End With
    
    ' 2. DEFINE RANGE (OPTIMIZED)
    ' Only look at cells with text to save time on large sheets
    On Error Resume Next
    Set rng = ws.UsedRange.SpecialCells(xlCellTypeConstants, xlTextValues)
    On Error GoTo 0
    
    If rng Is Nothing Then
        MsgBox "No text cells found."
        Exit Sub
    End If
    
    ' Speed up processing
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    ' 3. LOOP THROUGH CELLS
    For Each cell In rng
        strInput = cell.Value
        
        ' Only proceed if the pattern exists in the cell
        If RegEx.Test(strInput) Then
            Set Matches = RegEx.Execute(strInput)
            
            ' Loop backwards through matches.
            ' We must loop backwards because if we replace text at the beginning
            ' of the string, the character positions for later matches would change.
            For i = Matches.Count - 1 To 0 Step -1
                Set Match = Matches.Item(i)
                
                ' SubMatches(0) is the number we captured with (\d+)
                ' We use Val() to convert the string digit to a number safely
                numVal = Val(Match.SubMatches(0))
                
                ' Check the range requirement: 5 to 85
                If numVal >= 5 And numVal <= 85 Then
                    ' Calculate the new number
                    Dim newVal As Long
                    newVal = numVal - 3
                    
                    ' RECONSTRUCT THE STRING
                    ' 1. Text before the match
                    ' 2. "Test Case " + new number
                    ' 3. Text after the match
                    
                    ' Note: We hardcode "Test Case " here to normalize messy spacing (e.g. "Test Case  5" becomes "Test Case 2")
                    strInput = Left(strInput, Match.FirstIndex) & _
                               "Test Case " & newVal & _
                               Mid(strInput, Match.FirstIndex + Match.Length + 1)
                End If
            Next i
            
            ' Update the cell with the modified string
            cell.Value = strInput
        End If
    Next cell
    
    ' Restore settings
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    
    MsgBox "Update Complete!"

End Sub