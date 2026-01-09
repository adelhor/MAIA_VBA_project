Attribute VB_Name = "Module1"
Option Explicit

'==============================
'2025-12-01
'Adelina Horon
'1. Macro created
'2026-01-08
'1.Changed text boxes to combo boxes (home and host city
'2. Added new functions: funcColumnNamingHome and funcColumnNamingHost to get column number, not just boolean value
'3. In UserForm_Initialize procedure added only unique values of home and host cities to the combo boxes


Public strHomeCity As String
Public strHostCity As String
Public strIndexType As String

Function funcFindingIndex(strHomeCity, strHostCity, strIndexType) As Variant
 
    Dim ws As Worksheet
    Dim lngLastRow As Long
    Dim lngLastCol As Long
    Dim rngHomeCol As Range
    Dim rngHostCol As Range
    Dim i As Integer
    Dim j As Integer
    Dim blnMatchFound As Boolean
    
    Set ws = ThisWorkbook.Sheets("Data")
    Set rngHomeCol = ws.Rows(1).Find(What:="Home City", LookAt:=xlWhole) 'efficient way to find proper colunm - using Find method
    Set rngHostCol = ws.Rows(1).Find(What:="Host City", LookAt:=xlWhole)
    
    lngLastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row 'last row in data
    lngLastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column 'last column in data
    blnMatchFound = False
    
    'loop through home and host column to find the match and if found look for index based on given index type
    For i = 2 To lngLastRow
        If UCase(ws.Cells(i, rngHomeCol.Column).Value) = UCase(strHomeCity) And UCase(ws.Cells(i, rngHostCol.Column).Value) = UCase(strHostCity) Then
            blnMatchFound = True
            For j = 1 To lngLastCol
                If ws.Cells(1, j).Value = strIndexType Then
                    funcFindingIndex = ws.Cells(i, j).Value
                    Exit Function
                End If
            Next j
        End If
    Next i
    
    'match wasn't found
    If blnMatchFound = False Then
        MsgBox ("No match found!")
    End If
    
End Function

' Helper function to check if a sheet exists in a workbook
Function funcSheetExists(strSheetName As String, wb As Workbook) As Boolean
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = wb.Sheets(strSheetName)
    funcSheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function

' Helper function to check if column 'home city' is in the worksheet 'Data' and return the column number
Public Function funcColumnNamingHome(ws As Worksheet) As Long
    Dim rngHomeCol As Range
    
    ' Try to find "Home City" column in first row
    Set rngHomeCol = ws.Rows(1).Find(What:="Home City", LookAt:=xlWhole)
    If rngHomeCol Is Nothing Then
        funcColumnNamingHome = 0
        Exit Function
    Else
            funcColumnNamingHome = rngHomeCol.Column
    End If
    
End Function

' Helper function to check if column 'host city' is in the worksheet 'Data' and to get the column number
Public Function funcColumnNamingHost(ws As Worksheet) As Long
    Dim rngHostCol As Range
    
    ' Try to find "Host City" column in first row
    Set rngHostCol = ws.Rows(1).Find(What:="Host City", LookAt:=xlWhole)
    If rngHostCol Is Nothing Then
        funcColumnNamingHost = 0
        Exit Function
    Else
            funcColumnNamingHost = rngHostCol.Column
    End If
    
End Function


'Starting procedure
Sub procRunMacro()
    Dim wb As Workbook
    Dim ws As Worksheet
    Set wb = ThisWorkbook
    
    If Not funcSheetExists("Data", wb) Then
        MsgBox "Required sheet 'Data' is missing", vbCritical, "Error"
        Exit Sub
    End If
    
    Set ws = wb.Sheets("Data")
    If funcColumnNamingHome(ws) = 0 Then
        MsgBox "Column 'Home City' not found in 'Data' sheet.", vbCritical, "Missing Column"
        Exit Sub
    End If
    
    If funcColumnNamingHost(ws) = 0 Then
        MsgBox "Column 'Host City' not found in 'Data' sheet.", vbCritical, "Missing Column"
        Exit Sub
    End If

    Unload frmInputs 'everytime clean the controls in userform
    frmInputs.Show 'show userform to retrive inputs
    
End Sub

