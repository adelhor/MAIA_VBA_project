VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmInputs 
   Caption         =   "Inputs Form"
   ClientHeight    =   4395
   ClientLeft      =   120
   ClientTop       =   468
   ClientWidth     =   4548
   OleObjectBlob   =   "frmInputs.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmInputs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Cleaning all boxes in the user form
Private Sub ClearForm()
    cboType.Value = ""
    cboHomeCity.Value = ""
    cboHostCity.Value = ""
End Sub

Private Sub UserForm_Initialize()
    ClearForm
    Dim ws As Worksheet
    Dim lngLastCity As Long
    Dim cityName As String
    Dim colCities As Collection
    Dim lngColHome As Long
    Dim lngColHost As Long
    Dim Item As Variant
    Dim i As Long
    
    Set ws = ThisWorkbook.Sheets("Data")

    'Creating the drop down for Home City - only unique values
    lngColHome = funcColumnNamingHome(ws)
    If lngColHome <> 0 Then
        Set colCities = New Collection
        lngLastCity = ws.Cells(ws.Rows.Count, lngColHome).End(xlUp).Row
    
        On Error Resume Next ' ignore error when adding duplicates
        For i = 2 To lngLastCity
            cityName = Trim(ws.Cells(i, lngColHome).Value)
            If cityName <> "" Then
                colCities.Add cityName, cityName ' key = value; duplicates run error
            End If
        Next i
        On Error GoTo 0
        
        With Me.cboHomeCity
            .Clear
            .Style = fmStyleDropDownList
            For Each Item In colCities
                .AddItem Item
            Next Item
        End With
    End If
    
    'Creating the drop down for Host City - only unique values
    lngColHost = funcColumnNamingHost(ws)
    If lngColHost <> 0 Then
        Set colCities = New Collection
        lngLastCity = ws.Cells(ws.Rows.Count, lngColHost).End(xlUp).Row
    
        On Error Resume Next ' ignore error when adding duplicates
        For i = 2 To lngLastCity
            cityName = Trim(ws.Cells(i, lngColHost).Value)
            If cityName <> "" Then
                colCities.Add cityName, cityName ' key = value; duplicates run error
            End If
        Next i
        On Error GoTo 0
        
        With Me.cboHostCity
            .Clear
            .Style = fmStyleDropDownList
            For Each Item In colCities
                .AddItem Item
            Next Item
        End With
    End If
    
    With Me.cboType
            .Style = fmStyleDropDownList 'restrict to dropdown list only
            .Clear
            .AddItem "Total Index"
            .AddItem "Total Index Excl Util"
            .AddItem "Total Index Excl Trans"
            .AddItem "Total Index Excl Util And Trans"
    End With
End Sub

Private Sub cmdSubmit_Click()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim intIndex As Variant
    Dim rngIndexType As Range
    ' Validate Home City
    If Trim(Me.cboHomeCity.Text) = "" Then
        MsgBox "Please enter Home City.", vbExclamation
        Exit Sub
    End If
    
    ' Validate Host City
    If Trim(Me.cboHostCity.Text) = "" Then
        MsgBox "Please enter Host City.", vbExclamation
        Exit Sub
    End If
    
    ' Validate Index Type
    'Check if the index type was chosen
    If Me.cboType.Text = "" Then
        MsgBox "Please select Index Type.", vbExclamation
        Exit Sub
    End If
    
    'Check if index type from drop-down is found in data set
    Set wb = ThisWorkbook
    Set ws = wb.Sheets("Data")
    Set rngIndexType = ws.Rows(1).Find(What:=Me.cboType.Text, LookAt:=xlWhole)
    If rngIndexType Is Nothing Then
        MsgBox "Please check naming for index types in data set.", vbExclamation
        Exit Sub
    End If
    
    strHomeCity = cboHomeCity.Text
    strHostCity = cboHostCity.Text
    strIndexType = cboType.Text
    
    intIndex = funcFindingIndex(strHomeCity, strHostCity, strIndexType)
    If Not IsEmpty(intIndex) Then
            MsgBox ("The " & strIndexType & " from " & StrConv(strHomeCity, vbProperCase) & " to " & StrConv(strHostCity, vbProperCase) & " equals " & intIndex)
    End If
    'Me.Hide
 End Sub

Private Sub cmdExit_Click()
    Me.Hide
End Sub

Private Sub cmdClear_Click()
    ClearForm
End Sub
