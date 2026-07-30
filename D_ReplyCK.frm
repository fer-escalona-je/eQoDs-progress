VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} D_ReplyCK 
   Caption         =   "Reply Form eQoD"
   ClientHeight    =   5910
   ClientLeft      =   120
   ClientTop       =   470
   ClientWidth     =   5430
   OleObjectBlob   =   "D_ReplyCK.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "D_ReplyCK"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public SelectedError As String
Public SelectedSubErrors As String
Private ErrorDict As Object

Private Sub CommandButtonC_Click()

End Sub

Private Sub Label1_Click()
End Sub

Private Sub Label2_Click()
End Sub

Private Sub Tool_Click()
End Sub

Private Sub UserForm_Initialize()

    On Error Resume Next

    CheckerChange.Enabled = False
    CheckerChange.Value = ""
    CommandButtonC.Enabled = False

    Tool.Caption = CStr(Tool_Number)
    Deliverable.Caption = CStr(DeliverableToCheck)

    Label1.Caption = "Select the number of errors that were found"
    Label1.Visible = False

    Label2.Caption = "Categories"
    Label2.Visible = False

    Set ErrorDict = CreateObject("Scripting.Dictionary")

    ErrorCombo.Clear
    SubErrorList.Clear
    SubErrorList.MultiSelect = 1

    ErrorCombo.Visible = False
    SubErrorList.Visible = False

    Select Case Form_Settings

        Case 1 ' Waiver
            OptionButton1.Enabled = False
            OptionButton2.Enabled = True
            OptionButton3.Enabled = False
            OptionButton4.Enabled = True
            OptionButton5.Enabled = False

        Case 2 ' Stress Analysis
            OptionButton1.Enabled = True
            OptionButton2.Enabled = False
            OptionButton3.Enabled = True
            OptionButton4.Enabled = True
            OptionButton5.Enabled = True

        Case 3 ' Several reviews and Appealed
            OptionButton1.Enabled = False
            OptionButton2.Enabled = False
            OptionButton3.Enabled = True
            OptionButton4.Enabled = True
            OptionButton5.Enabled = False

        Case Else ' New
            OptionButton1.Enabled = True
            OptionButton2.Enabled = False
            OptionButton3.Enabled = True
            OptionButton4.Enabled = True
            OptionButton5.Enabled = True

    End Select

    On Error GoTo 0

End Sub

Private Sub CancelButton_Click()
    Unload Me
End Sub

Private Sub OptionButton1_Click()
    CheckerChange.Enabled = False
    CheckerChange.Value = ""
    CheckerChange.Clear

    ShowErrorControls True
    LoadErrorOptionsFromExcel "MINOR"

    CommandButtonC.Enabled = True
End Sub

Private Sub OptionButton2_Click()
    CheckerChange.Enabled = False
    CheckerChange.Value = ""
    CheckerChange.Clear

    ShowErrorControls False

    CommandButtonC.Enabled = True
End Sub

Private Sub OptionButton3_Click()
    CheckerChange.Enabled = False
    CheckerChange.Value = ""
    CheckerChange.Clear

    ShowErrorControls False

    CommandButtonC.Enabled = True
End Sub

Private Sub OptionButton4_Click()
    CheckerChange.Enabled = False
    CheckerChange.Value = ""
    CheckerChange.Clear

    ShowErrorControls True
    LoadErrorOptionsFromExcel "REJECT"

    CommandButtonC.Enabled = True
End Sub

Private Sub OptionButton5_Click()
    Dim i As Long
    Dim j As Long
    Dim ccounter As Long
    Dim Checkers() As String
    Dim OutApp As Object

    CommandButtonC.Enabled = True
    CheckerChange.Enabled = True

    ShowErrorControls False

    On Error Resume Next
    Set OutApp = CreateObject("Outlook.Application")
    On Error GoTo 0
    Set OutApp = Nothing

    ccounter = 0
    CheckerChange.Clear

    For i = 0 To eQoD_Full_List
        If eQoD_List(i, 1) = DeliverableToCheck Then
            For j = 0 To ToolEngs
                If Engineers(j, eQoD_List(i, 4)) = "X" Then
                    ReDim Preserve Checkers(ccounter)
                    Checkers(ccounter) = CStr(Engineers(j, 1))
                    ccounter = ccounter + 1
                End If
            Next j
            Exit For
        End If
    Next i

    If ccounter > 0 Then
        CheckerChange.list = Checkers
    Else
        MsgBox "No checkers were found for this deliverable.", vbExclamation
    End If

End Sub

ublic Sub CommandButtonC_Click()

    Dim i As Long
    Dim Setfdbk As Long

    Setfdbk = 0

    For i = 1 To 5
        If Me.Controls("OptionButton" & i).Value = True Then
            Setfdbk = i
            Exit For
        End If
    Next i

    If Setfdbk = 0 Then
        MsgBox "Select an option before continuing.", vbExclamation
        Exit Sub
    End If

    Select Case Setfdbk

        Case 1
            gFilterValue = "Minor"

            If Trim$(ErrorCombo.Text) = "" Then
                MsgBox "Seleccione una categoría de error", vbExclamation
                Exit Sub
            End If

            SelectedError = Trim$(ErrorCombo.Text)
            SelectedSubErrors = GetSelectedSubErrors()

            If SelectedSubErrors = "" Then
                MsgBox "Seleccione al menos un suberror", vbExclamation
                Exit Sub
            End If

            GuardarEQODEnSheet1 CStr(Tool_Number), "", "", Date, "", "", "", "", CStr(SelectedError), CStr(SelectedSubErrors)

        Case 4
            gFilterValue = "Reject"

            If Trim$(ErrorCombo.Text) = "" Then
                MsgBox "Seleccione una categoría de error", vbExclamation
                Exit Sub
            End If

            SelectedError = Trim$(ErrorCombo.Text)
            SelectedSubErrors = GetSelectedSubErrors()

            If SelectedSubErrors = "" Then
                MsgBox "Seleccione al menos un suberror", vbExclamation
                Exit Sub
            End If

            GuardarEQODEnSheet1 CStr(Tool_Number), "", "", Date, "", "", "", "", CStr(SelectedError), CStr(SelectedSubErrors)

        Case 5
            NewChecker = CheckerChange.Value

            If Trim$(CStr(NewChecker)) = "" Then
                MsgBox "Select a new Checker", vbExclamation
                Exit Sub
            End If

            SelectedError = ""
            SelectedSubErrors = ""

        Case Else
            SelectedError = ""
            SelectedSubErrors = ""

    End Select

    G_ReplyConfirmation.Show
    Unload Me

End Sub

Private Sub ErrorCombo_Change()
    Dim Category As String

    Category = Trim$(ErrorCombo.Text)
    SubErrorList.Clear

    If Category <> "" Then
        If Not ErrorDict Is Nothing Then
            If ErrorDict.Exists(Category) Then
                PopulateSubErrorList Category
            End If
        End If
    End If
End Sub

Private Sub PopulateSubErrorList(ByVal Category As String)
    Dim innerDict As Object
    Dim itemText As Variant

    SubErrorList.Clear
    SubErrorList.MultiSelect = 1

    If ErrorDict Is Nothing Then Exit Sub
    If Not ErrorDict.Exists(Category) Then Exit Sub

    Set innerDict = ErrorDict(Category)

    For Each itemText In innerDict.Keys
        SubErrorList.AddItem CStr(itemText)
    Next itemText
End Sub

Private Function GetSelectedSubErrors() As String
    Dim i As Long
    Dim arr() As String
    Dim c As Long

    c = 0

    For i = 0 To SubErrorList.ListCount - 1
        If SubErrorList.Selected(i) Then
            ReDim Preserve arr(c)
            arr(c) = Trim$(SubErrorList.list(i))
            c = c + 1
        End If
    Next i

    If c > 0 Then
        GetSelectedSubErrors = Join(arr, ", ")
    Else
        GetSelectedSubErrors = ""
    End If
End Function

Private Sub LoadErrorOptionsFromExcel(ByVal modeType As String)
    Dim workbookPath As String
    Dim xlApp As Object
    Dim wb As Object
    Dim ws As Object
    Dim lastRow As Long
    Dim i As Long
    Dim Category As Variant
    Dim itemText As String
    Dim innerDict As Object
    Dim sheetFound As Boolean

    On Error GoTo ExcelError

    ErrorCombo.Clear
    SubErrorList.Clear

    If ErrorDict Is Nothing Then
        Set ErrorDict = CreateObject("Scripting.Dictionary")
    Else
        ErrorDict.RemoveAll
    End If

    workbookPath = "F:\Trainings and Tech Learning\Macros For QOD Tracking\DataBase\DataBase_eQoDs_rejectedOptions.xlsx"

    If Dir(workbookPath) = "" Then
        MsgBox "No se encontró el archivo:" & vbCrLf & workbookPath, vbCritical
        Exit Sub
    End If

    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = False
    xlApp.DisplayAlerts = False

    Set wb = xlApp.Workbooks.Open(workbookPath, ReadOnly:=True)

    sheetFound = False

    On Error Resume Next
    Set ws = wb.Worksheets("sheet4")
    If Not ws Is Nothing Then sheetFound = True
    On Error GoTo ExcelError

    If sheetFound = False Then
        Set ws = wb.Worksheets(1)
    End If

    lastRow = ws.Cells(ws.Rows.Count, 2).End(-4162).row

    If lastRow < 2 Then
        MsgBox "La hoja no contiene datos válidos en la columna B para categorías.", vbExclamation
        GoTo SafeExit
    End If

    For i = 2 To lastRow
        Category = Trim$(CStr(ws.Cells(i, 2).Value & ""))
        itemText = Trim$(CStr(ws.Cells(i, 3).Value & ""))

        If Category <> "" And itemText <> "" Then
            If Not ErrorDict.Exists(Category) Then
                Set innerDict = CreateObject("Scripting.Dictionary")
                innerDict.Add itemText, itemText
                ErrorDict.Add Category, innerDict
            Else
                Set innerDict = ErrorDict(Category)
                If Not innerDict.Exists(itemText) Then
                    innerDict.Add itemText, itemText
                End If
            End If
        End If
    Next i

    If ErrorDict.Count = 0 Then
        MsgBox "No se cargaron categorías. Revisa que la columna B tenga categorías y la columna C suberrores.", vbExclamation
        GoTo SafeExit
    End If

    For Each Category In ErrorDict.Keys
        ErrorCombo.AddItem CStr(Category)
    Next Category

    If ErrorCombo.ListCount = 0 Then
        MsgBox "No se pudo llenar la ComboBox con categorías.", vbExclamation
    End If

SafeExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close False
    If Not xlApp Is Nothing Then xlApp.Quit
    Set ws = Nothing
    Set wb = Nothing
    Set xlApp = Nothing
    Set innerDict = Nothing
    Exit Sub

ExcelError:
    MsgBox "Error cargando categorías desde Excel:" & vbCrLf & Err.Number & " - " & Err.Description, vbCritical
    Resume SafeExit
End Sub

Private Sub ShowErrorControls(ByVal showControls As Boolean)
    ErrorCombo.Visible = showControls
    SubErrorList.Visible = showControls
    Label1.Visible = showControls
    Label2.Visible = showControls

    If showControls Then
        Label2.Caption = "Categories"
    End If

    If Not showControls Then
        ErrorCombo.Clear
        SubErrorList.Clear

        If Not ErrorDict Is Nothing Then
            ErrorDict.RemoveAll
        End If

        SelectedError = ""
        SelectedSubErrors = ""
    End If
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Unload Me
    End If
End Sub


  1 8     7 0 6   1 8 	 7 0 7   1 8     7 0 8   1 8     7 0 9   1 8     7 1 0   1 8     7 1 1   1 8 	 7 1 2   1 8 	 7 1 3   1 8     7 1 4   1 8     7 1 5   1 8     7 1 6   1 8     7 1 7   1 8 	 7 1 8   1 8 	 7 1 9   1 8     7 2 0   1 8     7 2 1   1 8     7 2 2   1 8     7 2 3   1 8 	 7 2 4   2 8 	 7 2 5   1 8     7 2 6   1 8     7 2 7   1 0 	 7 2 8   1 4     7 2 9   2 8 	 7 3 0   2 8 	 7 3 1   2 8 	 7 3 2   2 8 * 	 7 3 3   2 6 	 7 5 0   2 0 	 7 5 1   1 8 	 7 5 2   0 9     7 5 3   0 7   	 7 5 4   0 7