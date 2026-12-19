VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form WFPform 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   2610
   ClientLeft      =   150
   ClientTop       =   435
   ClientWidth     =   4935
   Icon            =   "WFP.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2610
   ScaleWidth      =   4935
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton EndFormB 
      Caption         =   "Закрыть"
      Height          =   615
      Left            =   3480
      TabIndex        =   7
      Top             =   1800
      Width           =   1335
   End
   Begin VB.CommandButton Alisitskikh 
      Height          =   615
      Left            =   4200
      Picture         =   "WFP.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   1080
      Width           =   615
   End
   Begin VB.CommandButton HelpMePlease 
      Height          =   615
      Left            =   3480
      Picture         =   "WFP.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1080
      Width           =   615
   End
   Begin MSComDlg.CommonDialog Fbb1 
      Left            =   5760
      Top             =   1440
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton PatchInFile 
      Caption         =   "Применить исправление к файлу"
      Height          =   615
      Left            =   240
      TabIndex        =   3
      Top             =   1080
      Width           =   3135
   End
   Begin VB.CommandButton WinfileBrowser 
      Caption         =   "Обзор"
      Height          =   495
      Left            =   3480
      TabIndex        =   1
      ToolTipText     =   "Открывает диалоговое окно выбора файла"
      Top             =   480
      Width           =   1335
   End
   Begin VB.TextBox TxtBox 
      Height          =   285
      Left            =   240
      MousePointer    =   4  'Icon
      TabIndex        =   0
      Text            =   "C:\WINDOWS\WINFILE.EXE"
      Top             =   600
      Width           =   3135
   End
   Begin VB.Label ResultHere 
      Alignment       =   2  'Center
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Жду файла..."
      Height          =   495
      Left            =   240
      TabIndex        =   4
      Top             =   1800
      Width           =   3135
   End
   Begin VB.Label InfoBox 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Введите путь к файлу в текстовом поле или выберите файл"
      Height          =   495
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   4695
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "WFPform"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TARGET_SIZE As Long = 171312
Private Const OFF_SIG As Long = &HC0E9&
Private Const OFF_PATCH As Long = &HC0F0&
Private Const BUFSZ As Long = 16000

Private Sub Alisitskikh_Click()
    frmAbout.Show vbModal, Me
End Sub

Private Sub EndFormB_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Me.Caption = "W2K исправление даты в WINFILE.EXE"
    ResultHere.Caption = "Жду когда выберут файл..."
    If Trim$(Command$) <> "" Then
        TxtBox.Text = Trim$(Command$)
        DoPatch
    End If
End Sub

Private Sub HelpMePlease_Click()
    HelpMePleaseForm.Show vbModal, Me
End Sub

Private Sub WinfileBrowser_Click()
    On Error Resume Next
    Fbb1.Filter = "Исполняемые файлы (*.exe)|*.exe|Все файлы (*.*)|*.*"
    Fbb1.DialogTitle = "Выберите WINFILE.EXE"
    Fbb1.ShowOpen
    If Err.Number = 0 Then
        If Fbb1.FileName <> "" Then TxtBox.Text = Fbb1.FileName
    End If
End Sub

Private Sub PatchInFile_Click()
    DoPatch
End Sub

Private Sub DoPatch()
    Dim fPath As String, baseName As String, bakName As String
    Dim fnum As Integer, bnum As Integer, cnum As Integer
    Dim fSize As Long, pos As Long, chunk As Long
    Dim n As Integer, i As Long, dotPos As Long
    Dim s As String, sBuf As String
    Dim core As String, sigA As String, sigB As String
    Dim jz As String, tail2 As String, patch As String
    Dim errNum As Long

    On Error GoTo ErrHandler
    ResultHere.Caption = ""

    fPath = Trim$(TxtBox.Text)
    If Len(fPath) > 1 Then
        If Left$(fPath, 1) = """" And Right$(fPath, 1) = """" Then
            fPath = Mid$(fPath, 2, Len(fPath) - 2)
        End If
    End If
    If fPath = "" Then
        ResultHere.Caption = "Путь не указан."
        MsgBox "Путь не указан. Пожалуйста укажите путь", vbExclamation, "W2K исправление даты в WINFILE.EXE"
        Exit Sub
    End If

    cnum = FreeFile
    Open fPath For Input As #cnum
    Close #cnum

    fnum = FreeFile
    Open fPath For Binary Access Read Write As #fnum
    fSize = LOF(fnum)

    If fSize <> TARGET_SIZE Then
        Close #fnum
        ResultHere.Caption = "Это не тот WINFILE.EXE."
        MsgBox "Размер файла " & CStr(fSize) & " байт. Это не тот WINFILE.EXE" & vbCrLf & _
               "Нужный размер файла должен быть 171312 байт", _
               vbCritical, "Ошибка: Qtie"
        Exit Sub
    End If

    core = Chr$(&HB9) & Chr$(&HA) & Chr$(0) & Chr$(&H2B) & Chr$(&HD2) & Chr$(&HF7) & Chr$(&HF1)
    sigA = Chr$(&HB) & Chr$(&HC0)
    sigB = Chr$(&HD4) & Chr$(&HA)
    jz = Chr$(&H74)
    tail2 = Chr$(&H4) & Chr$(&H30)
    patch = Chr$(&HD4) & Chr$(&HA)

    s = Space$(13)
    If OFF_SIG + 13 > fSize Then
        Close #fnum
        ResultHere.Caption = "Файл слишком мал для проверки сигнатуры."
        MsgBox "Файл слишком мал для проверки сигнатуры", vbCritical, "Ошибка: Kurumi"
        Exit Sub
    End If
    Get #fnum, OFF_SIG + 1, s

    If Mid$(s, 1, 7) = core And Mid$(s, 8, 2) = sigB And _
       Mid$(s, 10, 1) = jz And Mid$(s, 12, 2) = tail2 Then
        Close #fnum
        ResultHere.Caption = "WINFILE.EXE не нуждается в исправлении"
        MsgBox "WINFILE.EXE не нуждается в исправлении", vbInformation, "W2K исправление даты в WINFILE.EXE"
        Exit Sub
    ElseIf Mid$(s, 1, 7) = core And Mid$(s, 8, 2) = sigA And _
           Mid$(s, 10, 1) = jz And Mid$(s, 12, 2) = tail2 Then
        dotPos = 0
        For i = Len(fPath) To 1 Step -1
            If Mid$(fPath, i, 1) = "." Then
                dotPos = i
                Exit For
            ElseIf Mid$(fPath, i, 1) = "\" Then
                Exit For
            End If
        Next i
        If dotPos > 0 Then
            baseName = Left$(fPath, dotPos - 1)
        Else
            baseName = fPath
        End If

        bakName = baseName & ".OLD"
        n = 0
        Do While Len(Dir$(bakName, vbNormal)) > 0
            n = n + 1
            If n > 999 Then
                Close #fnum
                ResultHere.Caption = "Все 999 резервных копий уже созданы."
                MsgBox "Все 999 возможных резервных копий уже созданы. Очистите каталог", _
                       vbCritical, "Редкая ошибка: yunyuniloveyou"
                Exit Sub
            End If
            bakName = baseName & "." & Right$("00" & CStr(n), 3)
        Loop

        ResultHere.Caption = "Сохраняю резервную копию в " & bakName & "..."
        Me.Refresh

        bnum = FreeFile
        Open bakName For Binary As #bnum
        pos = 1
        Do While pos <= fSize
            chunk = fSize - pos + 1
            If chunk > BUFSZ Then chunk = BUFSZ
            sBuf = Space$(chunk)
            Get #fnum, pos, sBuf
            Put #bnum, pos, sBuf
            pos = pos + chunk
        Loop
        Close #bnum

        Seek #fnum, 1
        Put #fnum, OFF_PATCH + 1, patch
        Close #fnum

        ResultHere.Caption = "Исправление WINFILE.EXE успешно."
        MsgBox "Исправление WINFILE.EXE успешно." & vbCrLf & _
               "Резервная копия: " & bakName, vbInformation, "WFY2KRUS"
        Exit Sub
    Else
        Close #fnum
        ResultHere.Caption = "Это не WINFILE.EXE или не локализация RU"
        MsgBox "Это не WINFILE.EXE или не локализация RU", vbCritical, "Ошибка: Yunyun"
        Exit Sub
    End If

ErrHandler:
    errNum = Err.Number
    On Error Resume Next
    Close
    Select Case errNum
        Case 53
            ResultHere.Caption = "Файл " & fPath & " не найден"
            MsgBox "Файл " & fPath & " не найден", vbCritical, "W2K исправление даты в WINFILE.EXE"
        Case 70
            ResultHere.Caption = "WINFILE.EXE доступен только для чтения"
            MsgBox "WINFILE.EXE доступен только для чтения", vbCritical, "Ошибка: Kurumi"
        Case Else
            ResultHere.Caption = "Не удалось открыть " & fPath & "."
            MsgBox "Не удалось открыть " & fPath & ".", vbCritical, "Ошибка: 42"
    End Select
End Sub


