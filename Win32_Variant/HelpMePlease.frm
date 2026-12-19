VERSION 5.00
Begin VB.Form HelpMePleaseForm 
   Caption         =   "Справка"
   ClientHeight    =   3705
   ClientLeft      =   90
   ClientTop       =   375
   ClientWidth     =   4560
   Icon            =   "HelpMePlease.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3705
   ScaleWidth      =   4560
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton ByeByeGgg 
      Caption         =   "Закрыть"
      Height          =   735
      Left            =   120
      TabIndex        =   1
      Top             =   2760
      Width           =   4335
   End
   Begin VB.TextBox InfoTextForAll 
      Height          =   2295
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   240
      Width           =   4215
   End
End
Attribute VB_Name = "HelpMePleaseForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Load()
    InfoTextForAll.Text = _
        "Исправление даты в WINFILE.EXE" & vbCrLf & vbCrLf & _
        "Лечит баг Диспетчера файлов, при котором после" & vbCrLf & _
        "1999 года дата показывается как ""1/1/:0"" вместо ""1/1/00""." & vbCrLf & _
        "Данный баг лечится заменой 2 байт по смещению 0xC0F0: 0B C0 на D4 0A." & vbCrLf & vbCrLf & _
        "Как пользоваться:" & vbCrLf & _
        "1. Укажите путь к WINFILE.EXE в текстовом поле или нажмите ""Обзор"" и выберите файл мышкой" & vbCrLf & _
        "2. Нажмите ""Применить исправление к файлу"" " & vbCrLf & vbCrLf & _
        "Перед изменением создается резервная копия: .OLD" & vbCrLf & _
        "Размер файла должен быть ровно 171312 байт." & vbCrLf & _
        "Если не совпал размер - файл не трогается." & vbCrLf & _
        "Патч применяется только к русской WfW 3.11." & vbCrLf & _
        "Если файл не открывается на запись - снимите атрибут ""только чтение"" и проверьте что файл WINFILE.EXE не запущен."
End Sub

Private Sub ByeByeGgg_Click()
    Unload Me
End Sub

