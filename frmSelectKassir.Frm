VERSION 4.00
Begin VB.Form frmSelectKassir 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Выбор кассира"
   ClientHeight    =   1830
   ClientLeft      =   825
   ClientTop       =   1080
   ClientWidth     =   6690
   ControlBox      =   0   'False
   Height          =   2235
   Left            =   765
   LinkTopic       =   "Выбор кассира"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1830
   ScaleWidth      =   6690
   Top             =   735
   Width           =   6810
   Begin VB.CommandButton Command1 
      Caption         =   "ПРОДОЛЖИТЬ"
      Height          =   495
      Left            =   4800
      TabIndex        =   1
      Top             =   1200
      Width           =   1695
   End
   Begin VB.ComboBox ComboFIO 
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   6375
   End
End
Attribute VB_Name = "frmSelectKassir"
Attribute VB_Creatable = False
Attribute VB_Exposed = False

Private Sub Command1_Click()
pass = ComboFIO.ListIndex + 1
If pass = 0 Then
    MsgBox "Необходимо выбрать кассира"
Else
    frmKKM.lblKassir = "Кассир : " & ComboFIO.List(ComboFIO.ListIndex)
    Me.Hide
End If
End Sub



Private Sub Form_Load()
    Dim FileNum As Integer
    Dim FilePath As String
    Dim LineContent As String
    Dim lineNumber As Integer
    FilePath = App.Path & "\кассиры.txt"
    
    On Error GoTo ErrorHandler
    
    FileNum = FreeFile
    Open FilePath For Input As #FileNum
    
    Do While Not EOF(FileNum)
        Line Input #FileNum, LineContent
        ' Обработка строки
        If lineNumber > 0 Then ComboFIO.AddItem (LineContent)
        lineNumber = lineNumber + 1
    Loop
    
    Close #FileNum
    Exit Sub
    
ErrorHandler:
    MsgBox "Ошибка при чтении файла: " & err.Description
    If FileNum > 0 Then Close #FileNum
End Sub





