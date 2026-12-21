VERSION 4.00
Begin VB.Form frmKKM 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   6750
   ClientLeft      =   2400
   ClientTop       =   3705
   ClientWidth     =   5925
   Height          =   7155
   Left            =   2340
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6750
   ScaleWidth      =   5925
   ShowInTaskbar   =   0   'False
   Top             =   3360
   Width           =   6045
   Begin Threed.SSPanel sspKKM 
      Height          =   6705
      Left            =   30
      TabIndex        =   0
      Top             =   45
      Width           =   5925
      _Version        =   65536
      _ExtentX        =   10451
      _ExtentY        =   11827
      _StockProps     =   15
      Caption         =   "ОСНОВНЫЕ  КАССОВЫЕ  ОПЕРАЦИИ "
      BackColor       =   -2147483633
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   204
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BevelInner      =   1
      Alignment       =   6
      Begin VB.Frame Frame1 
         Caption         =   "СВОЙСТВА ККМ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1900
         Left            =   180
         TabIndex        =   23
         Top             =   3800
         Width           =   5640
         Begin VB.Label lblKassir 
            Caption         =   "Кассир : "
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   204
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   135
            TabIndex        =   35
            Top             =   1530
            UseMnemonic     =   0   'False
            Width           =   5400
         End
         Begin VB.Label lblErrorKKM 
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   204
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Left            =   1000
            TabIndex        =   31
            Top             =   1230
            Width           =   4500
         End
         Begin VB.Label lblStatusKKM 
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   204
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   1000
            TabIndex        =   30
            Top             =   930
            Width           =   4500
         End
         Begin VB.Label lblTimeKKM 
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   204
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   1000
            TabIndex        =   29
            Top             =   630
            Width           =   4500
         End
         Begin VB.Label lblDateKKM 
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   204
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   240
            Left            =   1000
            TabIndex        =   28
            Top             =   315
            Width           =   4500
         End
         Begin VB.Label Label4 
            Caption         =   "Ошибки :"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   204
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   135
            TabIndex        =   27
            Top             =   1230
            Width           =   1395
         End
         Begin VB.Label Label3 
            Caption         =   "Режим :"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   204
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   135
            TabIndex        =   26
            Top             =   930
            Width           =   1395
         End
         Begin VB.Label Label2 
            Caption         =   "Время :"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   204
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   135
            TabIndex        =   25
            Top             =   630
            Width           =   1395
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "Дата :"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   204
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   135
            TabIndex        =   24
            Top             =   315
            Width           =   1395
         End
      End
      Begin VB.CommandButton cmdExitKKM 
         Cancel          =   -1  'True
         Caption         =   "ВЫХОД"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   630
         Left            =   4905
         TabIndex        =   22
         Top             =   5800
         Width           =   930
      End
      Begin VB.TextBox txtKKM 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00000000&
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   735
         Left            =   225
         Locked          =   -1  'True
         TabIndex        =   12
         Text            =   "0"
         Top             =   450
         Width           =   2760
      End
      Begin Threed.SSCommand cmdKKM 
         Height          =   645
         Index           =   6
         Left            =   2610
         TabIndex        =   34
         Top             =   5800
         Width           =   2265
         _Version        =   65536
         _ExtentX        =   3995
         _ExtentY        =   1138
         _StockProps     =   78
         Caption         =   "ОТЧЕТ БЕЗ ГАШЕНИЯ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   3
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdKKM 
         Height          =   645
         Index           =   5
         Left            =   180
         TabIndex        =   33
         Top             =   5800
         Width           =   2400
         _Version        =   65536
         _ExtentX        =   4233
         _ExtentY        =   1138
         _StockProps     =   78
         Caption         =   "ОТЧЕТ С ГАШЕНИЕМ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   3
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdKKM 
         Height          =   645
         Index           =   4
         Left            =   3105
         TabIndex        =   32
         Top             =   3150
         Width           =   2625
         _Version        =   65536
         _ExtentX        =   4630
         _ExtentY        =   1138
         _StockProps     =   78
         Caption         =   "ДЕНЕЖНЫЙ ЯЩИК"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   3
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   15
         Left            =   1980
         TabIndex        =   21
         Top             =   2460
         Width           =   1005
         _Version        =   65536
         _ExtentX        =   1773
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "-"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdKKM 
         Height          =   650
         Index           =   3
         Left            =   3105
         TabIndex        =   20
         Top             =   1130
         Width           =   2625
         _Version        =   65536
         _ExtentX        =   4630
         _ExtentY        =   1138
         _StockProps     =   78
         Caption         =   "ПРОДОЛЖИТЬ ПЕЧАТЬ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   3
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdKKM 
         Height          =   650
         Index           =   2
         Left            =   3105
         TabIndex        =   19
         Top             =   2480
         Width           =   2625
         _Version        =   65536
         _ExtentX        =   4630
         _ExtentY        =   1138
         _StockProps     =   78
         Caption         =   "ОТРЕЗАТЬ ЧЕК"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   3
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdKKM 
         Height          =   650
         Index           =   1
         Left            =   3105
         TabIndex        =   18
         Top             =   1800
         Width           =   2625
         _Version        =   65536
         _ExtentX        =   4630
         _ExtentY        =   1138
         _StockProps     =   78
         Caption         =   "СБРОСИТЬ ЧЕК"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   3
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdKKM 
         Height          =   650
         Index           =   0
         Left            =   3105
         TabIndex        =   17
         Top             =   450
         Width           =   2625
         _Version        =   65536
         _ExtentX        =   4630
         _ExtentY        =   1138
         _StockProps     =   78
         Caption         =   "ПРОДАЖА НА СУММУ"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelWidth      =   3
         Font3D          =   2
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   14
         Left            =   1980
         TabIndex        =   16
         Top             =   3060
         Width           =   1005
         _Version        =   65536
         _ExtentX        =   1773
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "="
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   13
         Left            =   1380
         TabIndex        =   15
         Top             =   3060
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "С"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   12
         Left            =   1980
         TabIndex        =   14
         Top             =   1860
         Width           =   1005
         _Version        =   65536
         _ExtentX        =   1773
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "+"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   11
         Left            =   1980
         TabIndex        =   13
         Top             =   1260
         Width           =   1005
         _Version        =   65536
         _ExtentX        =   1773
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "x"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   0
         Left            =   180
         TabIndex        =   11
         Top             =   3060
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "0"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   1
         Left            =   180
         TabIndex        =   10
         Top             =   1260
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   2
         Left            =   780
         TabIndex        =   9
         Top             =   1260
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "2"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   3
         Left            =   1380
         TabIndex        =   8
         Top             =   1260
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "3"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   4
         Left            =   180
         TabIndex        =   7
         Top             =   1860
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "4"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   5
         Left            =   780
         TabIndex        =   6
         Top             =   1860
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "5"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   6
         Left            =   1380
         TabIndex        =   5
         Top             =   1860
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "6"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   7
         Left            =   180
         TabIndex        =   4
         Top             =   2460
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "7"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   8
         Left            =   780
         TabIndex        =   3
         Top             =   2460
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "8"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   9
         Left            =   1380
         TabIndex        =   2
         Top             =   2460
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   "9"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin Threed.SSCommand cmdCalc 
         Height          =   600
         Index           =   10
         Left            =   780
         TabIndex        =   1
         Top             =   3060
         Width           =   600
         _Version        =   65536
         _ExtentX        =   1058
         _ExtentY        =   1058
         _StockProps     =   78
         Caption         =   ","
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   204
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
End
Attribute VB_Name = "frmKKM"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
Dim strKKM As String 'строковое значение выражения
Dim dKKM As Double 'числовое значение
Dim bpoint As Boolean 'флаг точки
Dim dA As Double 'первое число
Dim dB As Double 'второе число
Dim dC As Double 'результат
Dim Process As Byte 'действие:(+ 10);(* 20);(- 30)(= 100);
'Калькулятор выполняет два основных действия сложение и умножение
Private Sub cmdCalc_Click(Index As Integer)
    Select Case Index
        Case 10 ' запятая
            If bpoint = False Then
                bpoint = True
                frmKKM.txtKKM.Text = strKKM & ","
                strKKM = frmKKM.txtKKM.Text
            End If

        Case 13 ' сброс
            dA = 0
            dB = 0
            Process = 0
            dKKM = 0
            bpoint = False
            strKKM = "0"
            frmKKM.txtKKM.Text = "0"

        Case 11, 12, 14, 15 ' математические операции и "равно"
            dB = dKKM
            Select Case Process
                Case 10
                    dKKM = Int((CCur(dA) + CCur(dB)) * 100 + 0.5@) / 100
                Case 20
                    dKKM = Int(CCur(dA * dB) * 100 + 0.5@) / 100
                Case 30
                    dKKM = Int((CCur(dA) - CCur(dB)) * 100 + 0.5@) / 100
            End Select

            frmKKM.txtKKM.Text = Format$(dKKM, "###0.00")
            dA = dKKM
            bpoint = False
            strKKM = "0"

            Select Case Index
                Case 11: Process = 20 ' умножение
                Case 12: Process = 10 ' сложение
                Case 14: Process = 0  ' равно
                Case 15: Process = 30 ' вычитание
            End Select

        Case Else ' цифры 0-9
            If strKKM = "0" Then
                frmKKM.txtKKM.Text = CStr(Index)
            Else
                frmKKM.txtKKM.Text = strKKM & CStr(Index)
            End If
            dKKM = CDbl(frmKKM.txtKKM.Text)
            strKKM = frmKKM.txtKKM.Text
    End Select
End Sub





Private Sub cmdExitKKM_Click()
    dA = 0
    dB = 0
    dC = 0
    Process = 0
    dKKM = 0
    bpoint = False
    strKKM = "0"
    frmKKM.txtKKM.Text = "0"

    frmKKM.Hide
End Sub

Private Sub cmdKKM_Click(Index As Integer)
    Dim i           As Integer
    Dim t           As Date
    Dim strInput    As String
    Dim curPrice    As Currency
    Dim curSumma    As Currency
    Dim dblQuantity As Double
    Dim curTotal    As Currency

    On Error GoTo errHandler

    giErrorKKM = 0
    gsErrorKKM = ""

    Select Case Index
        Case 0    'продажа
            strInput = Trim$(frmKKM.txtKKM.Text)

            If frmKKM.txtKKM.Visible = True Then
                curPrice = Int(CCur(gdPrice) * 100 + 0.5@) / 100
                curSumma = CCur(strInput)

                If (curSumma > 0) And (curPrice > 0) Then
                    ' Количество газа с точностью до 0.1 (математическое округление)
                    dblQuantity = Int((curSumma / curPrice) * 10 + 0.5) / 10

                    ' Точный расчёт в Currency без перехода в Double (количество переводим в целые десятые доли)
                    curTotal = Int(curPrice * CLng(dblQuantity * 10) * 10 + 0.5@) / 100

                    If (vbYes = MsgBox("Количество:  " & dblQuantity & Chr$(13) _
                                & "Цена:  " & Format$(curPrice, "0.00") & Chr$(13) _
                                & "Сумма:  " & Format$(curTotal, "0.00") & Chr$(13) & Chr$(13) _
                                & "Продолжить?", vbYesNo + vbQuestion + vbDefaultButton2, "ККМ")) Then

                        ' Регистрация продажи
                        DrvFR.Password = pass
                        DrvFR.CheckType = 1 'Операция - приход
                        DrvFR.Quantity = dblQuantity
                        DrvFR.Price = curPrice
                        DrvFR.Department = 1
                        DrvFR.Tax1 = 11
                        DrvFR.Tax2 = 0
                        DrvFR.Tax3 = 0
                        DrvFR.Tax4 = 0
                        DrvFR.StringForPrinting = "Газ природный (м.куб.)"
                        DrvFR.PaymentTypeSign = 4 'Признак способа расчета (Полный расчет)
                        DrvFR.PaymentItemSign = 1 'Признак предмета расчета (Товар)
                        DrvFR.FNOperation

                        giErrorKKM = DrvFR.ResultCode
                        gsErrorKKM = DrvFR.ResultCodeDescription

                        If giErrorKKM = 0 Then
                            ' Подводим итог: касса сама запишет точную сумму в DrvFR.Summ1
                            DrvFR.Password = pass
                            DrvFR.CheckSubTotal 'Подводим итог чека, т.е. в Summ1 заносим все Sale

                            giErrorKKM = DrvFR.ResultCode
                            gsErrorKKM = DrvFR.ResultCodeDescription

                            ' Жёсткая сверка: совпадает ли итог кассы с суммой из диалогового окна
                            If (giErrorKKM = 0) And (DrvFR.summ1 <> curTotal) Then
                                giErrorKKM = -1
                                gsErrorKKM = "Расхождение сумм! На экране: " & curTotal & ", на кассе: " & DrvFR.summ1
                            End If

                            If giErrorKKM = 0 Then
                                'Закрытие чека с печатью(отрезка по умалчанию выставляется в таблице свойств ККМ)
                                DrvFR.Password = pass
                                'DrvFR.summ1 = curTotal  '(summ1 уже забит самой ККМ на основе цены и количества)
                                DrvFR.Summ2 = 0
                                DrvFR.Summ3 = 0
                                DrvFR.Summ4 = 0
                                DrvFR.DiscountOnCheck = 0 'Скидок нет
                                DrvFR.Tax1 = 11
                                DrvFR.Tax2 = 0
                                DrvFR.Tax3 = 0
                                DrvFR.Tax4 = 0
                                DrvFR.StringForPrinting = ""
                                DrvFR.FNCloseCheckEx

                                giErrorKKM = DrvFR.ResultCode
                                gsErrorKKM = DrvFR.ResultCodeDescription
                            End If

                            ' Если CheckSubTotal, сверка или CloseCheck вернули ошибку — отменяем открытый чек
                            If giErrorKKM <> 0 Then
                                DrvFR.Password = pass
                                DrvFR.CancelCheck
                            End If
                        End If
                    End If
                End If
            End If

        Case 1    'сбросить чек
            DrvFR.Password = pass
            DrvFR.CancelCheck
            giErrorKKM = DrvFR.ResultCode
            gsErrorKKM = DrvFR.ResultCodeDescription

        Case 2    'отрезать чек
            DrvFR.Password = pass
            DrvFR.CutType = True
            DrvFR.CutCheck
            giErrorKKM = DrvFR.ResultCode
            gsErrorKKM = DrvFR.ResultCodeDescription

        Case 3    'продолжить печать
            DrvFR.Password = pass
            DrvFR.ContinuePrint
            giErrorKKM = DrvFR.ResultCode
            gsErrorKKM = DrvFR.ResultCodeDescription

        Case 4    'денежный ящик
            DrvFR.Password = pass
            DrvFR.DrawerNumber = 0
            DrvFR.OpenDrawer
            giErrorKKM = DrvFR.ResultCode
            gsErrorKKM = DrvFR.ResultCodeDescription

        Case 5    'отчёт с гашением
            DrvFR.Password = txtKKM.Text 'pass
            DrvFR.PrintReportWithCleaning
            giErrorKKM = DrvFR.ResultCode
            gsErrorKKM = DrvFR.ResultCodeDescription

        Case 6    'отчёт без гашения
            DrvFR.Password = txtKKM.Text 'pass
            DrvFR.PrintReportWithoutCleaning
            giErrorKKM = DrvFR.ResultCode
            gsErrorKKM = DrvFR.ResultCodeDescription
    End Select

    ' Сначала показываем ошибку выполненной операции (если она была)
    If giErrorKKM <> 0 Then
        MsgBox "Ошибка ККМ (" & giErrorKKM & "): " & gsErrorKKM, vbExclamation, "ККМ"
    End If

    ' После отчётов обновляем дату, время и режим на форме
    If (Index = 5) Or (Index = 6) Then
        StatusKKM
    End If

    Exit Sub

errHandler:
    MsgBox "Системная ошибка (" & err.Number & "): " & err.Description, vbCritical, "ККМ"
End Sub
Private Sub Form_Load()
Dim i As Integer
If isExtKKM = False Then
    If pass = 0 Then
        frmSelectKassir.Show 1
    End If
End If

dA = 0
dB = 0
dC = 0
Process = 0
dKKM = 0
strKKM = "0"
bpoint = False

With frmKKM

    .Left = 2385 '6000
    .Top = 450 '1700
 '   .Height = 6300
  '  .Width = 6000
   ' .sspKKM.Left = 50
 '   .sspKKM.Top = 50
  '  .sspKKM.Height = 6200
   ' .sspKKM.Width = 5900


End With

End Sub


