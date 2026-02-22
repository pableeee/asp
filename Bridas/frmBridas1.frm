VERSION 5.00
Begin VB.Form frmBridas1 
   ClientHeight    =   8580
   ClientLeft      =   45
   ClientTop       =   300
   ClientWidth     =   10200
   Icon            =   "frmBridas1.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8580
   ScaleWidth      =   10200
   Visible         =   0   'False
   Begin VB.Frame Frame2 
      Caption         =   "Frame2"
      Height          =   3135
      Left            =   120
      TabIndex        =   135
      Top             =   120
      Width           =   9975
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   4815
      Index           =   3
      Left            =   120
      TabIndex        =   85
      Top             =   3240
      Visible         =   0   'False
      Width           =   9975
      Begin VB.CommandButton Command6 
         Caption         =   "Calcular"
         Height          =   375
         Index           =   1
         Left            =   7920
         TabIndex        =   31
         Top             =   4080
         Width           =   1335
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Calcular"
         Height          =   375
         Index           =   0
         Left            =   3480
         TabIndex        =   29
         Top             =   4080
         Width           =   1335
      End
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   8400
         TabIndex        =   30
         Tag             =   "139"
         Top             =   1920
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Mín. Cálculo (inch):"
         Height          =   255
         Index           =   49
         Left            =   6000
         TabIndex        =   128
         Tag             =   "132"
         Top             =   840
         Width           =   2055
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "SH:"
         Height          =   255
         Index           =   45
         Left            =   6120
         TabIndex        =   127
         Tag             =   "141"
         Top             =   2400
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "SR:"
         Height          =   255
         Index           =   46
         Left            =   6120
         TabIndex        =   126
         Tag             =   "145"
         Top             =   2760
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "ST:"
         Height          =   255
         Index           =   47
         Left            =   6120
         TabIndex        =   125
         Tag             =   "149"
         Top             =   3120
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "ST2:"
         Height          =   255
         Index           =   48
         Left            =   6120
         TabIndex        =   124
         Tag             =   "153"
         Top             =   3480
         Width           =   375
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   8400
         TabIndex        =   123
         Tag             =   "133"
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   6480
         TabIndex        =   122
         Tag             =   "142"
         Top             =   2400
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   6480
         TabIndex        =   121
         Tag             =   "146"
         Top             =   2760
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   6480
         TabIndex        =   120
         Tag             =   "150"
         Top             =   3120
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   6480
         TabIndex        =   119
         Tag             =   "154"
         Top             =   3480
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Tolerancia por Corrosión (inch):"
         Height          =   255
         Index           =   50
         Left            =   6000
         TabIndex        =   118
         Tag             =   "134"
         Top             =   1200
         Width           =   2415
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   5
         Left            =   8160
         TabIndex        =   117
         Tag             =   "144"
         Top             =   2400
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "1.5 Sf:"
         Height          =   255
         Index           =   51
         Left            =   7560
         TabIndex        =   116
         Tag             =   "143"
         Top             =   2400
         Width           =   495
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   6
         Left            =   8160
         TabIndex        =   115
         Tag             =   "148"
         Top             =   2760
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   7
         Left            =   8160
         TabIndex        =   114
         Tag             =   "152"
         Top             =   3120
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   8
         Left            =   8160
         TabIndex        =   113
         Tag             =   "156"
         Top             =   3480
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sf:"
         Height          =   195
         Index           =   2
         Left            =   7800
         TabIndex        =   112
         Tag             =   "147"
         Top             =   2760
         Width           =   195
      End
      Begin VB.Label lblEtiqueta 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sf:"
         Height          =   195
         Index           =   12
         Left            =   7800
         TabIndex        =   111
         Tag             =   "151"
         Top             =   3120
         Width           =   195
      End
      Begin VB.Label lblEtiqueta 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sf:"
         Height          =   195
         Index           =   13
         Left            =   7800
         TabIndex        =   110
         Tag             =   "155"
         Top             =   3480
         Width           =   195
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Min Requerido (inch):"
         Height          =   255
         Index           =   55
         Left            =   6000
         TabIndex        =   109
         Tag             =   "136"
         Top             =   1560
         Width           =   2175
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Adoptado (inch):"
         Height          =   255
         Index           =   56
         Left            =   6000
         TabIndex        =   108
         Tag             =   "138"
         Top             =   1920
         Width           =   1815
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   9
         Left            =   8400
         TabIndex        =   107
         Tag             =   "135"
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   10
         Left            =   8400
         TabIndex        =   106
         Tag             =   "137"
         Top             =   1560
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1800
         TabIndex        =   105
         Tag             =   "112"
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   3960
         TabIndex        =   104
         Tag             =   "114"
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   1800
         TabIndex        =   103
         Tag             =   "116"
         Top             =   1560
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   3960
         TabIndex        =   102
         Tag             =   "118"
         Top             =   1560
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   1800
         TabIndex        =   101
         Tag             =   "120"
         Top             =   1920
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   5
         Left            =   3960
         TabIndex        =   100
         Tag             =   "122"
         Top             =   1920
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   6
         Left            =   3720
         TabIndex        =   99
         Tag             =   "124"
         Top             =   2280
         Width           =   975
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   7
         Left            =   1800
         TabIndex        =   98
         Tag             =   "126"
         Top             =   2880
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   8
         Left            =   3960
         TabIndex        =   97
         Tag             =   "128"
         Top             =   2880
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   9
         Left            =   3720
         TabIndex        =   96
         Tag             =   "130"
         Top             =   3240
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "HD (lb):"
         Height          =   255
         Index           =   31
         Left            =   1080
         TabIndex        =   95
         Tag             =   "111"
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "HG (lb):"
         Height          =   255
         Index           =   32
         Left            =   1080
         TabIndex        =   94
         Tag             =   "115"
         Top             =   1560
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "HT (lb):"
         Height          =   255
         Index           =   33
         Left            =   1080
         TabIndex        =   93
         Tag             =   "119"
         Top             =   1920
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hD (inch):"
         Height          =   255
         Index           =   38
         Left            =   3240
         TabIndex        =   92
         Tag             =   "113"
         Top             =   1200
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hG (inch):"
         Height          =   255
         Index           =   39
         Left            =   3240
         TabIndex        =   91
         Tag             =   "117"
         Top             =   1560
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hT (inch):"
         Height          =   255
         Index           =   40
         Left            =   3240
         TabIndex        =   90
         Tag             =   "121"
         Top             =   1920
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Mo-Condiciones Operativas (inch-lb):"
         Height          =   255
         Index           =   41
         Left            =   1080
         TabIndex        =   89
         Tag             =   "123"
         Top             =   2280
         Width           =   2655
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Mo-Ajuste de Junta (inch-lb):"
         Height          =   255
         Index           =   42
         Left            =   1080
         TabIndex        =   88
         Tag             =   "129"
         Top             =   3240
         Width           =   2415
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "W (lb):"
         Height          =   255
         Index           =   43
         Left            =   1080
         TabIndex        =   87
         Tag             =   "125"
         Top             =   2880
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hG (inch):"
         Height          =   255
         Index           =   44
         Left            =   3240
         TabIndex        =   86
         Tag             =   "127"
         Top             =   2880
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   4815
      Index           =   2
      Left            =   120
      TabIndex        =   65
      Top             =   3240
      Visible         =   0   'False
      Width           =   9975
      Begin VB.CommandButton Command5 
         Caption         =   "Calcular"
         Height          =   375
         Index           =   1
         Left            =   7800
         TabIndex        =   28
         Top             =   4200
         Width           =   1455
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Calcular"
         Height          =   375
         Index           =   0
         Left            =   3000
         TabIndex        =   24
         Top             =   4200
         Width           =   1455
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   0
         ItemData        =   "frmBridas1.frx":0442
         Left            =   7440
         List            =   "frmBridas1.frx":0444
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Top             =   960
         Width           =   1815
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   1
         ItemData        =   "frmBridas1.frx":0446
         Left            =   8160
         List            =   "frmBridas1.frx":047D
         Style           =   2  'Dropdown List
         TabIndex        =   26
         Top             =   1320
         Width           =   1095
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   2
         ItemData        =   "frmBridas1.frx":04E3
         Left            =   8160
         List            =   "frmBridas1.frx":0514
         Style           =   2  'Dropdown List
         TabIndex        =   27
         Top             =   2040
         Width           =   1095
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Am:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   10
         Left            =   3000
         TabIndex        =   134
         Tag             =   "93"
         Top             =   3480
         Width           =   495
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   5
         Left            =   3480
         TabIndex        =   133
         Tag             =   "94"
         Top             =   3480
         Width           =   975
      End
      Begin VB.Line Line4 
         X1              =   1080
         X2              =   4440
         Y1              =   3240
         Y2              =   3240
      End
      Begin VB.Line Line3 
         X1              =   1080
         X2              =   4440
         Y1              =   1080
         Y2              =   1080
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Brida:"
         Height          =   255
         Index           =   8
         Left            =   1080
         TabIndex        =   132
         Tag             =   "23"
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   2640
         TabIndex        =   131
         Tag             =   "21"
         Top             =   600
         Width           =   1815
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Tipo de Rosca:"
         Height          =   255
         Index           =   61
         Left            =   6120
         TabIndex        =   84
         Tag             =   "99"
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Medida:"
         Height          =   255
         Index           =   26
         Left            =   6120
         TabIndex        =   83
         Tag             =   "102"
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Area Nucleo (sq.in.):"
         Height          =   255
         Index           =   27
         Left            =   6120
         TabIndex        =   82
         Tag             =   "104"
         Top             =   1680
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Cantidad de Bulones:"
         Height          =   255
         Index           =   28
         Left            =   6120
         TabIndex        =   81
         Tag             =   "106"
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Area Total (sq.in.):"
         Height          =   255
         Index           =   29
         Left            =   6120
         TabIndex        =   80
         Tag             =   "108"
         Top             =   2400
         Width           =   1695
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   8160
         TabIndex        =   79
         Tag             =   "105"
         Top             =   1680
         Width           =   1095
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   8160
         TabIndex        =   78
         Tag             =   "105"
         Top             =   2400
         Width           =   1095
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Wm2: "
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   36
         Left            =   1080
         TabIndex        =   77
         Tag             =   "91"
         Top             =   2760
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Wm1 :"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   35
         Left            =   1080
         TabIndex        =   76
         Tag             =   "85"
         Top             =   1680
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Para Condiciones Operativas"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   17
         Left            =   1080
         TabIndex        =   75
         Tag             =   "84"
         Top             =   1320
         Width           =   3015
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Para Ajuste de Junta:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   18
         Left            =   1080
         TabIndex        =   74
         Tag             =   "90"
         Top             =   2400
         Width           =   3015
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Am1:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   34
         Left            =   3000
         TabIndex        =   73
         Tag             =   "87"
         Top             =   1680
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Am2:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   37
         Left            =   3000
         TabIndex        =   72
         Tag             =   "93"
         Top             =   2760
         Width           =   495
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1680
         TabIndex        =   71
         Tag             =   "86"
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1680
         TabIndex        =   70
         Tag             =   "92"
         Top             =   2760
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   3480
         TabIndex        =   69
         Tag             =   "88"
         Top             =   1680
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   3480
         TabIndex        =   68
         Tag             =   "94"
         Top             =   2760
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   8160
         TabIndex        =   67
         Tag             =   "97"
         Top             =   3360
         Width           =   1095
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Wm2 Corregido: "
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   30
         Left            =   6120
         TabIndex        =   66
         Tag             =   "96"
         Top             =   3360
         Width           =   1455
      End
      Begin VB.Line Line1 
         Tag             =   "89"
         X1              =   1080
         X2              =   4440
         Y1              =   2160
         Y2              =   2160
      End
      Begin VB.Line Line2 
         Tag             =   "95"
         X1              =   6000
         X2              =   9240
         Y1              =   3000
         Y2              =   3000
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   4815
      Index           =   1
      Left            =   120
      TabIndex        =   47
      Top             =   3240
      Visible         =   0   'False
      Width           =   9975
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   2
         Left            =   3960
         TabIndex        =   19
         Tag             =   "57"
         Top             =   3000
         Width           =   375
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmBridas1.frx":0552
         Left            =   2160
         List            =   "frmBridas1.frx":0554
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Tag             =   "56"
         Top             =   3000
         Width           =   1695
      End
      Begin VB.CommandButton Command4 
         Caption         =   "..."
         Height          =   255
         Left            =   7920
         TabIndex        =   23
         Tag             =   "76"
         Top             =   2760
         Width           =   255
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         Left            =   6720
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   1320
         Width           =   2295
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         Left            =   6720
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   1680
         Width           =   1455
      End
      Begin VB.TextBox Text5 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   6720
         TabIndex        =   22
         Top             =   2760
         Width           =   975
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   1
         Left            =   3960
         TabIndex        =   17
         Tag             =   "57"
         Top             =   2160
         Width           =   375
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   3000
         TabIndex        =   51
         Tag             =   "52"
         Top             =   1800
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   3000
         TabIndex        =   50
         Tag             =   "54"
         Top             =   2520
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   3000
         TabIndex        =   49
         Tag             =   "59"
         Top             =   3360
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   3000
         TabIndex        =   48
         Tag             =   "61"
         Top             =   3720
         Width           =   855
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   0
         Left            =   3960
         TabIndex        =   15
         Tag             =   "50"
         Top             =   1320
         Width           =   375
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmBridas1.frx":0556
         Left            =   2160
         List            =   "frmBridas1.frx":0558
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Tag             =   "49"
         Top             =   1320
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmBridas1.frx":055A
         Left            =   2160
         List            =   "frmBridas1.frx":055C
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Tag             =   "56"
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Material de Espárragos:"
         Height          =   255
         Index           =   4
         Left            =   360
         TabIndex        =   130
         Tag             =   "55"
         Top             =   3000
         Width           =   1815
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Snd :"
         Height          =   255
         Index           =   1
         Left            =   2400
         TabIndex        =   129
         Tag             =   "58"
         Top             =   3720
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Factor m:"
         Height          =   255
         Index           =   16
         Left            =   5760
         TabIndex        =   64
         Tag             =   "74"
         Top             =   2040
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "y (psi):"
         Height          =   255
         Index           =   15
         Left            =   5760
         TabIndex        =   63
         Tag             =   "77"
         Top             =   2400
         Width           =   855
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   6720
         TabIndex        =   62
         Tag             =   "75"
         Top             =   3120
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "b (in):"
         Height          =   255
         Index           =   14
         Left            =   5760
         TabIndex        =   61
         Tag             =   "81"
         Top             =   3120
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Material::"
         Height          =   255
         Index           =   59
         Left            =   5760
         TabIndex        =   60
         Tag             =   "70"
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Espesor:"
         Height          =   255
         Index           =   62
         Left            =   5760
         TabIndex        =   59
         Tag             =   "72"
         Top             =   1680
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "N (in):"
         Height          =   255
         Index           =   63
         Left            =   5760
         TabIndex        =   58
         Tag             =   "79"
         Top             =   2760
         Width           =   855
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   6720
         TabIndex        =   35
         Tag             =   "75"
         Top             =   2040
         Width           =   975
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   6720
         TabIndex        =   57
         Tag             =   "75"
         Top             =   2400
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Material de la Brida:"
         Height          =   255
         Index           =   3
         Left            =   360
         TabIndex        =   56
         Tag             =   "48"
         Top             =   1320
         Width           =   1455
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Material de Cuello:"
         Height          =   255
         Index           =   5
         Left            =   360
         TabIndex        =   55
         Tag             =   "55"
         Top             =   2160
         Width           =   1455
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sf:"
         Height          =   255
         Index           =   6
         Left            =   2400
         TabIndex        =   54
         Tag             =   "51"
         Top             =   1680
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sna :"
         Height          =   255
         Index           =   7
         Left            =   2400
         TabIndex        =   53
         Tag             =   "58"
         Top             =   3360
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sn :"
         Height          =   255
         Index           =   9
         Left            =   2400
         TabIndex        =   52
         Tag             =   "53"
         Top             =   2520
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Frame1"
      Height          =   4815
      Index           =   0
      Left            =   120
      TabIndex        =   36
      Top             =   3240
      Width           =   9975
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   0
         Left            =   3600
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas1.frx":055E
         Style           =   1  'Graphical
         TabIndex        =   2
         Tag             =   "16"
         Top             =   1560
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   2
         Left            =   3600
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas1.frx":09A0
         Style           =   1  'Graphical
         TabIndex        =   4
         Tag             =   "18"
         Top             =   2760
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   3
         Left            =   3600
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas1.frx":0DE2
         Style           =   1  'Graphical
         TabIndex        =   5
         Tag             =   "19"
         Top             =   3360
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   1
         Left            =   3600
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas1.frx":1224
         Style           =   1  'Graphical
         TabIndex        =   3
         Tag             =   "17"
         Top             =   2160
         Width           =   495
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Normal"
         Height          =   255
         Index           =   0
         Left            =   1080
         TabIndex        =   0
         Tag             =   "13"
         Top             =   960
         Width           =   2175
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Reversa"
         Height          =   255
         Index           =   1
         Left            =   1080
         TabIndex        =   1
         Tag             =   "14"
         Top             =   1320
         Width           =   2175
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   6
         Left            =   7920
         TabIndex        =   12
         Tag             =   "42"
         Top             =   3720
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   7
         Left            =   7920
         TabIndex        =   13
         Tag             =   "45"
         Top             =   4080
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   5
         Left            =   7920
         TabIndex        =   11
         Tag             =   "39"
         Top             =   3360
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   4
         Left            =   7920
         TabIndex        =   10
         Tag             =   "36"
         Top             =   3000
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   3
         Left            =   7920
         TabIndex        =   9
         Tag             =   "33"
         Top             =   2640
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   7920
         TabIndex        =   8
         Tag             =   "30"
         Top             =   2280
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   1
         Left            =   7920
         TabIndex        =   7
         Tag             =   "27"
         Top             =   1920
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   0
         Left            =   7920
         TabIndex        =   6
         Tag             =   "24"
         Top             =   1560
         Width           =   732
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1815
         Left            =   960
         Stretch         =   -1  'True
         Tag             =   "15"
         Top             =   1680
         Width           =   2055
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "App.2 Fig.: "
         Height          =   255
         Index           =   0
         Left            =   960
         TabIndex        =   46
         Tag             =   "20"
         Top             =   3600
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   1920
         TabIndex        =   45
         Tag             =   "21"
         Top             =   3600
         Width           =   1455
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diámetro Exterior A:"
         Height          =   255
         Index           =   19
         Left            =   5880
         TabIndex        =   44
         Tag             =   "23"
         Top             =   1560
         Width           =   2175
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Dimetro Interior B o B':"
         Height          =   255
         Index           =   20
         Left            =   5880
         TabIndex        =   43
         Tag             =   "26"
         Top             =   1920
         Width           =   2295
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diámetro Bulones C:"
         Height          =   255
         Index           =   21
         Left            =   5880
         TabIndex        =   42
         Tag             =   "29"
         Top             =   2280
         Width           =   2055
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diám.Reacción Junta G:"
         Height          =   255
         Index           =   22
         Left            =   5880
         TabIndex        =   41
         Tag             =   "32"
         Top             =   2640
         Width           =   2175
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Menor Cuello go:"
         Height          =   255
         Index           =   23
         Left            =   5880
         TabIndex        =   40
         Tag             =   "35"
         Top             =   3000
         Width           =   2295
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Mayor Cuello g1:"
         Height          =   255
         Index           =   24
         Left            =   5880
         TabIndex        =   39
         Tag             =   "38"
         Top             =   3360
         Width           =   2295
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Longitud del Cuello h:"
         Height          =   255
         Index           =   25
         Left            =   5880
         TabIndex        =   38
         Tag             =   "41"
         Top             =   3720
         Width           =   2055
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor de Corrosión cf:"
         Height          =   255
         Index           =   60
         Left            =   5880
         TabIndex        =   37
         Tag             =   "44"
         Top             =   4080
         Width           =   2415
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   372
      Index           =   2
      Left            =   8280
      TabIndex        =   34
      Tag             =   "3"
      Top             =   8160
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Siguiente"
      Height          =   372
      Index           =   1
      Left            =   6360
      TabIndex        =   33
      Tag             =   "2"
      Top             =   8160
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Anterior"
      Height          =   372
      Index           =   0
      Left            =   4440
      TabIndex        =   32
      Tag             =   "1"
      Top             =   8160
      Width           =   1812
   End
End
Attribute VB_Name = "frmBridas1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Brida1 As clsBrida1
Private Junta1 As clsJunta1
Private Acero1 As clsAcero1
Private Bulon1 As clsBulon1
Private strSketch(21) As String
Private strPicture As String
Private lngIndex As Double
Private sngP As Single ' Presion maxima admisible
Private lngTC As Long ' Temperatura en ºC
Private lngPanel As Long

Private Sub Combo2_Click(Index As Integer)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0
            Combo2(1).Clear
            Label3(0).Caption = ""
            Label3(1).Caption = ""
            Label3(2).Caption = ""
            Text5.Text = ""
            If Combo2(0).Text <> "" Then
                Set rst = Junta1.GetListEsp(Combo2(0).Text)
                With rst
                    Do Until .EOF
                        Combo2(1).AddItem !EspJta
                        .MoveNext
                    Loop
                End With
                rst.Close
                Set rst = Nothing
            End If
        Case 1
            Label3(0).Caption = ""
            Label3(1).Caption = ""
            Label3(2).Caption = ""
            Text5.Text = ""
            Set rst = Junta1.GetData(Combo2(0).Text, Combo2(1).Text)
            With rst
                Label3(0).Caption = Format(!m, "0.00")
                Label3(1).Caption = Format(!Y * 145, "0")
            End With
    End Select
End Sub

Private Sub Combo3_Click(Index As Integer)
    Dim strDen As String
    Dim lngCan As Long
    Dim sngAun As Single
    Dim sngAto As Single
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0
            If Combo3(0).Text = "METRICA" Then
            
            ElseIf Combo3(0).Text = "UNC" Then
            
            Else
                MsgBox "Seleccione el tipo de rosca", vbExclamation + vbOKOnly, "Tipo de Rosca"
            End If
        Case 1
            strDen = Combo3(1).Text
            Set rst = Bulon1.GetData("UNC", strDen)
            Label5(0).Caption = Format(rst!RootArea, "0.000")
        Case 2
            If IsNumeric(Label5(0).Caption) Then
                lngCan = CLng(Combo3(2).Text)
                sngAun = CSng(Label5(0).Caption)
                sngAto = lngCan * sngAun
                Label5(1).Caption = Format(sngAto, "0.000")
            End If
    End Select
End Sub

Private Sub Command1_Click(Index As Integer)
    Select Case Index
        Case 0
            ChangePanel 2
        Case 1
            ChangePanel 1
        Case 2
            Unload Command1(2).Parent
    End Select
End Sub

Private Sub Command2_Click(Index As Integer)
    If Option1(0).Value Then
        Select Case Index
            Case 0
                lngIndex = 0
            Case 1
                If lngIndex <> 0 Then
                    lngIndex = lngIndex - 1
                End If
            Case 2
                If lngIndex < 19 Then
                    lngIndex = lngIndex + 1
                End If
            Case 3
                lngIndex = 19
        End Select
    Else
        Select Case Index
            Case 0
                lngIndex = 20
            Case 1
                If lngIndex = 21 Then
                    lngIndex = lngIndex - 1
                End If
            Case 2
                If lngIndex = 20 Then
                    lngIndex = lngIndex + 1
                End If
            Case 3
                lngIndex = 21
        End Select
    End If
    Brida1.TipoBrida = strSketch(lngIndex)
    strPicture = strPath + "Imagenes\Brida" + strSketch(lngIndex) + ".jpg"
    Image1.Picture = LoadPicture(strPicture)
    Label1(2).Caption = strSketch(lngIndex)
    Text1(0).SetFocus
End Sub

Private Sub Command3_Click(Index As Integer)
    Dim lngTF As Long
    Dim strAce As String
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Material de Brida
            strAce = Combo1(0).Text
            lngTF = CLng(frmModelo1.Label2(1).Caption)
            Text2(0).Text = Format((Acero1.TensionAdm(lngTF, strAce)), "0")
        Case 1 ' Material de Cuello
            strAce = Combo1(1).Text
            lngTF = CLng(frmModelo1.Label2(1).Caption)
            Text2(1).Text = Format((Acero1.TensionAdm(lngTF, strAce)), "0")
        Case 2
            strAce = Combo1(2).Text
            Set rst = Bulon1.GetDataSa(strAce)
            Text2(2).Text = Format(rst!Rotura * 145 / 3.5, "0")
            Text2(3).Text = Format(rst!Rotura * 145 / 3.5, "0")
    End Select
End Sub

Private Sub Command4_Click()
    Dim N As Single
    Dim bo As Single
    Dim Wo As Single
    Dim T As Single
    If IsNumeric(Text5.Text) Then
        N = CSng(Text5.Text)
        If N <= 0.5 Then
            bo = N / 2
        Else
            bo = 0.5 * (N / 2) ^ 0.5
        End If
        Label3(2).Caption = Format(bo, "0.000")
    Else
        MsgBox "Debe ingresar el Ancho N de Junta", vbInformation + vbOKOnly, "Falta Ancho de Junta"
        Exit Sub
    End If
End Sub

Private Sub Command5_Click(Index As Integer)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Dim strAce As String
    Dim strTipo As String
    Dim Wm1 As Long
    Dim Wm2 As Long
    Dim W As Long
    Dim Am1 As Single
    Dim Am2 As Single
    Dim Am As Single
    Dim Ab As Single
    Dim A As Single
    Dim B As Single
    Dim G As Single
    Dim C As Single
    Dim go As Single
    Dim g1 As Single
    Dim h As Single
    Dim cf As Single
    Dim ho As Single
    Dim MaterJta As String
    Dim ClaseJta As String
    Dim m As Single
    Dim yo As Long
    Dim bo As Single
    Dim Sflu As Long
    Dim HDo  As Long
    Dim HGo  As Long
    Dim HTo  As Long
    Dim hD As Single
    Dim hG As Single
    Dim hT As Single
    Dim Mo1 As Single
    Dim Mo2 As Single
    Dim mo As Single
    Dim Sf  As Long
    Dim Sn  As Long
    Dim Sa  As Long
    Dim Sb  As Long
    Dim P As Single
    Dim tc As Single
    Dim tmin As Single
    Dim SH  As Long
    Dim SR  As Long
    Dim ST  As Long
    Dim f As Single
    Dim FL As Single
    Dim VL As Single
    Dim e As Single
    Dim d As Single
    Dim L As Single
    Select Case Index
        Case 0
            P = CSng(frmModelo1.Label2(0).Caption)
            strTipo = Brida1.LOIº(Label1(2).Caption)
            If Option1(0).Value = True Then
                strTipo = strTipo & " NORMAL"
            Else
                strTipo = strTipo & " REVERSA"
            End If
            Label1(0).Caption = strTipo
            A = CSng(Text1(0).Text)
            B = CSng(Text1(1).Text)
            C = CSng(Text1(2).Text)
            G = CSng(Text1(3).Text)
            go = CSng(Text1(4).Text)
            g1 = CSng(Text1(5).Text)
            h = CSng(Text1(6).Text)
            cf = CSng(Text1(7).Text)
            ho = ((B * go) ^ 0.5)
            MaterJta = Combo2(0).Text
            ClaseJta = Combo2(1).Text
            m = CSng(Label3(0).Caption)
            yo = CSng(Label3(1).Caption)
            bo = CSng(Label3(2).Caption)
            Sf = CLng(Text2(0).Text)
            Sn = CLng(Text2(1).Text)
            Sa = CLng(Text2(2).Text)
            Sb = CLng(Text2(3).Text)
            Wm1 = Brida1.Wm1º(G, P, bo, m)
            Wm2 = Brida1.Wm2º(G, bo, yo)
            Am1 = Brida1.Am1º(Wm1, Sb)
            Am2 = Brida1.Am2º(Wm2, Sa)
            Label4(0).Caption = Format(Wm1, "0")
            Label4(1).Caption = Format(Wm2, "0")
            Label4(2).Caption = Format(Am1, "0.00")
            Label4(3).Caption = Format(Am2, "0.00")
            If Am1 >= Am2 Then
                Am = Am1
            Else
                Am = Am2
            End If
            Label4(5).Caption = Format(Am, "0.00")
        Case 1
            Ab = CSng(Label5(1).Caption)
            Am = CSng(Label4(5).Caption)
            Sa = CLng(Text2(2).Text)
            W = (Am + Ab) * Sa / 2
            Label4(4).Caption = Format(W, "0")
    End Select
End Sub

Private Sub Command6_Click(Index As Integer)
    Dim strTipo As String
    Dim Wm1 As Long
    Dim W As Long
    Dim A As Single
    Dim B As Single
    Dim G As Single
    Dim C As Single
    Dim go As Single
    Dim g1 As Single
    Dim h As Single
    Dim cf As Single
    Dim ho As Single
    Dim HDo  As Long
    Dim HGo  As Long
    Dim HTo  As Long
    Dim hD As Single
    Dim hG As Single
    Dim hT As Single
    Dim Mo1 As Single
    Dim Mo2 As Single
    Dim mo As Single
    Dim Sf  As Long
    Dim Sn  As Long
    Dim Sa  As Long
    Dim Sb  As Long
    Dim P As Single
    Dim tc As Single
    Dim tmin As Single
    Dim tnom As Single
    Dim SH  As Long
    Dim SR  As Long
    Dim ST  As Long
    Dim f As Single
    Dim FL As Single
    Dim VL As Single
    Dim e As Single
    Dim d As Single
    Dim L As Single
    Select Case Index
        Case 0
            P = CSng(frmModelo1.Label2(0).Caption)
            strTipo = Label1(0).Caption
            A = CSng(Text1(0).Text)
            B = CSng(Text1(1).Text)
            C = CSng(Text1(2).Text)
            G = CSng(Text1(3).Text)
            go = CSng(Text1(4).Text)
            g1 = CSng(Text1(5).Text)
            h = CSng(Text1(6).Text)
            W = CLng(Label4(4).Caption)
            Mo1 = Brida1.Mo1º(strTipo, W, P, G, B, C, go, g1, hD, hT, hG, HDo, HTo, HGo, A)
            Label6(6).Caption = Format(Abs(Mo1), "0")
            Label6(0).Caption = Format(HDo, "0")
            Label6(1).Caption = Format(hD, "0.000")
            Label6(2).Caption = Format(HGo, "0")
            Label6(3).Caption = Format(hG, "0.000")
            Label6(4).Caption = Format(HTo, "0")
            Label6(5).Caption = Format(hT, "0.000")
            W = CLng(Label4(4).Caption)
            C = CSng(Text1(2).Text)
            G = CSng(Text1(3).Text)
            Mo2 = Brida1.Mo2º(W, G, C)
            Label6(9).Caption = Format(Abs(Mo2), "0")
            Label6(7).Caption = Format(W, "0")
            Label6(8).Caption = Format(hG, "0.000")
        Case 1
            ' Tensiones
            strTipo = Label1(0).Caption
            A = CSng(Text1(0).Text)
            B = CSng(Text1(1).Text)
            C = CSng(Text1(2).Text)
            G = CSng(Text1(3).Text)
            go = CSng(Text1(4).Text)
            g1 = CSng(Text1(5).Text)
            h = CSng(Text1(6).Text)
            Mo1 = CSng(Label6(6).Caption)
            Mo2 = CSng(Label6(9).Caption)
            If Mo1 >= Mo2 Then
                mo = Mo1
                Sf = CLng(Text2(0).Text)
                Sn = CLng(Text2(1))
            Else
                mo = Mo2
                Sf = CLng(Text2(0).Text)
                Sn = CLng(Text2(1))
            End If
            tnom = CSng(Text3.Text)
            tmin = Brida1.tminº(strTipo, A, B, go, g1, h, mo, Sf, tnom)
            SH = Brida1.SH
            SR = Brida1.SR
            ST = Brida1.ST
            Label7(0).Caption = Format(tmin, "0.000")
            Label7(1).Caption = Format(SH, "0")
            Label7(2).Caption = Format(SR, "0")
            Label7(3).Caption = Format(ST, "0")
            'Label7(4).Caption = Format(ST2 / 14.2233, "0")
            Label7(5).Caption = Format(1.5 * Sf, "0")
            Label7(6).Caption = Format(Sf, "0")
            Label7(7).Caption = Format(Sf, "0")
            Label7(8).Caption = Format(Sf, "0")
            Label7(9).Caption = Format(Text1(7).Text, "0.000")
            Label7(10).Caption = Format(CSng(Label7(0).Caption) + CSng(Label7(9).Caption), "0.000")
    End Select
End Sub

Private Sub Form_Load()
    Dim strUsu As String
    Dim strMod As String
    Dim lngBri As String
    Dim rst As DAO.Recordset
    Me.Height = 9090
    Me.Width = 10320
    Me.Left = frmModelo1.Left + 330
    Me.Top = frmModelo1.Top + 330
    strUsu = frmModelo1.Combo1(0).Text
    strMod = frmModelo1.Combo1(1).Text
    sngP = CSng(frmModelo1.Label2(0).Caption)
    lngTC = CLng(frmModelo1.Label2(1).Caption)
    strSketch(0) = "1"
    strSketch(1) = "1a"
    strSketch(2) = "2"
    strSketch(3) = "2a"
    strSketch(4) = "3"
    strSketch(5) = "3a"
    strSketch(6) = "4"
    strSketch(7) = "4a"
    strSketch(8) = "5"
    strSketch(9) = "6"
    strSketch(10) = "6a"
    strSketch(11) = "6b"
    strSketch(12) = "7"
    strSketch(13) = "8"
    strSketch(14) = "8a"
    strSketch(15) = "9"
    strSketch(16) = "9a"
    strSketch(17) = "10"
    strSketch(18) = "10a"
    strSketch(19) = "11"
    strSketch(20) = "Rev-Int"
    strSketch(21) = "Rev-Loos"
    Set Acero1 = New clsAcero1
    Set rst = Acero1.GetListASTM
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(0).AddItem !Acero
                Combo1(1).AddItem !Acero
                .MoveNext
            Loop
        End If
    End With
    Set Junta1 = New clsJunta1
    Set rst = Junta1.GetList
    With rst
        Do Until .EOF
            Combo2(0).AddItem !Tipo
            .MoveNext
        Loop
    End With
    Set Bulon1 = New clsBulon1
    Set rst = Bulon1.GetListNor
    With rst
        Do Until .EOF
            Combo3(0).AddItem !Norma
            .MoveNext
        Loop
    End With
    Set rst = Bulon1.GetListMat
    With rst
        Do Until .EOF
            Combo1(2).AddItem !Material
            .MoveNext
        Loop
    End With
    rst.Close
    Set rst = Nothing
    Set Brida1 = New clsBrida1
    FormFill
    lngPanel = -1
    ChangePanel 1
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set Brida1 = Nothing
End Sub

Private Sub Option1_Click(Index As Integer)
    Select Case Index
        Case 0
            Brida1.TipoBrida = strSketch(0)
            strPicture = strPath & "Imagenes\Brida" + strSketch(0) + ".jpg"
        Case 1
            Brida1.TipoBrida = strSketch(20)
            strPicture = strPath + "Imagenes\Brida" + strSketch(20) + ".jpg"
    End Select
    Image1.Picture = LoadPicture(strPicture)
    Label1(2).Caption = strSketch(lngIndex)
End Sub

'Private Sub Text1_GotFocus(Index As Integer)
'    SendKeys "{End}+{Home}"
'End Sub
'
'Private Sub Text2_GotFocus(Index As Integer)
'    SendKeys "{End}+{Home}"
'End Sub
'
'Private Sub Text3_GotFocus()
'    SendKeys "{End}+{Home}"
'End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim rst As DAO.Recordset
    Dim strTipo As String
    Dim strUsu As String
    Dim strMod As String
    Dim strNro As String
    Dim strFun As String
    strUsu = frmModelo1.Combo1(0).Text
    strMod = frmModelo1.Combo1(1).Text
    strNro = frmModelo1.Combo2.Text
    strFun = frmModelo1.Text1.Text
    Set Brida1 = New clsBrida1
    Set rst = Brida1.GetData(strUsu, strMod, strNro)
    With rst
        If .EOF And .BOF Then
           ' FormClear
        Else
            Label1(0).Caption = !TipoBrida
            If Mid(!TipoBrida, Len(!TipoBrida), 1) = "L" Then
                Option1(0).Value = True
                For I = 0 To 19
                    If strSketch(I) = !Sketch Then
                        strPicture = strPath & "Imagenes\Brida" & !Sketch & ".jpg"
                        Image1.Picture = LoadPicture(strPicture)
                    End If
                Next
            Else
                Option1(1).Value = True
                For I = 20 To 21
                    If strSketch(I) = !Sketch Then
                        strPicture = strPath + "Imagenes\Brida" + !Sketch + ".jpg"
                        Image1.Picture = LoadPicture(strPicture)
                    End If
                Next
            End If
            Label1(2).Caption = !Sketch & ""
            Text1(0).Text = Format(!A, "0.000")
            Text1(1).Text = Format(!B, "0.000")
            Text1(2).Text = Format(!C, "0.000")
            Text1(3).Text = Format(!G, "0.000")
            Text1(4).Text = Format(!go, "0.000")
            Text1(5).Text = Format(!g1, "0.000")
            Text1(6).Text = Format(!h, "0.000")
            Text1(7).Text = Format(!cf, "0.000")
            For I = 0 To Combo1(0).ListCount - 1
                If Combo1(0).List(I) = !MaterBrida Then
                    Combo1(0).ListIndex = I
                End If
            Next
            Text2(0).Text = !Sf
            For I = 0 To Combo1(1).ListCount - 1
                If Combo1(1).List(I) = !MaterCuello Then
                    Combo1(1).ListIndex = I
                End If
            Next
            Text2(1).Text = !Sn
            For I = 0 To Combo1(2).ListCount - 1
                If Combo1(2).List(I) = !MaterBulon Then
                    Combo1(2).ListIndex = I
                End If
            Next
            Text2(2).Text = !Sba
            Text2(3).Text = !Sbd
            For I = 0 To Combo2(0).ListCount - 1
                If Combo2(0).List(I) = !MaterJta Then
                    Combo2(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(1).ListCount - 1
                If Combo2(1).List(I) = !ClaseJta Then
                    Combo2(1).ListIndex = I
                End If
            Next
            Label3(0).Caption = Format(!m, "0.00")
            Label3(1).Caption = Format(!yo, "0")
            Text5.Text = Format(!N, "0.000")
            Label3(2).Caption = Format(!b1, "0.000")
'                Label3(8).Caption = Format(!Wo, "0.000")
'                Label3(9).Caption = Format(!Tn, "0.000")
'                Label3(10).Caption = Format(!bo, "0.000")
            Label4(0).Caption = !Wm1
            Label4(1).Caption = !Wm2
            Label4(4).Caption = !W
            Label4(2).Caption = Format(!Am1, "0.00")
            Label4(3).Caption = Format(!Am2, "0.00")
            Label4(5).Caption = Format(!Am, "0.00")
            For I = 0 To Combo3(0).ListCount - 1
                If Combo3(0).List(I) = !NormaBulon Then
                    Combo3(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo3(1).ListCount - 1
                If Combo3(1).List(I) = !Medida Then
                    Combo3(1).ListIndex = I
                End If
            Next
            For I = 0 To Combo3(2).ListCount - 1
                If Combo3(2).List(I) = !Nb Then
                    Combo3(2).ListIndex = I
                End If
            Next
            Label6(0).Caption = Format(!HDo, "0")
            Label6(1).Caption = Format(!hD, "0.000")
            Label6(2).Caption = Format(!HGo, "0")
            Label6(3).Caption = Format(!hG, "0.000")
            Label6(4).Caption = Format(!HTo, "0")
            Label6(5).Caption = Format(!hT, "0.000")
            Label6(6).Caption = Format(!Mo1, "0")
            Label6(7).Caption = Format(!W, "0")
            Label6(8).Caption = Format(!hG, "0.000")
            Label6(9).Caption = Format(!Mo2, "0")
            Label7(0).Caption = !tmin
            Label7(1).Caption = !SH
            Label7(2).Caption = !SR
            Label7(3).Caption = !ST
            Label7(4).Caption = ""
            Label7(5).Caption = ""
            Label7(6).Caption = ""
            Label7(7).Caption = !Sf
            Label7(8).Caption = ""
            Label7(9).Caption = !cf
            Label7(10).Caption = !tc
            Text3.Text = Format(!tnom, "0.000")
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub ChangePanel(Which As Integer)
    Dim I As Integer
    Select Case Which
        Case 1  'Next or Finish
            For I = 0 To 3
                Frame1(I).Visible = False
            Next
            If lngPanel < 3 Then
                lngPanel = lngPanel + 1
                Frame1(lngPanel).Visible = True
                If lngPanel = 0 Then
                    Command1(0).Enabled = False
                Else
                    Command1(0).Enabled = True
                End If
                If lngPanel = 3 Then
                    Command1(1).Caption = "&Grabar"
                End If
            ElseIf lngPanel = 3 Then
                Guardar
                Unload Me
            End If
        Case 2 'Back
            If lngPanel = 4 Then
                lngPanel = 3
            End If
            lngPanel = lngPanel - 1
            If lngPanel = 2 Then
                Command1(1).Caption = "&Siguiente"
            End If
            For I = 0 To 3
                Frame1(I).Visible = False
            Next
            Frame1(lngPanel).Visible = True
            If lngPanel = 0 Then
                Command1(0).Enabled = False
            End If
        Case Else 'shouldn't get here
            MsgBox "Internal Wizard Error, dog breath!"
    End Select
End Sub

Public Sub Guardar()
    Dim strTipo As String
    Dim strUsu As String
    Dim strMod As String
    Dim strNro As String
    Dim strFun As String
    strUsu = frmModelo1.Combo1(0).Text
    strMod = frmModelo1.Combo1(1).Text
    strNro = frmModelo1.Combo2.Text
    strFun = frmModelo1.Text1.Text
    Brida1.Usuario = strUsu
    Brida1.Modelo = strMod
    Brida1.BridaNro = strNro
    Brida1.Funcion = strFun
    Brida1.Sketch = Label1(2).Caption
    Brida1.P = CSng(frmModelo1.Label2(0).Caption)
    Brida1.Temp = CLng(frmModelo1.Label2(1).Caption)
    Brida1.TipoBrida = Label1(0).Caption
    If IsNumeric(Text1(0).Text) Then Brida1.A = CSng(Text1(0).Text)
    If IsNumeric(Text1(1).Text) Then Brida1.B = CSng(Text1(1).Text)
    If IsNumeric(Text1(2).Text) Then Brida1.C = CSng(Text1(2).Text)
    If IsNumeric(Text1(3).Text) Then Brida1.G = CSng(Text1(3).Text)
    If IsNumeric(Text1(4).Text) Then Brida1.go = CSng(Text1(4).Text)
    If IsNumeric(Text1(5).Text) Then Brida1.g1 = CSng(Text1(5).Text)
    If IsNumeric(Text1(6).Text) Then Brida1.h = CSng(Text1(6).Text)
    If IsNumeric(Text1(7).Text) Then Brida1.cf = CSng(Text1(7).Text)
    Brida1.MaterBrida = Combo1(0).Text
    If IsNumeric(Text2(0).Text) Then Brida1.Sf = CLng(Text2(0).Text)
    Brida1.MaterCuello = Combo1(1).Text
    If IsNumeric(Text2(1).Text) Then Brida1.Sn = CLng(Text2(1).Text)
    Brida1.MaterBulon = Combo1(2).Text
    If IsNumeric(Text2(2).Text) Then Brida1.Sba = CLng(Text2(2).Text)
    If IsNumeric(Text2(3).Text) Then Brida1.Sbd = CLng(Text2(3).Text)
    Brida1.MaterJta = Combo2(0).Text
    Brida1.ClaseJta = Combo2(1).Text
    If IsNumeric(Label3(0).Caption) Then Brida1.m = Label3(0).Caption
    If IsNumeric(Label3(1).Caption) Then Brida1.yo = Label3(1).Caption
    If IsNumeric(Label3(2).Caption) Then Brida1.b1 = Label3(2).Caption
'    Brida1.Columna = Label3(6).Caption
    If IsNumeric(Text5.Text) Then Brida1.N = CSng(Text5.Text)
'    If IsNumeric(Label3(8).Caption) Then Brida1.Wo = CSng(Label3(8).Caption)
'    If IsNumeric(Label3(9).Caption) Then Brida1.Tn = CSng(Label3(9).Caption)
    If IsNumeric(Label4(0).Caption) Then Brida1.Wm1 = CLng(Label4(0).Caption)
    If IsNumeric(Label4(1).Caption) Then Brida1.Wm2 = CLng(Label4(1).Caption)
    If IsNumeric(Label4(4).Caption) Then Brida1.W = CLng(Label4(4).Caption)
    If IsNumeric(Label4(2).Caption) Then Brida1.Am1 = CSng(Label4(2).Caption)
    If IsNumeric(Label4(3).Caption) Then Brida1.Am2 = CSng(Label4(3).Caption)
    If IsNumeric(Label4(5).Caption) Then Brida1.Am = CSng(Label4(5).Caption)
    Brida1.NormaBulon = Combo3(0).Text
    Brida1.Medida = Combo3(1).Text
    If IsNumeric(Label5(1).Caption) Then Brida1.Abu = CSng(Label5(1).Caption)
    If IsNumeric(Combo3(2).Text) Then Brida1.Nb = CLng(Combo3(2).Text)
    
    If IsNumeric(Label6(0).Caption) Then Brida1.HDo = CLng(Label6(0).Caption)
    If IsNumeric(Label6(1).Caption) Then Brida1.hD = CSng(Label6(1).Caption)
    If IsNumeric(Label6(2).Caption) Then Brida1.HGo = CLng(Label6(2).Caption)
    If IsNumeric(Label6(3).Caption) Then Brida1.hG = CSng(Label6(3).Caption)
    If IsNumeric(Label6(4).Caption) Then Brida1.HTo = CLng(Label6(4).Caption)
    If IsNumeric(Label6(5).Caption) Then Brida1.hT = CSng(Label6(5).Caption)
    If IsNumeric(Label6(6).Caption) Then Brida1.Mo1 = CLng(Label6(6).Caption)
    If IsNumeric(Label6(9).Caption) Then Brida1.Mo2 = CLng(Label6(9).Caption)
    If IsNumeric(Text3.Text) Then Brida1.tnom = CSng(Text3.Text)
    If IsNumeric(Label7(0).Caption) Then Brida1.tmin = CSng(Label7(0).Caption)
    If IsNumeric(Label7(0).Caption) Then Brida1.tc = CSng(Label7(10).Caption)
    If IsNumeric(Label7(1).Caption) Then Brida1.SH = CLng(Label7(3).Caption)
    If IsNumeric(Label7(2).Caption) Then Brida1.SR = CLng(Label7(3).Caption)
    If IsNumeric(Label7(3).Caption) Then Brida1.ST = CLng(Label7(3).Caption)
'    Brida1.ST2 = ""
    Brida1.Save strUsu, strMod, strNro
End Sub
