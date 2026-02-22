VERSION 5.00
Begin VB.Form frmBridas 
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   300
   ClientWidth     =   7905
   Icon            =   "frmBridas.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6345
   ScaleWidth      =   7905
   Visible         =   0   'False
   Begin VB.Frame Frame1 
      Caption         =   "Espesor de Brida"
      Height          =   3975
      Index           =   8
      Left            =   4200
      TabIndex        =   101
      Tag             =   "131"
      Top             =   1800
      Visible         =   0   'False
      Width           =   3615
      Begin VB.CommandButton Command7 
         Caption         =   "inch"
         Height          =   255
         Left            =   2760
         TabIndex        =   136
         Tag             =   "140"
         Top             =   1680
         Width           =   615
      End
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1920
         TabIndex        =   113
         Tag             =   "139"
         Top             =   1680
         Width           =   735
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   10
         Left            =   2640
         TabIndex        =   127
         Tag             =   "137"
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   9
         Left            =   2640
         TabIndex        =   126
         Tag             =   "135"
         Top             =   960
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Adoptado (inch):"
         Height          =   255
         Index           =   56
         Left            =   120
         TabIndex        =   125
         Tag             =   "138"
         Top             =   1680
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Min Requerido (inch):"
         Height          =   255
         Index           =   55
         Left            =   120
         TabIndex        =   124
         Tag             =   "136"
         Top             =   1320
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.Label lblEtiqueta 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sf:"
         Height          =   195
         Index           =   13
         Left            =   2040
         TabIndex        =   123
         Tag             =   "155"
         Top             =   3240
         Visible         =   0   'False
         Width           =   195
      End
      Begin VB.Label lblEtiqueta 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sf:"
         Height          =   195
         Index           =   12
         Left            =   2040
         TabIndex        =   122
         Tag             =   "151"
         Top             =   2880
         Visible         =   0   'False
         Width           =   195
      End
      Begin VB.Label lblEtiqueta 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sf:"
         Height          =   195
         Index           =   2
         Left            =   2040
         TabIndex        =   121
         Tag             =   "147"
         Top             =   2520
         Visible         =   0   'False
         Width           =   195
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   8
         Left            =   2400
         TabIndex        =   120
         Tag             =   "156"
         Top             =   3240
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   7
         Left            =   2400
         TabIndex        =   119
         Tag             =   "152"
         Top             =   2880
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   6
         Left            =   2400
         TabIndex        =   118
         Tag             =   "148"
         Top             =   2520
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "1.5 Sf:"
         Height          =   255
         Index           =   51
         Left            =   1800
         TabIndex        =   115
         Tag             =   "143"
         Top             =   2160
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   5
         Left            =   2400
         TabIndex        =   114
         Tag             =   "144"
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Tolerancia por Corrosión (inch):"
         Height          =   255
         Index           =   50
         Left            =   120
         TabIndex        =   112
         Tag             =   "134"
         Top             =   960
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   720
         TabIndex        =   111
         Tag             =   "154"
         Top             =   3240
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   720
         TabIndex        =   110
         Tag             =   "150"
         Top             =   2880
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   720
         TabIndex        =   109
         Tag             =   "146"
         Top             =   2520
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   720
         TabIndex        =   108
         Tag             =   "142"
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   2640
         TabIndex        =   107
         Tag             =   "133"
         Top             =   600
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "ST2:"
         Height          =   255
         Index           =   48
         Left            =   360
         TabIndex        =   106
         Tag             =   "153"
         Top             =   3240
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "ST:"
         Height          =   255
         Index           =   47
         Left            =   360
         TabIndex        =   105
         Tag             =   "149"
         Top             =   2880
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "SR:"
         Height          =   255
         Index           =   46
         Left            =   360
         TabIndex        =   104
         Tag             =   "145"
         Top             =   2520
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "SH:"
         Height          =   255
         Index           =   45
         Left            =   360
         TabIndex        =   103
         Tag             =   "141"
         Top             =   2160
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Mín. Cálculo (inch):"
         Height          =   255
         Index           =   49
         Left            =   240
         TabIndex        =   102
         Tag             =   "132"
         Top             =   600
         Visible         =   0   'False
         Width           =   2055
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cálculo de Momentos"
      Height          =   3975
      Index           =   7
      Left            =   150
      TabIndex        =   80
      Tag             =   "110"
      Top             =   1800
      Visible         =   0   'False
      Width           =   3975
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hG (inch):"
         Height          =   255
         Index           =   44
         Left            =   2280
         TabIndex        =   100
         Tag             =   "127"
         Top             =   2160
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "W (lb):"
         Height          =   255
         Index           =   43
         Left            =   120
         TabIndex        =   99
         Tag             =   "125"
         Top             =   2160
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Mo-Ajuste de Junta (inch-lb):"
         Height          =   255
         Index           =   42
         Left            =   120
         TabIndex        =   98
         Tag             =   "129"
         Top             =   2520
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Mo-Condiciones Operativas (inch-lb):"
         Height          =   255
         Index           =   41
         Left            =   120
         TabIndex        =   97
         Tag             =   "123"
         Top             =   1560
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hT (inch):"
         Height          =   255
         Index           =   40
         Left            =   2280
         TabIndex        =   96
         Tag             =   "121"
         Top             =   1200
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hG (inch):"
         Height          =   255
         Index           =   39
         Left            =   2280
         TabIndex        =   95
         Tag             =   "117"
         Top             =   840
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hD (inch):"
         Height          =   255
         Index           =   38
         Left            =   2280
         TabIndex        =   94
         Tag             =   "113"
         Top             =   480
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "HT (lb):"
         Height          =   255
         Index           =   33
         Left            =   120
         TabIndex        =   93
         Tag             =   "119"
         Top             =   1200
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "HG (lb):"
         Height          =   255
         Index           =   32
         Left            =   120
         TabIndex        =   92
         Tag             =   "115"
         Top             =   840
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "HD (lb):"
         Height          =   255
         Index           =   31
         Left            =   120
         TabIndex        =   91
         Tag             =   "111"
         Top             =   480
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   9
         Left            =   2760
         TabIndex        =   90
         Tag             =   "130"
         Top             =   2520
         Width           =   975
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   8
         Left            =   3000
         TabIndex        =   89
         Tag             =   "128"
         Top             =   2160
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   7
         Left            =   840
         TabIndex        =   88
         Tag             =   "126"
         Top             =   2160
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   6
         Left            =   2760
         TabIndex        =   87
         Tag             =   "124"
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   5
         Left            =   3000
         TabIndex        =   86
         Tag             =   "122"
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   840
         TabIndex        =   85
         Tag             =   "120"
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   3000
         TabIndex        =   84
         Tag             =   "118"
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   840
         TabIndex        =   83
         Tag             =   "116"
         Top             =   840
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   3000
         TabIndex        =   82
         Tag             =   "114"
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   840
         TabIndex        =   81
         Tag             =   "112"
         Top             =   480
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Selección de Bulones"
      Height          =   3975
      Index           =   6
      Left            =   4200
      TabIndex        =   68
      Tag             =   "98"
      Top             =   1800
      Visible         =   0   'False
      Width           =   3615
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   2
         ItemData        =   "frmBridas.frx":0442
         Left            =   2040
         List            =   "frmBridas.frx":0464
         Style           =   2  'Dropdown List
         TabIndex        =   152
         Top             =   2160
         Width           =   975
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   1
         ItemData        =   "frmBridas.frx":048E
         Left            =   2040
         List            =   "frmBridas.frx":04C5
         Style           =   2  'Dropdown List
         TabIndex        =   151
         Top             =   1440
         Width           =   975
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   0
         ItemData        =   "frmBridas.frx":052B
         Left            =   1560
         List            =   "frmBridas.frx":0535
         Style           =   2  'Dropdown List
         TabIndex        =   150
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   2040
         TabIndex        =   154
         Tag             =   "105"
         Top             =   2520
         Width           =   975
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   2040
         TabIndex        =   153
         Tag             =   "105"
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Area Total (sq.in.):"
         Height          =   255
         Index           =   29
         Left            =   240
         TabIndex        =   77
         Tag             =   "108"
         Top             =   2520
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Cantidad de Bulones:"
         Height          =   255
         Index           =   28
         Left            =   240
         TabIndex        =   76
         Tag             =   "106"
         Top             =   2160
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Area Nucleo (sq.in.):"
         Height          =   255
         Index           =   27
         Left            =   240
         TabIndex        =   75
         Tag             =   "104"
         Top             =   1800
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Medida:"
         Height          =   255
         Index           =   26
         Left            =   240
         TabIndex        =   74
         Tag             =   "102"
         Top             =   1440
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Tipo de Rosca:"
         Height          =   255
         Index           =   61
         Left            =   240
         TabIndex        =   69
         Tag             =   "99"
         Top             =   1080
         Visible         =   0   'False
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cargas y Areas Requeridas"
      Height          =   3975
      Index           =   5
      Left            =   120
      TabIndex        =   27
      Tag             =   "83"
      Top             =   1800
      Visible         =   0   'False
      Width           =   3975
      Begin VB.Line Line2 
         Tag             =   "95"
         X1              =   240
         X2              =   3480
         Y1              =   2760
         Y2              =   2760
      End
      Begin VB.Line Line1 
         Tag             =   "89"
         X1              =   240
         X2              =   3480
         Y1              =   1560
         Y2              =   1560
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Wm2 Corregido: "
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   30
         Left            =   240
         TabIndex        =   79
         Tag             =   "96"
         Top             =   3240
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   2640
         TabIndex        =   78
         Tag             =   "97"
         Top             =   3240
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   2640
         TabIndex        =   73
         Tag             =   "94"
         Top             =   2160
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   2640
         TabIndex        =   72
         Tag             =   "88"
         Top             =   960
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   840
         TabIndex        =   71
         Tag             =   "92"
         Top             =   2160
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   840
         TabIndex        =   70
         Tag             =   "86"
         Top             =   960
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Am2:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   37
         Left            =   2160
         TabIndex        =   67
         Tag             =   "93"
         Top             =   2160
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Am1:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   34
         Left            =   2160
         TabIndex        =   66
         Tag             =   "87"
         Top             =   960
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Para Ajuste de Junta:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   18
         Left            =   240
         TabIndex        =   65
         Tag             =   "90"
         Top             =   1800
         Visible         =   0   'False
         Width           =   3015
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Para Condiciones Operativas"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   17
         Left            =   240
         TabIndex        =   64
         Tag             =   "84"
         Top             =   600
         Visible         =   0   'False
         Width           =   3015
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Wm1 :"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   35
         Left            =   240
         TabIndex        =   32
         Tag             =   "85"
         Top             =   960
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Wm2: "
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   36
         Left            =   240
         TabIndex        =   31
         Tag             =   "91"
         Top             =   2160
         Visible         =   0   'False
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo y Ajuste de Junta"
      Height          =   3975
      Index           =   4
      Left            =   4200
      TabIndex        =   28
      Tag             =   "69"
      Top             =   1800
      Visible         =   0   'False
      Width           =   3615
      Begin VB.TextBox Text5 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1080
         TabIndex        =   147
         Top             =   2280
         Width           =   975
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   146
         Top             =   1200
         Width           =   1455
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   145
         Top             =   840
         Width           =   2295
      End
      Begin VB.CommandButton Command4 
         Caption         =   "..."
         Height          =   255
         Left            =   2280
         TabIndex        =   61
         Tag             =   "76"
         Top             =   2280
         Width           =   255
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1080
         TabIndex        =   149
         Tag             =   "75"
         Top             =   1920
         Width           =   975
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1080
         TabIndex        =   148
         Tag             =   "75"
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "N (in):"
         Height          =   255
         Index           =   63
         Left            =   120
         TabIndex        =   144
         Tag             =   "79"
         Top             =   2280
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Espesor:"
         Height          =   255
         Index           =   62
         Left            =   120
         TabIndex        =   143
         Tag             =   "72"
         Top             =   1200
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Material::"
         Height          =   255
         Index           =   59
         Left            =   120
         TabIndex        =   142
         Tag             =   "70"
         Top             =   840
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "b (in):"
         Height          =   255
         Index           =   14
         Left            =   120
         TabIndex        =   63
         Tag             =   "81"
         Top             =   2640
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   1080
         TabIndex        =   62
         Tag             =   "75"
         Top             =   2640
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "y (psi):"
         Height          =   255
         Index           =   15
         Left            =   120
         TabIndex        =   34
         Tag             =   "77"
         Top             =   1920
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Factor m:"
         Height          =   255
         Index           =   16
         Left            =   120
         TabIndex        =   33
         Tag             =   "74"
         Top             =   1560
         Visible         =   0   'False
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Materiales y Tensiones Admisibles"
      Height          =   3975
      Index           =   3
      Left            =   120
      TabIndex        =   26
      Tag             =   "47"
      Top             =   1800
      Visible         =   0   'False
      Width           =   3975
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   141
         Tag             =   "63"
         Top             =   2040
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   140
         Tag             =   "56"
         Top             =   1320
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmBridas.frx":0547
         Left            =   1680
         List            =   "frmBridas.frx":0549
         Style           =   2  'Dropdown List
         TabIndex        =   139
         Tag             =   "49"
         Top             =   600
         Width           =   1695
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   0
         Left            =   3480
         TabIndex        =   138
         Tag             =   "50"
         Top             =   600
         Width           =   375
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   5
         Left            =   2520
         TabIndex        =   19
         Tag             =   "68"
         Top             =   2400
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   4
         Left            =   840
         TabIndex        =   18
         Tag             =   "66"
         Top             =   2400
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   2520
         TabIndex        =   17
         Tag             =   "61"
         Top             =   1680
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   840
         TabIndex        =   16
         Tag             =   "59"
         Top             =   1680
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   2520
         TabIndex        =   15
         Tag             =   "54"
         Top             =   960
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   840
         TabIndex        =   14
         Tag             =   "52"
         Top             =   960
         Width           =   855
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   1
         Left            =   3480
         TabIndex        =   51
         Tag             =   "57"
         Top             =   1320
         Width           =   375
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   2
         Left            =   3480
         TabIndex        =   50
         Tag             =   "64"
         Top             =   2040
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Snd :"
         Height          =   255
         Index           =   11
         Left            =   2040
         TabIndex        =   60
         Tag             =   "60"
         Top             =   1680
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sbd:"
         Height          =   255
         Index           =   10
         Left            =   2040
         TabIndex        =   59
         Tag             =   "67"
         Top             =   2400
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sfd :"
         Height          =   255
         Index           =   9
         Left            =   2040
         TabIndex        =   58
         Tag             =   "53"
         Top             =   960
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sba:"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   57
         Tag             =   "65"
         Top             =   2400
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sna :"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   56
         Tag             =   "58"
         Top             =   1680
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sfa:"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   55
         Tag             =   "51"
         Top             =   960
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Material de Cuello:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   54
         Tag             =   "55"
         Top             =   1320
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Material de Bulones:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   53
         Tag             =   "62"
         Top             =   2040
         Visible         =   0   'False
         Width           =   1455
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Material de la Brida:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   52
         Tag             =   "48"
         Top             =   600
         Visible         =   0   'False
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dimensiones de la Brida"
      Height          =   3975
      Index           =   2
      Left            =   3960
      TabIndex        =   20
      Tag             =   "22"
      Top             =   1800
      Visible         =   0   'False
      Width           =   3855
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   7
         Left            =   3120
         TabIndex        =   135
         Tag             =   "46"
         Top             =   2880
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   6
         Left            =   3120
         TabIndex        =   134
         Tag             =   "43"
         Top             =   2520
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   5
         Left            =   3120
         TabIndex        =   133
         Tag             =   "40"
         Top             =   2160
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   4
         Left            =   3120
         TabIndex        =   132
         Tag             =   "37"
         Top             =   1800
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   3
         Left            =   3120
         TabIndex        =   131
         Tag             =   "34"
         Top             =   1440
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   2
         Left            =   3120
         TabIndex        =   130
         Tag             =   "31"
         Top             =   1080
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   1
         Left            =   3120
         TabIndex        =   129
         Tag             =   "28"
         Top             =   720
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   0
         Left            =   3120
         TabIndex        =   128
         Tag             =   "25"
         Top             =   360
         Width           =   615
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   0
         Left            =   2280
         TabIndex        =   6
         Tag             =   "24"
         Top             =   360
         Visible         =   0   'False
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   1
         Left            =   2280
         TabIndex        =   7
         Tag             =   "27"
         Top             =   720
         Visible         =   0   'False
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   2280
         TabIndex        =   8
         Tag             =   "30"
         Top             =   1080
         Visible         =   0   'False
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   3
         Left            =   2280
         TabIndex        =   9
         Tag             =   "33"
         Top             =   1440
         Visible         =   0   'False
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   4
         Left            =   2280
         TabIndex        =   10
         Tag             =   "36"
         Top             =   1800
         Visible         =   0   'False
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   5
         Left            =   2280
         TabIndex        =   11
         Tag             =   "39"
         Top             =   2160
         Visible         =   0   'False
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   7
         Left            =   2280
         TabIndex        =   13
         Tag             =   "45"
         Top             =   2880
         Visible         =   0   'False
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   6
         Left            =   2280
         TabIndex        =   12
         Tag             =   "42"
         Top             =   2520
         Visible         =   0   'False
         Width           =   732
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor de Corrosión cf:"
         Height          =   255
         Index           =   60
         Left            =   240
         TabIndex        =   49
         Tag             =   "44"
         Top             =   2880
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Longitud del Cuello h:"
         Height          =   255
         Index           =   25
         Left            =   240
         TabIndex        =   48
         Tag             =   "41"
         Top             =   2520
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Mayor Cuello g1:"
         Height          =   255
         Index           =   24
         Left            =   240
         TabIndex        =   47
         Tag             =   "38"
         Top             =   2160
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Menor Cuello go:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   46
         Tag             =   "35"
         Top             =   1800
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diám.Reacción Junta G:"
         Height          =   255
         Index           =   22
         Left            =   240
         TabIndex        =   45
         Tag             =   "32"
         Top             =   1440
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diámetro Bulones C:"
         Height          =   255
         Index           =   21
         Left            =   240
         TabIndex        =   44
         Tag             =   "29"
         Top             =   1080
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Dimetro Interior B o B':"
         Height          =   255
         Index           =   20
         Left            =   240
         TabIndex        =   43
         Tag             =   "26"
         Top             =   720
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diámetro Exterior A:"
         Height          =   255
         Index           =   19
         Left            =   240
         TabIndex        =   42
         Tag             =   "23"
         Top             =   360
         Visible         =   0   'False
         Width           =   2175
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo de Brida"
      Height          =   3975
      Index           =   1
      Left            =   120
      TabIndex        =   25
      Tag             =   "12"
      Top             =   1800
      Visible         =   0   'False
      Width           =   3735
      Begin VB.OptionButton Option1 
         Caption         =   "Reversa"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   1
         Tag             =   "14"
         Top             =   600
         Width           =   2175
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Normal"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   0
         Tag             =   "13"
         Top             =   240
         Width           =   2175
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   1
         Left            =   2880
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas.frx":054B
         Style           =   1  'Graphical
         TabIndex        =   3
         Tag             =   "17"
         Top             =   1440
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   3
         Left            =   2880
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas.frx":098D
         Style           =   1  'Graphical
         TabIndex        =   5
         Tag             =   "19"
         Top             =   2640
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   2
         Left            =   2880
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas.frx":0DCF
         Style           =   1  'Graphical
         TabIndex        =   4
         Tag             =   "18"
         Top             =   2040
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   0
         Left            =   2880
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas.frx":1211
         Style           =   1  'Graphical
         TabIndex        =   2
         Tag             =   "16"
         Top             =   840
         Width           =   495
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   1200
         TabIndex        =   41
         Tag             =   "21"
         Top             =   2880
         Width           =   1455
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "App.2 Fig.: "
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   40
         Tag             =   "20"
         Top             =   2880
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1815
         Left            =   240
         Stretch         =   -1  'True
         Tag             =   "15"
         Top             =   960
         Width           =   2055
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Identificación de la Brida"
      Height          =   1575
      Index           =   0
      Left            =   75
      TabIndex        =   24
      Tag             =   "4"
      Top             =   75
      Width           =   7695
      Begin VB.TextBox Text4 
         Height          =   285
         Left            =   1680
         TabIndex        =   116
         Tag             =   "10"
         Top             =   1080
         Width           =   4335
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   6240
         TabIndex        =   137
         Tag             =   "11"
         Top             =   1080
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Función:"
         Height          =   255
         Index           =   1
         Left            =   600
         TabIndex        =   117
         Tag             =   "9"
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1680
         TabIndex        =   39
         Tag             =   "8"
         Top             =   720
         Width           =   4335
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1680
         TabIndex        =   38
         Tag             =   "6"
         Top             =   360
         Width           =   4335
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Plano y Posición:"
         Height          =   252
         Index           =   54
         Left            =   840
         TabIndex        =   37
         Tag             =   "13"
         Top             =   2640
         Visible         =   0   'False
         Width           =   1332
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Función:"
         Height          =   252
         Index           =   53
         Left            =   840
         TabIndex        =   36
         Tag             =   "9"
         Top             =   1680
         Visible         =   0   'False
         Width           =   1332
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   52
         Left            =   600
         TabIndex        =   35
         Tag             =   "5"
         Top             =   360
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diámetro:"
         Height          =   252
         Index           =   58
         Left            =   840
         TabIndex        =   30
         Tag             =   "11"
         Top             =   2160
         Visible         =   0   'False
         Width           =   1332
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   57
         Left            =   600
         TabIndex        =   29
         Tag             =   "7"
         Top             =   720
         Width           =   615
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   372
      Index           =   2
      Left            =   6000
      TabIndex        =   23
      Tag             =   "3"
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Siguiente"
      Height          =   372
      Index           =   1
      Left            =   4080
      TabIndex        =   22
      Tag             =   "2"
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Anterior"
      Height          =   372
      Index           =   0
      Left            =   2160
      TabIndex        =   21
      Tag             =   "1"
      Top             =   5880
      Width           =   1812
   End
End
Attribute VB_Name = "frmBridas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Brida As clsBrida
Private Junta As clsJunta
Private Acero As clsAcero
Private Bulon As clsBulon
Private strSketch(21) As String
Private strPicture As String
Private lngIndex As Double
Private sngP As Single ' Presion maxima admisible
Private lngTC As Long ' Temperatura en ºC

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
                Set rst = Junta.GetListEsp(Combo2(0).Text)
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
            Set rst = Junta.GetData(Combo2(0).Text, Combo2(1).Text)
            With rst
                Label3(0).Caption = Format(!m, "0.00")
                Label3(1).Caption = Format(!Y * 145, "0")
            End With
    End Select
End Sub

Private Sub Combo3_Click(Index As Integer)
    Dim sngDia As Single
    Dim sngAre As Single
    Dim rst As Recordset
    Set Bulon = New clsBulon
    Select Case Index
         Case 0
            If Combo3(0).Text = "METRICA" Then
            
            ElseIf Combo3(0).Text = "UNC" Then
'                Set rst = Bulon.GetData("UNC", Combo3(0).Text)
'                sngDia = rst!DiamNucleo
'                sngAre = rst!RootArea
'                Label5(0).Caption = Format(sngDia, "0.00")
'                Label5(0).Caption = Format(sngAre, "0.00")
            Else
                MsgBox "Seleccione el tipo de rosca", vbExclamation + vbOKOnly, "Tipo de Rosca"
            End If
        Case 1
            If Combo3(0).Text = "METRICA" Then
            
            ElseIf Combo3(0).Text = "UNC" Then
                Set rst = Bulon.GetData("UNC", Combo3(1).Text)
                sngDia = rst!DiamNucleo
                Label5(0).Caption = Format(sngDia, "0.00")
            Else
                MsgBox "Seleccione el tipo de rosca", vbExclamation + vbOKOnly, "Tipo de Rosca"
            End If
        Case 2
            If Combo3(0).Text = "METRICA" Then
            
            ElseIf Combo3(0).Text = "UNC" Then
                Set rst = Bulon.GetData("UNC", Combo3(1).Text)
                sngAre = rst!RootArea
                Label5(1).Caption = Format(sngAre * CLng(Combo3(2).Text), "0.00")
            Else
                MsgBox "Seleccione el tipo de rosca", vbExclamation + vbOKOnly, "Tipo de Rosca"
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
    Brida.TipoBrida = strSketch(lngIndex)
    strPicture = strPath + "Imagenes\Brida" + strSketch(lngIndex) + ".jpg"
    Image1.Picture = LoadPicture(strPicture)
    Label1(2).Caption = strSketch(lngIndex)
    Text1(0).SetFocus
End Sub

Private Sub Command3_Click(Index As Integer)
    Dim lngTF As Long
    Dim strAce As String
    Select Case Index
        Case 0 ' Material de Brida
            strAce = Combo1(0).Text
            lngTF = lngTC * 1.8 + 32
            Text2(0).Text = Format((Acero.TensionAdm(lngTF, strAce)) / 14.2233, "0")
            Text2(1).Text = Format((Acero.TensionAdm(lngTF, strAce)) / 14.2233, "0")
        Case 1 ' Material de Cuello
            strAce = Combo1(1).Text
            lngTF = lngTC * 1.8 + 32
            Text2(2).Text = Format((Acero.TensionAdm(lngTF, strAce)) / 14.2233, "0")
            Text2(3).Text = Format((Acero.TensionAdm(lngTF, strAce)) / 14.2233, "0")
        Case 2 ' Material de Esparragos
            strAce = Combo1(2).Text
            lngTF = lngTC * 1.8 + 32
            Text2(4).Text = Format((Acero.TensionAdm(lngTF, strAce)) / 14.2233, "0")
            Text2(5).Text = Format((Acero.TensionAdm(lngTF, strAce)) / 14.2233, "0")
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

Private Sub Form_Load()
    Dim strUsu As String
    Dim strMod As String
    Dim lngBri As String
    Dim rst As DAO.Recordset
    Me.Height = 6855
    Me.Width = 8025
    Me.Left = frmModelo.Left + 330
    Me.Top = frmModelo.Top + 330
    strUsu = frmModelo.Combo1(0).Text
    strMod = frmModelo.Combo1(1).Text
    ' sngP = CSng(frmModelo.Text1(0).Text)
    'lngTC = CLng(frmModelo.Text1(1).Text)
    lngBri = Val(Right(frmModelo.List1.Text, 1))
    Label1(0).Caption = strUsu
    Label1(1).Caption = strMod
    Label1(3).Caption = lngBri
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
    Set Acero = New clsAcero
    Set rst = Acero.GetListASTM
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(0).AddItem !Acero
                Combo1(1).AddItem !Acero
                Combo1(2).AddItem !Acero
                .MoveNext
            Loop
        End If
    End With
    Set Junta = New clsJunta
    Set rst = Junta.GetList
    With rst
        Do Until .EOF
            Combo2(0).AddItem !Tipo
            .MoveNext
        Loop
    End With
    Set Bulon = New clsBulon
    Set rst = Bulon.GetListNor
    With rst
        Do Until .EOF
            Combo3(0).AddItem !Norma
            .MoveNext
        Loop
    End With
    rst.Close
    Set rst = Nothing
    Set Brida = New clsBrida
    FormFill lngBri
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set Brida = Nothing
End Sub

Private Sub Option1_Click(Index As Integer)
    Select Case Index
        Case 0
            Brida.TipoBrida = strSketch(0)
            strPicture = strPath & "Imagenes\Brida" + strSketch(0) + ".jpg"
        Case 1
            Brida.TipoBrida = strSketch(20)
            strPicture = strPath + "Imagenes\Brida" + strSketch(20) + ".jpg"
    End Select
    Image1.Picture = LoadPicture(strPicture)
    Label1(2).Caption = strSketch(lngIndex)
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    SendKeys "{End}+{Home}"
End Sub

Private Sub Text2_GotFocus(Index As Integer)
    SendKeys "{End}+{Home}"
End Sub

Private Sub Text3_GotFocus()
    SendKeys "{End}+{Home}"
End Sub

Private Sub FormFill(ByVal lngBri As Long)
    Dim I As Integer
    If Label1(0).Caption <> "" And Label1(1).Caption <> "" Then
        Dim rst As DAO.Recordset
        Set Brida = New clsBrida
        Set rst = Brida.GetData(Label1(0).Caption, Label1(1).Caption, lngBri)
        With rst
            If .EOF And .BOF Then
                FormClear
            Else
                If Mid(!TipoBrida, Len(!TipoBrida), 1) = "L" Then
                    Option1(0).Value = True
                    For I = 0 To 19
                        If strSketch(I) = !Sketch Then
                            strPicture = strPath & strData + "Imagenes\Brida" + !Sketch + ".jpg"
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
                Text4.Text = !Funcion & ""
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
                Text2(1).Text = !Sf
                For I = 0 To Combo1(1).ListCount - 1
                    If Combo1(1).List(I) = !MaterCuello Then
                        Combo1(1).ListIndex = I
                    End If
                Next
                Text2(2).Text = !Sn
                Text2(3).Text = !Sn
                For I = 0 To Combo1(2).ListCount - 1
                    If Combo1(2).List(I) = !MaterBulon Then
                        Combo1(2).ListIndex = I
                    End If
                Next
                Text2(4).Text = !Sba
                Text2(5).Text = !Sbd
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
                Label3(2).Caption = Format(!bo, "0.000")
'                Label3(8).Caption = Format(!Wo, "0.000")
'                Label3(9).Caption = Format(!Tn, "0.000")
'                Label3(10).Caption = Format(!bo, "0.000")
                Label4(0).Caption = !Wm1
                Label4(1).Caption = !Wm2
                Label4(4).Caption = !W
                Label4(2).Caption = Format(!Am1, "0.00")
                Label4(3).Caption = Format(!Am2, "0.00")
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
                Label5(0).Caption = Format(!Abu, "0.000")
                For I = 0 To Combo3(2).ListCount - 1
                    If Combo3(2).List(I) = !Nb Then
                        Combo3(2).ListIndex = I
                    End If
                Next
                Label5(1).Caption = Format(!Abu * !Nb, "0.00")
                Text3.Text = !tnom
                Label6(0).Caption = !HDo
                Label6(1).Caption = !hD
                Label6(2).Caption = !HGo
                Label6(3).Caption = !hG
                Label6(4).Caption = !HTo
                Label6(5).Caption = !hT
                Label6(6).Caption = !Mo1
                Label6(7).Caption = !W
                Label6(8).Caption = !hG
                Label6(9).Caption = !Mo2
            End If
        End With
    End If
'    rst.Close
'    Set rst = Nothing
End Sub

Private Sub FormClear()


End Sub
