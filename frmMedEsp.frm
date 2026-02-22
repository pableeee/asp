VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmMedEsp 
   Caption         =   "Medición de Espesores"
   ClientHeight    =   6675
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10275
   Icon            =   "frmMedEsp.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6675
   ScaleWidth      =   10275
   Begin VB.Frame Frame3 
      Caption         =   "Actas"
      Height          =   1575
      Left            =   7200
      TabIndex        =   66
      Top             =   120
      Width           =   3015
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   5
         ItemData        =   "frmMedEsp.frx":0442
         Left            =   1200
         List            =   "frmMedEsp.frx":0444
         Sorted          =   -1  'True
         TabIndex        =   78
         Top             =   720
         Width           =   1575
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Left            =   1200
         TabIndex        =   73
         Top             =   1080
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         Format          =   68157441
         CurrentDate     =   38822
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   4
         ItemData        =   "frmMedEsp.frx":0446
         Left            =   1200
         List            =   "frmMedEsp.frx":0448
         Sorted          =   -1  'True
         TabIndex        =   67
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Nro.Acta Ver.:"
         Height          =   255
         Index           =   24
         Left            =   120
         TabIndex        =   79
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha:"
         Height          =   315
         Index           =   21
         Left            =   120
         TabIndex        =   74
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Esquema:"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   68
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Equipo de Medición Ultrasónico"
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   47
      Top             =   1800
      Width           =   5775
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   2
         Left            =   3480
         TabIndex        =   92
         Top             =   720
         Width           =   2175
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         Left            =   960
         TabIndex        =   4
         Top             =   720
         Width           =   1335
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         ItemData        =   "frmMedEsp.frx":044A
         Left            =   960
         List            =   "frmMedEsp.frx":044C
         TabIndex        =   3
         Top             =   360
         Width           =   4695
      End
      Begin VB.Label Label1 
         Caption         =   "Transductor:"
         Height          =   255
         Index           =   25
         Left            =   2520
         TabIndex        =   93
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   14
         Left            =   240
         TabIndex        =   62
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Nº Serie:"
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   60
         Top             =   720
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos Generales del Modelo"
      Height          =   1575
      Index           =   4
      Left            =   120
      TabIndex        =   43
      Top             =   120
      Width           =   6975
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Index           =   0
         Left            =   6480
         TabIndex        =   77
         ToolTipText     =   "Nueva Acta de Medición"
         Top             =   1080
         Width           =   255
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "frmMedEsp.frx":044E
         Left            =   4800
         List            =   "frmMedEsp.frx":0450
         Sorted          =   -1  'True
         TabIndex        =   75
         Top             =   1080
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmMedEsp.frx":0452
         Left            =   960
         List            =   "frmMedEsp.frx":0454
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1080
         Width           =   2175
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmMedEsp.frx":0456
         Left            =   960
         List            =   "frmMedEsp.frx":0458
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   360
         Width           =   5775
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmMedEsp.frx":045A
         Left            =   960
         List            =   "frmMedEsp.frx":045C
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   720
         Width           =   5775
      End
      Begin VB.Label Label1 
         Caption         =   "Nro.Acta:"
         Height          =   255
         Index           =   17
         Left            =   3840
         TabIndex        =   76
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   46
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   22
         Left            =   240
         TabIndex        =   45
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Nº Int.:"
         Height          =   255
         Index           =   18
         Left            =   240
         TabIndex        =   44
         Top             =   1080
         Width           =   1575
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   3
      Left            =   7800
      TabIndex        =   36
      Top             =   6240
      Width           =   2415
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   5160
      TabIndex        =   35
      Top             =   6240
      Width           =   2535
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2520
      TabIndex        =   34
      Top             =   6240
      Width           =   2535
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   33
      Top             =   6240
      Width           =   2295
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cabezales"
      Height          =   3015
      Index           =   1
      Left            =   120
      TabIndex        =   42
      Top             =   3120
      Width           =   5775
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   27
         Left            =   3720
         TabIndex        =   16
         Top             =   2520
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   26
         Left            =   3720
         TabIndex        =   15
         Top             =   2160
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   25
         Left            =   3720
         TabIndex        =   14
         Top             =   1800
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   24
         Left            =   3720
         TabIndex        =   13
         Top             =   1200
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   23
         Left            =   3720
         TabIndex        =   12
         Top             =   840
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   22
         Left            =   3720
         TabIndex        =   11
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   21
         Left            =   1320
         TabIndex        =   10
         Top             =   2520
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   20
         Left            =   1320
         TabIndex        =   9
         Top             =   2160
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   19
         Left            =   1320
         TabIndex        =   8
         Top             =   1800
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   18
         Left            =   1320
         TabIndex        =   7
         Top             =   1200
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   17
         Left            =   1320
         TabIndex        =   6
         Top             =   840
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   16
         Left            =   1320
         TabIndex        =   5
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "Derecho o Inferior"
         Height          =   375
         Index           =   13
         Left            =   2160
         TabIndex        =   85
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label Label3 
         Caption         =   "Izquierdo o Superior"
         Height          =   255
         Index           =   12
         Left            =   2040
         TabIndex        =   84
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label3 
         Caption         =   "12"
         Height          =   255
         Index           =   11
         Left            =   3240
         TabIndex        =   83
         Top             =   2520
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "11"
         Height          =   255
         Index           =   10
         Left            =   3240
         TabIndex        =   82
         Top             =   2160
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "10"
         Height          =   255
         Index           =   9
         Left            =   3240
         TabIndex        =   81
         Top             =   1800
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "9"
         Height          =   255
         Index           =   8
         Left            =   3240
         TabIndex        =   80
         Top             =   1200
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "8"
         Height          =   255
         Index           =   7
         Left            =   3240
         TabIndex        =   59
         Top             =   840
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "7"
         Height          =   255
         Index           =   6
         Left            =   3240
         TabIndex        =   58
         Top             =   480
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "6"
         Height          =   255
         Index           =   5
         Left            =   960
         TabIndex        =   53
         Top             =   2520
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "5"
         Height          =   255
         Index           =   4
         Left            =   960
         TabIndex        =   52
         Top             =   2160
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "4"
         Height          =   255
         Index           =   3
         Left            =   960
         TabIndex        =   51
         Top             =   1800
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "3"
         Height          =   255
         Index           =   2
         Left            =   960
         TabIndex        =   50
         Top             =   1200
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "2"
         Height          =   255
         Index           =   1
         Left            =   960
         TabIndex        =   49
         Top             =   840
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "1"
         Height          =   255
         Index           =   0
         Left            =   960
         TabIndex        =   48
         Top             =   480
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Medición de Envolvente (E)"
      Height          =   4335
      Index           =   0
      Left            =   6000
      TabIndex        =   37
      Top             =   1800
      Width           =   4215
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   33
         Left            =   3120
         TabIndex        =   91
         Top             =   3960
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   32
         Left            =   3120
         TabIndex        =   90
         Top             =   3600
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   31
         Left            =   3120
         TabIndex        =   89
         Top             =   3240
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   30
         Left            =   1320
         TabIndex        =   88
         Top             =   3960
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   29
         Left            =   1320
         TabIndex        =   87
         Top             =   3600
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   28
         Left            =   1320
         TabIndex        =   86
         Top             =   3240
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   13
         Left            =   3120
         TabIndex        =   30
         Top             =   2160
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   12
         Left            =   3120
         TabIndex        =   29
         Top             =   1800
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   14
         Left            =   3120
         TabIndex        =   31
         Top             =   2520
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   15
         Left            =   3120
         TabIndex        =   32
         Top             =   2880
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   10
         Left            =   3120
         TabIndex        =   27
         Top             =   1080
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   9
         Left            =   3120
         TabIndex        =   26
         Top             =   720
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   8
         Left            =   3120
         TabIndex        =   25
         Top             =   360
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   11
         Left            =   3120
         TabIndex        =   28
         Top             =   1440
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   4
         Left            =   1320
         TabIndex        =   21
         Top             =   1800
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   5
         Left            =   1320
         TabIndex        =   22
         Top             =   2160
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   6
         Left            =   1320
         TabIndex        =   23
         Top             =   2520
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   7
         Left            =   1320
         TabIndex        =   24
         Top             =   2880
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   1320
         TabIndex        =   20
         Top             =   1440
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   1320
         TabIndex        =   19
         Top             =   1080
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   1320
         TabIndex        =   18
         Top             =   720
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   1320
         TabIndex        =   17
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "E44:"
         Height          =   255
         Index           =   20
         Left            =   2640
         TabIndex        =   72
         Top             =   2880
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E34:"
         Height          =   255
         Index           =   19
         Left            =   2640
         TabIndex        =   71
         Top             =   1440
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E24:"
         Height          =   255
         Index           =   16
         Left            =   960
         TabIndex        =   70
         Top             =   2880
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E14:"
         Height          =   255
         Index           =   15
         Left            =   960
         TabIndex        =   69
         Top             =   1440
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E43:"
         Height          =   255
         Index           =   11
         Left            =   2640
         TabIndex        =   65
         Top             =   2520
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E42:"
         Height          =   255
         Index           =   10
         Left            =   2640
         TabIndex        =   64
         Top             =   2160
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E41:"
         Height          =   255
         Index           =   9
         Left            =   2640
         TabIndex        =   63
         Top             =   1800
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E33:"
         Height          =   255
         Index           =   8
         Left            =   2640
         TabIndex        =   61
         Top             =   1080
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E32:"
         Height          =   255
         Index           =   7
         Left            =   2640
         TabIndex        =   57
         Top             =   720
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E31:"
         Height          =   255
         Index           =   6
         Left            =   2640
         TabIndex        =   56
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E23:"
         Height          =   255
         Index           =   5
         Left            =   960
         TabIndex        =   55
         Top             =   2520
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E22:"
         Height          =   255
         Index           =   4
         Left            =   960
         TabIndex        =   54
         Top             =   2160
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E21:"
         Height          =   255
         Index           =   3
         Left            =   960
         TabIndex        =   41
         Top             =   1800
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E13:"
         Height          =   255
         Index           =   2
         Left            =   960
         TabIndex        =   40
         Top             =   1080
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E12:"
         Height          =   255
         Index           =   1
         Left            =   960
         TabIndex        =   39
         Top             =   720
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E11:"
         Height          =   255
         Index           =   0
         Left            =   960
         TabIndex        =   38
         Top             =   360
         Width           =   375
      End
   End
End
Attribute VB_Name = "frmMedEsp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim strCod As String
Dim strConfig As String
Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private MedEsp As clsMedEsp
Private ActVer As clsActVer

Private Sub Combo1_Change(Index As Integer)
    If Index = 3 Then
        FormFill
    End If
End Sub

Private Sub Combo1_Click(Index As Integer)
    Dim strNro As String
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Con la seleccion del Usuario se buscan los modelos
            Combo1(1).Clear
            Combo1(2).Clear
            Combo1(3).Clear
            FormClear
            Set Modelo = New clsModelo
            Set rst = Modelo.GetList(Combo1(0).Text)
            With rst
                If .EOF And .BOF Then
                Else
                    Do Until .EOF
                        Combo1(1).AddItem !Modelo
                        .MoveNext
                    Loop
                End If
            End With
            rst.Close
            Set rst = Nothing
        Case 1 ' Con la seleccion del Modelo se buscan los ID
            Combo1(2).Clear
            Combo1(3).Clear
            FormClear
            Set rst = Modelo.GetData(Combo1(0).Text, Combo1(1).Text)
            strConfig = rst!Config
            strCod = rst!Codigo
            If strCod = "ASME VIII-DIV.1" Then
                Select Case strConfig
                    Case "12"
                        Frame1(1).Caption = "Medición Cabezales Torisféricos (C)"
                        Label3(0).Caption = "C11:"
                        Label3(1).Caption = "C12:"
                        Label3(2).Caption = "C13:"
                        Label3(3).Caption = "C14:"
                        Label3(4).Caption = "C21:"
                        Label3(5).Caption = "C22:"
                        Label3(6).Caption = "C23:"
                        Label3(7).Caption = "C24:"
                        Label3(8).Caption = "C31:"
                        Label3(9).Caption = "C32:"
                        Label3(10).Caption = "C33:"
                        Label3(11).Caption = "C34:"
                    Case "13"
                        Frame1(1).Caption = "Medición Cabezales Semielípticos (C)"
                        Label3(0).Caption = "C11:"
                        Label3(1).Caption = "C12:"
                        Label3(2).Caption = "C13:"
                        Label3(3).Caption = "C14:"
                        Label3(4).Caption = "C21:"
                        Label3(5).Caption = "C22:"
                        Label3(6).Caption = "C23:"
                        Label3(7).Caption = "C24:"
                        Label3(8).Caption = "C31:"
                        Label3(9).Caption = "C32:"
                        Label3(10).Caption = "C33:"
                        Label3(11).Caption = "C34:"
' Corregido hasta aqui.
                    Case "1367"
                        Frame1(1).Caption = "Medición de Tapa (T) y Cabezal Semielíptico (C)"
                        Label3(0).Caption = "T11:"
                        Label3(1).Caption = "T12:"
                        Label3(2).Caption = "T13:"
                        Label3(3).Caption = "T14:"
                        Label3(4).Caption = "C21:"
                        Label3(5).Caption = "C22:"
                        Label3(6).Caption = "C23:"
                        Label3(7).Caption = "C24:"
                    Case "14"
                        Frame1(1).Caption = "Medición Cabezales Semiesféricos (C)"
                        Label3(0).Caption = "C11:"
                        Label3(1).Caption = "C12:"
                        Label3(2).Caption = "C13:"
                        Label3(3).Caption = "C14:"
                        Label3(4).Caption = "C21:"
                        Label3(5).Caption = "C22:"
                        Label3(6).Caption = "C23:"
                        Label3(7).Caption = "C24:"
                    Case "15"
                        Frame1(1).Caption = "Medición Cabezales Semiesféricos (C)"
                        Label3(0).Caption = "C11:"
                        Label3(1).Caption = "C12:"
                        Label3(2).Caption = "C13:"
                        Label3(3).Caption = "C14:"
                        Label3(4).Caption = "C21:"
                        Label3(5).Caption = "C22:"
                        Label3(6).Caption = "C23:"
                        Label3(7).Caption = "C24:"
                    Case "16"
                        Frame1(1).Caption = "Medición Tapas Planas (T)"
                        Label3(0).Caption = "T11:"
                        Label3(1).Caption = "T12:"
                        Label3(2).Caption = "T13:"
                        Label3(3).Caption = "T14:"
                        Label3(4).Caption = "T15:"
                        Label3(5).Caption = "T16:"
                        Label3(6).Caption = "T21:"
                        Label3(7).Caption = "T22:"
                        Label3(8).Caption = "T23:"
                        Label3(9).Caption = "T24:"
                        Label3(10).Caption = "T25:"
                        Label3(11).Caption = "T26:"
                    Case "18"
                        Frame1(1).Caption = "Medición Placas Tubulares (P)"
                        Label3(0).Caption = "P11:"
                        Label3(1).Caption = "P12:"
                        Label3(2).Caption = "P13:"
                        Label3(3).Caption = "P14:"
                        Label3(4).Caption = "P21:"
                        Label3(5).Caption = "P22:"
                        Label3(6).Caption = "P23:"
                        Label3(7).Caption = "P24:"
                End Select
            ElseIf strCod = "IRAM 2526/97" Then
                Frame1(1).Caption = "Medición Cabezales (C)"
                Label3(0).Caption = "C11:"
                Label3(1).Caption = "C12:"
                Label3(2).Caption = "C13:"
                Label3(3).Caption = "C14:"
                Label3(4).Caption = "C21:"
                Label3(5).Caption = "C22:"
                Label3(6).Caption = "C23:"
                Label3(7).Caption = "C24:"
            End If
            Set Aparato = New clsAparato
            Set rst = Aparato.GetListID(Combo1(0).Text, Combo1(1).Text)
            With rst
                If .EOF And .BOF Then
                Else
                    Do Until .EOF
                        Combo1(2).AddItem !IDInterno
                        .MoveNext
                    Loop
                End If
            End With
            rst.Close
            Set rst = Nothing
        Case 2 ' Con la selecion del Nº interno se busca la config y las etiquetas _
                y las fechas de los distintos ensayos
            Combo1(3).Clear
            FormClear
            Set MedEsp = New clsMedEsp
            Set rst = MedEsp.GetList(Combo1(0).Text, Combo1(1).Text, Combo1(2).Text)
            With rst
                If .EOF And .BOF Then
                Else
                    Do Until .EOF
                        Combo1(3).AddItem !NroActa
                        .MoveNext
                    Loop
                End If
            End With
            rst.Close
            Set rst = Nothing
        Case 3 ' Selecciona el ensayo
            FormFill
        Case 5
            strNro = Combo1(5).Text
            Set rst = ActVer.GetFec(strNro)
            If Not rst.EOF And Not rst.BOF Then
                DTPicker1.Value = rst!Fecha
            Else
                MsgBox "No está establecida la fecha de Acta de Verificación", vbInformation + vbOKOnly, "Falta Acta de Verificación"
            End If
    End Select
End Sub




Private Sub Command1_Click(Index As Integer)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Dim wdApp As Object
    Dim sngMin As Single
    sngMin = 100
    On Error GoTo ErrHandle
    Select Case Index
        Case 0 ' Grabar
            If Combo1(3).Text <> "" Then
                MedEsp.Usuario = Combo1(0).Text & ""
                MedEsp.Modelo = Combo1(1).Text & ""
                MedEsp.ID = Combo1(2).Text & ""
                MedEsp.NroActa = Combo1(3).Text & ""
                MedEsp.Fecha = DTPicker1.Value
                MedEsp.Esquema = Combo1(4).Text & ""
                MedEsp.NroAcVer = Combo1(5).Text & ""
                MedEsp.EqMedModr = Combo2(0).Text & ""
                MedEsp.EqMedNro = Combo2(1).Text & ""
                MedEsp.EqMedTrans = Combo2(2).Text & ""
                If IsNumeric(Text1(0).Text) Then
                    MedEsp.E11 = CSng(Text1(0).Text)
                End If
                If IsNumeric(Text1(1).Text) Then
                    MedEsp.E12 = CSng(Text1(1).Text)
                End If
                If IsNumeric(Text1(2).Text) Then
                    MedEsp.E13 = CSng(Text1(2).Text)
                End If
                If IsNumeric(Text1(3).Text) Then
                    MedEsp.E14 = CSng(Text1(3).Text)
                End If
                If IsNumeric(Text1(4).Text) Then
                    MedEsp.E21 = CSng(Text1(4).Text)
                End If
                If IsNumeric(Text1(5).Text) Then
                    MedEsp.E22 = CSng(Text1(5).Text)
                End If
                If IsNumeric(Text1(6).Text) Then
                    MedEsp.E23 = CSng(Text1(6).Text)
                End If
                If IsNumeric(Text1(7).Text) Then
                    MedEsp.E24 = CSng(Text1(7).Text)
                End If
                If IsNumeric(Text1(8).Text) Then
                    MedEsp.E31 = CSng(Text1(8).Text)
                End If
                If IsNumeric(Text1(9).Text) Then
                    MedEsp.E32 = CSng(Text1(9).Text)
                End If
                If IsNumeric(Text1(10).Text) Then
                    MedEsp.E33 = CSng(Text1(10).Text)
                End If
                If IsNumeric(Text1(11).Text) Then
                    MedEsp.E34 = CSng(Text1(11).Text)
                End If
                If IsNumeric(Text1(12).Text) Then
                    MedEsp.E41 = CSng(Text1(12).Text)
                End If
                If IsNumeric(Text1(13).Text) Then
                    MedEsp.E42 = CSng(Text1(13).Text)
                End If
                If IsNumeric(Text1(14).Text) Then
                    MedEsp.E43 = CSng(Text1(14).Text)
                End If
                If IsNumeric(Text1(15).Text) Then
                    MedEsp.E44 = CSng(Text1(15).Text)
                End If
                If IsNumeric(Text1(28).Text) Then
                    MedEsp.E19 = CSng(Text1(28).Text)
                End If
                If IsNumeric(Text1(29).Text) Then
                    MedEsp.E110 = CSng(Text1(29).Text)
                End If
                If IsNumeric(Text1(30).Text) Then
                    MedEsp.E111 = CSng(Text1(30).Text)
                End If
                If IsNumeric(Text1(31).Text) Then
                    MedEsp.E29 = CSng(Text1(31).Text)
                End If
                If IsNumeric(Text1(32).Text) Then
                    MedEsp.E210 = CSng(Text1(32).Text)
                End If
                If IsNumeric(Text1(33).Text) Then
                    MedEsp.E211 = CSng(Text1(33).Text)
                End If
                If strCod = "ASME VIII-DIV.1" Then
                    Select Case strConfig
                        Case "12"
                            If IsNumeric(Text1(16).Text) Then MedEsp.C11 = CSng(Text1(16).Text)
                            If IsNumeric(Text1(17).Text) Then MedEsp.C12 = CSng(Text1(17).Text)
                            If IsNumeric(Text1(18).Text) Then MedEsp.C13 = CSng(Text1(18).Text)
                            If IsNumeric(Text1(19).Text) Then MedEsp.C14 = CSng(Text1(19).Text)
                            If IsNumeric(Text1(20).Text) Then MedEsp.C15 = CSng(Text1(20).Text)
                            If IsNumeric(Text1(21).Text) Then MedEsp.C16 = CSng(Text1(21).Text)
                            If IsNumeric(Text1(22).Text) Then MedEsp.C21 = CSng(Text1(22).Text)
                            If IsNumeric(Text1(23).Text) Then MedEsp.C22 = CSng(Text1(23).Text)
                            If IsNumeric(Text1(24).Text) Then MedEsp.C23 = CSng(Text1(24).Text)
                            If IsNumeric(Text1(25).Text) Then MedEsp.C24 = CSng(Text1(25).Text)
                            If IsNumeric(Text1(26).Text) Then MedEsp.C25 = CSng(Text1(26).Text)
                            If IsNumeric(Text1(27).Text) Then MedEsp.C26 = CSng(Text1(27).Text)
                        Case "13"
                            If IsNumeric(Text1(16).Text) Then MedEsp.C11 = CSng(Text1(16).Text)
                            If IsNumeric(Text1(17).Text) Then MedEsp.C12 = CSng(Text1(17).Text)
                            If IsNumeric(Text1(18).Text) Then MedEsp.C13 = CSng(Text1(18).Text)
                            If IsNumeric(Text1(19).Text) Then MedEsp.C14 = CSng(Text1(19).Text)
                            If IsNumeric(Text1(20).Text) Then MedEsp.C15 = CSng(Text1(20).Text)
                            If IsNumeric(Text1(21).Text) Then MedEsp.C16 = CSng(Text1(21).Text)
                            If IsNumeric(Text1(22).Text) Then MedEsp.C21 = CSng(Text1(22).Text)
                            If IsNumeric(Text1(23).Text) Then MedEsp.C22 = CSng(Text1(23).Text)
                            If IsNumeric(Text1(24).Text) Then MedEsp.C23 = CSng(Text1(24).Text)
                            If IsNumeric(Text1(25).Text) Then MedEsp.C24 = CSng(Text1(25).Text)
                            If IsNumeric(Text1(26).Text) Then MedEsp.C25 = CSng(Text1(26).Text)
                            If IsNumeric(Text1(27).Text) Then MedEsp.C26 = CSng(Text1(27).Text)
                        Case "134"
                            If IsNumeric(Text1(16).Text) Then MedEsp.C11 = CSng(Text1(16).Text)
                            If IsNumeric(Text1(17).Text) Then MedEsp.C12 = CSng(Text1(17).Text)
                            If IsNumeric(Text1(18).Text) Then MedEsp.C13 = CSng(Text1(18).Text)
                            If IsNumeric(Text1(19).Text) Then MedEsp.C14 = CSng(Text1(19).Text)
                            If IsNumeric(Text1(20).Text) Then MedEsp.C15 = CSng(Text1(20).Text)
                            If IsNumeric(Text1(21).Text) Then MedEsp.C16 = CSng(Text1(21).Text)
                            If IsNumeric(Text1(22).Text) Then MedEsp.C21 = CSng(Text1(22).Text)
                            If IsNumeric(Text1(23).Text) Then MedEsp.C22 = CSng(Text1(23).Text)
                            If IsNumeric(Text1(24).Text) Then MedEsp.C23 = CSng(Text1(24).Text)
                            If IsNumeric(Text1(25).Text) Then MedEsp.C24 = CSng(Text1(25).Text)
                            If IsNumeric(Text1(26).Text) Then MedEsp.C25 = CSng(Text1(26).Text)
                            If IsNumeric(Text1(27).Text) Then MedEsp.C26 = CSng(Text1(27).Text)
' Corregido hasta aquí. Casos 12-13
                        Case "1367"
                            If IsNumeric(Text1(16).Text) Then MedEsp.T11 = CSng(Text1(16).Text)
                            If IsNumeric(Text1(17).Text) Then MedEsp.T12 = CSng(Text1(17).Text)
                            If IsNumeric(Text1(18).Text) Then MedEsp.T13 = CSng(Text1(18).Text)
                            If IsNumeric(Text1(19).Text) Then MedEsp.T14 = CSng(Text1(19).Text)
                            If IsNumeric(Text1(20).Text) Then MedEsp.C21 = CSng(Text1(20).Text)
                            If IsNumeric(Text1(21).Text) Then MedEsp.C22 = CSng(Text1(21).Text)
                            If IsNumeric(Text1(22).Text) Then MedEsp.C23 = CSng(Text1(22).Text)
                            If IsNumeric(Text1(23).Text) Then MedEsp.C24 = CSng(Text1(23).Text)
                        Case "14"
                            If IsNumeric(Text1(16).Text) Then MedEsp.C11 = CSng(Text1(16).Text)
                            If IsNumeric(Text1(17).Text) Then MedEsp.C12 = CSng(Text1(17).Text)
                            If IsNumeric(Text1(18).Text) Then MedEsp.C13 = CSng(Text1(18).Text)
                            If IsNumeric(Text1(19).Text) Then MedEsp.C14 = CSng(Text1(19).Text)
                            If IsNumeric(Text1(20).Text) Then MedEsp.C15 = CSng(Text1(20).Text)
                            If IsNumeric(Text1(21).Text) Then MedEsp.C16 = CSng(Text1(21).Text)
                            If IsNumeric(Text1(22).Text) Then MedEsp.C21 = CSng(Text1(22).Text)
                            If IsNumeric(Text1(23).Text) Then MedEsp.C22 = CSng(Text1(23).Text)
                            If IsNumeric(Text1(24).Text) Then MedEsp.C23 = CSng(Text1(24).Text)
                            If IsNumeric(Text1(25).Text) Then MedEsp.C24 = CSng(Text1(25).Text)
                            If IsNumeric(Text1(26).Text) Then MedEsp.C25 = CSng(Text1(26).Text)
                            If IsNumeric(Text1(27).Text) Then MedEsp.C26 = CSng(Text1(27).Text)
                        Case "15"
                            If IsNumeric(Text1(16).Text) Then MedEsp.C11 = CSng(Text1(16).Text)
                            If IsNumeric(Text1(17).Text) Then MedEsp.C12 = CSng(Text1(17).Text)
                            If IsNumeric(Text1(18).Text) Then MedEsp.C13 = CSng(Text1(18).Text)
                            If IsNumeric(Text1(19).Text) Then MedEsp.C14 = CSng(Text1(19).Text)
                            If IsNumeric(Text1(20).Text) Then MedEsp.C15 = CSng(Text1(20).Text)
                            If IsNumeric(Text1(21).Text) Then MedEsp.C16 = CSng(Text1(21).Text)
                            If IsNumeric(Text1(22).Text) Then MedEsp.C21 = CSng(Text1(22).Text)
                            If IsNumeric(Text1(23).Text) Then MedEsp.C22 = CSng(Text1(23).Text)
                            If IsNumeric(Text1(24).Text) Then MedEsp.C23 = CSng(Text1(24).Text)
                            If IsNumeric(Text1(25).Text) Then MedEsp.C24 = CSng(Text1(25).Text)
                            If IsNumeric(Text1(26).Text) Then MedEsp.C25 = CSng(Text1(26).Text)
                            If IsNumeric(Text1(27).Text) Then MedEsp.C26 = CSng(Text1(27).Text)
                        Case "16"
                            If IsNumeric(Text1(16).Text) Then MedEsp.T11 = CSng(Text1(16).Text)
                            If IsNumeric(Text1(17).Text) Then MedEsp.T12 = CSng(Text1(17).Text)
                            If IsNumeric(Text1(18).Text) Then MedEsp.T13 = CSng(Text1(18).Text)
                            If IsNumeric(Text1(19).Text) Then MedEsp.T14 = CSng(Text1(19).Text)
                            If IsNumeric(Text1(20).Text) Then MedEsp.T15 = CSng(Text1(20).Text)
                            If IsNumeric(Text1(21).Text) Then MedEsp.T16 = CSng(Text1(21).Text)
                            If IsNumeric(Text1(22).Text) Then MedEsp.T21 = CSng(Text1(22).Text)
                            If IsNumeric(Text1(23).Text) Then MedEsp.T22 = CSng(Text1(23).Text)
                            If IsNumeric(Text1(24).Text) Then MedEsp.T23 = CSng(Text1(24).Text)
                            If IsNumeric(Text1(25).Text) Then MedEsp.T24 = CSng(Text1(25).Text)
                            If IsNumeric(Text1(26).Text) Then MedEsp.T25 = CSng(Text1(26).Text)
                            If IsNumeric(Text1(27).Text) Then MedEsp.T26 = CSng(Text1(27).Text)
                        Case "18"
                            If IsNumeric(Text1(16).Text) Then MedEsp.P11 = CSng(Text1(16).Text)
                            If IsNumeric(Text1(17).Text) Then MedEsp.P12 = CSng(Text1(17).Text)
                            If IsNumeric(Text1(18).Text) Then MedEsp.P13 = CSng(Text1(18).Text)
                            If IsNumeric(Text1(19).Text) Then MedEsp.P14 = CSng(Text1(19).Text)
                            If IsNumeric(Text1(20).Text) Then MedEsp.P21 = CSng(Text1(20).Text)
                            If IsNumeric(Text1(21).Text) Then MedEsp.P22 = CSng(Text1(21).Text)
                            If IsNumeric(Text1(22).Text) Then MedEsp.P23 = CSng(Text1(22).Text)
                            If IsNumeric(Text1(23).Text) Then MedEsp.P24 = CSng(Text1(23).Text)
                    End Select
                ElseIf strCod = "IRAM 2526/97" Then
                    If IsNumeric(Text1(16).Text) Then MedEsp.C11 = CSng(Text1(16).Text)
                    If IsNumeric(Text1(17).Text) Then MedEsp.C12 = CSng(Text1(17).Text)
                    If IsNumeric(Text1(18).Text) Then MedEsp.C13 = CSng(Text1(18).Text)
                    If IsNumeric(Text1(19).Text) Then MedEsp.C14 = CSng(Text1(19).Text)
                    If IsNumeric(Text1(20).Text) Then MedEsp.C15 = CSng(Text1(20).Text)
                    If IsNumeric(Text1(21).Text) Then MedEsp.C16 = CSng(Text1(21).Text)
                    If IsNumeric(Text1(22).Text) Then MedEsp.C21 = CSng(Text1(22).Text)
                    If IsNumeric(Text1(23).Text) Then MedEsp.C22 = CSng(Text1(23).Text)
                    If IsNumeric(Text1(24).Text) Then MedEsp.C23 = CSng(Text1(24).Text)
                    If IsNumeric(Text1(25).Text) Then MedEsp.C24 = CSng(Text1(25).Text)
                    If IsNumeric(Text1(26).Text) Then MedEsp.C25 = CSng(Text1(26).Text)
                    If IsNumeric(Text1(27).Text) Then MedEsp.C26 = CSng(Text1(27).Text)
                End If
                MedEsp.Save Combo1(3).Text
            End If
        Case 1 ' Cancelar
            FormFill
        Case 2 ' Eliminar
            If Combo1(3).Text <> "" Then
                MedEsp.Delete Combo1(3).Text
            End If
    Case 3 ' Unload
            Unload Me
    End Select
    Exit Sub
ErrHandle:
    If Err.Number = 91 Then
        MsgBox "Debe seleccionar un registro", vbInformation + vbOKOnly
    Else
        Resume Next
    End If
End Sub

Private Sub Command2_Click(Index As Integer)
    Dim rst As Recordset
    Select Case Index
        Case 0
            Combo1(3).Text = MedEsp.GetNext & "/" & Mid(CStr(Year(Date)), 3, 2)
    End Select
End Sub

Private Sub Form_Load()
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = (frmInicio.ScaleHeight - Me.Height) / 2
    Dim rst As DAO.Recordset
    Set Empresa = New clsEmpresa
    Set Modelo = New clsModelo
    Set MedEsp = New clsMedEsp
    Set rst = Empresa.GetList
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(0).AddItem !Empresa
                .MoveNext
            Loop
        End If
    End With
    Set ActVer = New clsActVer
    Set rst = ActVer.GetList
    With rst
        If .RecordCount > 0 Then
            .MoveFirst
            Do Until .EOF
                If !ActaNro <> "" Then
                    Combo1(5).AddItem !ActaNro
                End If
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
    FillCombos
End Sub

Private Sub FormClear()
    Text1(0).Text = ""
    Text1(1).Text = ""
    Text1(2).Text = ""
    Text1(3).Text = ""
    Text1(4).Text = ""
    Text1(5).Text = ""
    Text1(6).Text = ""
    Text1(7).Text = ""
    Text1(8).Text = ""
    Text1(9).Text = ""
    Text1(10).Text = ""
    Text1(11).Text = ""
    Text1(12).Text = ""
    Text1(13).Text = ""
    Text1(14).Text = ""
    Text1(15).Text = ""
    Text1(16).Text = ""
    Text1(17).Text = ""
    Text1(18).Text = ""
    Text1(19).Text = ""
    Text1(20).Text = ""
    Text1(21).Text = ""
    Text1(22).Text = ""
    Text1(23).Text = ""
    Text1(24).Text = ""
    Text1(25).Text = ""
    Text1(26).Text = ""
    Text1(27).Text = ""
    Text1(28).Text = ""
    Text1(29).Text = ""
    Text1(30).Text = ""
    Text1(31).Text = ""
    Text1(32).Text = ""
    Text1(33).Text = ""
    Combo1(4).ListIndex = -1
    Combo1(5).ListIndex = -1
    Combo2(0).ListIndex = -1
    Combo2(1).ListIndex = -1
    DTPicker1.Value = Date
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim rst As DAO.Recordset
    Set MedEsp = New clsMedEsp
    Set rst = MedEsp.GetData(Combo1(3).Text)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            If IsDate(!Fecha) Then DTPicker1.Value = !Fecha Else DTPicker1.Value = Date
            For I = 0 To Combo1(4).ListCount - 1
                If Combo1(4).List(I) = !Esquema Then
                    Combo1(4).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(5).ListCount - 1
                If Combo1(5).List(I) = !NroAcVer Then
                    Combo1(5).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(0).ListCount - 1
                If Combo2(0).List(I) = !EqMedModr Then
                    Combo2(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(1).ListCount - 1
                If Combo2(1).List(I) = !EqMedNro Then
                    Combo2(1).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(2).ListCount - 1
                If Combo2(2).List(I) = !EqMedTrans Then
                    Combo2(2).ListIndex = I
                End If
            Next
            If !E11 <> 0 Then Text1(0).Text = Format(!E11, "0.00") Else Text1(0).Text = ""
            If !E12 <> 0 Then Text1(1).Text = Format(!E12, "0.00") Else Text1(1).Text = ""
            If !E13 <> 0 Then Text1(2).Text = Format(!E13, "0.00") Else Text1(2).Text = ""
            If !E14 <> 0 Then Text1(3).Text = Format(!E14, "0.00") Else Text1(3).Text = ""
            If !E21 <> 0 Then Text1(4).Text = Format(!E21, "0.00") Else Text1(4).Text = ""
            If !E22 <> 0 Then Text1(5).Text = Format(!E22, "0.00") Else Text1(5).Text = ""
            If !E23 <> 0 Then Text1(6).Text = Format(!E23, "0.00") Else Text1(6).Text = ""
            If !E24 <> 0 Then Text1(7).Text = Format(!E24, "0.00") Else Text1(7).Text = ""
            If !E31 <> 0 Then Text1(8).Text = Format(!E31, "0.00") Else Text1(8).Text = ""
            If !E32 <> 0 Then Text1(9).Text = Format(!E32, "0.00") Else Text1(9).Text = ""
            If !E33 <> 0 Then Text1(10).Text = Format(!E33, "0.00") Else Text1(10).Text = ""
            If !E34 <> 0 Then Text1(11).Text = Format(!E34, "0.00") Else Text1(11).Text = ""
            If !E41 <> 0 Then Text1(12).Text = Format(!E41, "0.00") Else Text1(12).Text = ""
            If !E42 <> 0 Then Text1(13).Text = Format(!E42, "0.00") Else Text1(13).Text = ""
            If !E43 <> 0 Then Text1(14).Text = Format(!E43, "0.00") Else Text1(14).Text = ""
            If !E44 <> 0 Then Text1(15).Text = Format(!E44, "0.00") Else Text1(15).Text = ""
            If !E19 <> 0 Then Text1(28).Text = Format(!E19, "0.00") Else Text1(28).Text = ""
            If !E110 <> 0 Then Text1(29).Text = Format(!E110, "0.00") Else Text1(29).Text = ""
            If !E111 <> 0 Then Text1(30).Text = Format(!E111, "0.00") Else Text1(30).Text = ""
            If !E29 <> 0 Then Text1(31).Text = Format(!E29, "0.00") Else Text1(31).Text = ""
            If !E210 <> 0 Then Text1(32).Text = Format(!E210, "0.00") Else Text1(32).Text = ""
            If !E211 <> 0 Then Text1(33).Text = Format(!E211, "0.00") Else Text1(33).Text = ""
            If strCod = "ASME VIII-DIV.1" Then
                Select Case strConfig
                    Case "12", "13", "14", "15", "134"
                        If !C11 <> 0 Then Text1(16).Text = Format(!C11, "0.00") Else Text1(16).Text = ""
                        If !C12 <> 0 Then Text1(17).Text = Format(!C12, "0.00") Else Text1(17).Text = ""
                        If !C13 <> 0 Then Text1(18).Text = Format(!C13, "0.00") Else Text1(18).Text = ""
                        If !C14 <> 0 Then Text1(19).Text = Format(!C14, "0.00") Else Text1(19).Text = ""
                        If !C15 <> 0 Then Text1(20).Text = Format(!C15, "0.00") Else Text1(20).Text = ""
                        If !C16 <> 0 Then Text1(21).Text = Format(!C16, "0.00") Else Text1(21).Text = ""
                        If !C21 <> 0 Then Text1(22).Text = Format(!C21, "0.00") Else Text1(22).Text = ""
                        If !C22 <> 0 Then Text1(23).Text = Format(!C22, "0.00") Else Text1(23).Text = ""
                        If !C23 <> 0 Then Text1(24).Text = Format(!C23, "0.00") Else Text1(24).Text = ""
                        If !C24 <> 0 Then Text1(25).Text = Format(!C24, "0.00") Else Text1(25).Text = ""
                        If !C25 <> 0 Then Text1(26).Text = Format(!C25, "0.00") Else Text1(26).Text = ""
                        If !C26 <> 0 Then Text1(27).Text = Format(!C26, "0.00") Else Text1(27).Text = ""
' Corregido hasta aquí.
                    Case "1367"
                        If !T11 <> 0 Then Text1(16).Text = Format(!T11, "0.00") Else Text1(16).Text = ""
                        If !T12 <> 0 Then Text1(17).Text = Format(!T12, "0.00") Else Text1(17).Text = ""
                        If !T13 <> 0 Then Text1(18).Text = Format(!T13, "0.00") Else Text1(18).Text = ""
                        If !T14 <> 0 Then Text1(19).Text = Format(!T14, "0.00") Else Text1(19).Text = ""
                        If !C21 <> 0 Then Text1(20).Text = Format(!C21, "0.00") Else Text1(20).Text = ""
                        If !C22 <> 0 Then Text1(21).Text = Format(!C22, "0.00") Else Text1(21).Text = ""
                        If !C23 <> 0 Then Text1(22).Text = Format(!C23, "0.00") Else Text1(22).Text = ""
                        If !C24 <> 0 Then Text1(23).Text = Format(!C24, "0.00") Else Text1(23).Text = ""
                    Case "16"
                        If !T11 <> 0 Then Text1(16).Text = Format(!T11, "0.00") Else Text1(16).Text = ""
                        If !T12 <> 0 Then Text1(17).Text = Format(!T12, "0.00") Else Text1(17).Text = ""
                        If !T13 <> 0 Then Text1(18).Text = Format(!T13, "0.00") Else Text1(18).Text = ""
                        If !T14 <> 0 Then Text1(19).Text = Format(!T14, "0.00") Else Text1(19).Text = ""
                        If !T15 <> 0 Then Text1(20).Text = Format(!T15, "0.00") Else Text1(20).Text = ""
                        If !T16 <> 0 Then Text1(21).Text = Format(!T16, "0.00") Else Text1(21).Text = ""
                        If !T21 <> 0 Then Text1(22).Text = Format(!T21, "0.00") Else Text1(22).Text = ""
                        If !T22 <> 0 Then Text1(23).Text = Format(!T22, "0.00") Else Text1(23).Text = ""
                        If !T23 <> 0 Then Text1(24).Text = Format(!T23, "0.00") Else Text1(24).Text = ""
                        If !T24 <> 0 Then Text1(25).Text = Format(!T24, "0.00") Else Text1(25).Text = ""
                        If !T25 <> 0 Then Text1(26).Text = Format(!T25, "0.00") Else Text1(26).Text = ""
                        If !T26 <> 0 Then Text1(27).Text = Format(!T26, "0.00") Else Text1(27).Text = ""
                    Case "18"
                        If !P11 <> 0 Then Text1(16).Text = Format(!P11, "0.00") Else Text1(16).Text = ""
                        If !P12 <> 0 Then Text1(17).Text = Format(!P12, "0.00") Else Text1(17).Text = ""
                        If !P13 <> 0 Then Text1(18).Text = Format(!P13, "0.00") Else Text1(18).Text = ""
                        If !P14 <> 0 Then Text1(19).Text = Format(!P14, "0.00") Else Text1(19).Text = ""
                        If !P21 <> 0 Then Text1(20).Text = Format(!P21, "0.00") Else Text1(20).Text = ""
                        If !P22 <> 0 Then Text1(21).Text = Format(!P22, "0.00") Else Text1(21).Text = ""
                        If !P23 <> 0 Then Text1(22).Text = Format(!P23, "0.00") Else Text1(22).Text = ""
                        If !P24 <> 0 Then Text1(23).Text = Format(!P24, "0.00") Else Text1(23).Text = ""
                End Select
            ElseIf strCod = "IRAM 2526/97" Then
                If !C11 <> 0 Then Text1(16).Text = Format(!C11, "0.00") Else Text1(16).Text = ""
                If !C12 <> 0 Then Text1(17).Text = Format(!C12, "0.00") Else Text1(17).Text = ""
                If !C13 <> 0 Then Text1(18).Text = Format(!C13, "0.00") Else Text1(18).Text = ""
                If !C14 <> 0 Then Text1(19).Text = Format(!C14, "0.00") Else Text1(19).Text = ""
                If !C15 <> 0 Then Text1(20).Text = Format(!C15, "0.00") Else Text1(20).Text = ""
                If !C16 <> 0 Then Text1(21).Text = Format(!C16, "0.00") Else Text1(21).Text = ""
                If !C21 <> 0 Then Text1(22).Text = Format(!C21, "0.00") Else Text1(22).Text = ""
                If !C22 <> 0 Then Text1(23).Text = Format(!C22, "0.00") Else Text1(23).Text = ""
                If !C23 <> 0 Then Text1(24).Text = Format(!C23, "0.00") Else Text1(24).Text = ""
                If !C24 <> 0 Then Text1(25).Text = Format(!C24, "0.00") Else Text1(25).Text = ""
                If !C25 <> 0 Then Text1(26).Text = Format(!C25, "0.00") Else Text1(26).Text = ""
                If !C26 <> 0 Then Text1(27).Text = Format(!C26, "0.00") Else Text1(27).Text = ""
            End If
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    With Text1(Index)
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub FillCombos()
    Dim rst As DAO.Recordset
    Set rst = MedEsp.GetListEqu
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(0).AddItem !EqMedModr & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = MedEsp.GetListNoM
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(1).AddItem !EqMedNro & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = MedEsp.GetListEsq
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(4).AddItem !Esquema & ""
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub
