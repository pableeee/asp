VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmValSegDes 
   Caption         =   "Capacidad de Descarga de Válvulas de Seguridad"
   ClientHeight    =   7050
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9495
   Icon            =   "frmValSegDes.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7050
   ScaleWidth      =   9495
   Begin VB.Frame Frame3 
      Caption         =   "Orificio"
      Height          =   2175
      Left            =   7080
      TabIndex        =   43
      Top             =   1440
      Width           =   2295
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   9
         ItemData        =   "frmValSegDes.frx":0442
         Left            =   960
         List            =   "frmValSegDes.frx":0444
         Sorted          =   -1  'True
         TabIndex        =   51
         Top             =   600
         Width           =   1215
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   10
         ItemData        =   "frmValSegDes.frx":0446
         Left            =   960
         List            =   "frmValSegDes.frx":0448
         Sorted          =   -1  'True
         TabIndex        =   46
         Top             =   960
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFC0&
         Height          =   315
         Index           =   0
         Left            =   960
         TabIndex        =   45
         Top             =   1320
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFC0&
         Height          =   315
         Index           =   1
         Left            =   960
         TabIndex        =   44
         Top             =   1680
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Norma:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   50
         Top             =   600
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Orificio:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   49
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Diam.:"
         Height          =   255
         Index           =   7
         Left            =   240
         TabIndex        =   48
         Top             =   1320
         Width           =   615
      End
      Begin VB.Label Label1 
         Caption         =   "Area:"
         Height          =   255
         Index           =   8
         Left            =   240
         TabIndex        =   47
         Top             =   1680
         Width           =   735
      End
   End
   Begin VB.Frame Frame4 
      Height          =   2295
      Left            =   240
      TabIndex        =   27
      Top             =   4080
      Width           =   9015
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   5
         Left            =   3000
         TabIndex        =   56
         Top             =   1800
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   2
         Left            =   3000
         TabIndex        =   41
         Top             =   720
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   4
         Left            =   3000
         TabIndex        =   31
         Top             =   1440
         Width           =   1215
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   3
         Left            =   3000
         TabIndex        =   30
         Top             =   1080
         Width           =   1215
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Calcular"
         Height          =   375
         Left            =   7200
         TabIndex        =   29
         Top             =   1800
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   13
         ItemData        =   "frmValSegDes.frx":044A
         Left            =   960
         List            =   "frmValSegDes.frx":044C
         TabIndex        =   28
         Top             =   360
         Width           =   3255
      End
      Begin VB.Label Label1 
         Caption         =   "Contrapresión Descarga [Kg/cm²]:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   57
         Top             =   1440
         Width           =   2535
      End
      Begin VB.Label Label1 
         Caption         =   "Coef.Desc.[Kd]:"
         Height          =   255
         Index           =   11
         Left            =   240
         TabIndex        =   42
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   2
         Left            =   7680
         TabIndex        =   40
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   1
         Left            =   7680
         TabIndex        =   39
         Top             =   840
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Caudal Másico[Kg/h]:"
         Height          =   255
         Index           =   15
         Left            =   5280
         TabIndex        =   38
         Top             =   1200
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Caudal Volum.[Sm³/h]:"
         Height          =   255
         Index           =   14
         Left            =   5280
         TabIndex        =   37
         Top             =   840
         Width           =   1815
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFC0C0&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   0
         Left            =   7680
         TabIndex        =   36
         Top             =   480
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Presión Abs.Desc.[Kg/cm²]:"
         Height          =   255
         Index           =   13
         Left            =   5280
         TabIndex        =   35
         Top             =   480
         Width           =   2295
      End
      Begin VB.Label Label1 
         Caption         =   "Temperatura Descarga [ºC]:"
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   34
         Top             =   1800
         Width           =   2655
      End
      Begin VB.Label Label1 
         Caption         =   "Presión Calibración [Kg/cm²]:"
         Height          =   255
         Index           =   10
         Left            =   240
         TabIndex        =   33
         Top             =   1080
         Width           =   2415
      End
      Begin VB.Label Label1 
         Caption         =   "Fluido:"
         Height          =   255
         Index           =   9
         Left            =   240
         TabIndex        =   32
         Top             =   360
         Width           =   735
      End
   End
   Begin MSComctlLib.TabStrip TabStrip1 
      Height          =   2775
      Left            =   120
      TabIndex        =   26
      Top             =   3720
      Width           =   9255
      _ExtentX        =   16325
      _ExtentY        =   4895
      TabWidthStyle   =   2
      TabFixedWidth   =   3528
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Gases y Vapores"
            Object.ToolTipText     =   "Excepto Vapor de Agua"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Líquidos"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Vapor de Agua"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      Caption         =   "Vinculación del Recipiente con la Válvula"
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   21
      Top             =   120
      Width           =   9255
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   3
         Left            =   7320
         TabIndex        =   55
         Top             =   720
         Width           =   1815
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   2
         Left            =   7320
         TabIndex        =   54
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   1
         Left            =   960
         TabIndex        =   53
         Top             =   720
         Width           =   5295
      End
      Begin VB.Label Label3 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   0
         Left            =   960
         TabIndex        =   52
         Top             =   360
         Width           =   5295
      End
      Begin VB.Label Label1 
         Caption         =   "Tag:"
         Height          =   255
         Index           =   16
         Left            =   6480
         TabIndex        =   25
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Id.Interno:"
         Height          =   255
         Index           =   20
         Left            =   6480
         TabIndex        =   24
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   19
         Left            =   240
         TabIndex        =   23
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   17
         Left            =   240
         TabIndex        =   22
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Conexiones"
      Height          =   2175
      Index           =   1
      Left            =   3960
      TabIndex        =   11
      Top             =   1440
      Width           =   3015
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   8
         ItemData        =   "frmValSegDes.frx":044E
         Left            =   960
         List            =   "frmValSegDes.frx":0450
         TabIndex        =   20
         Top             =   1680
         Width           =   1095
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   7
         ItemData        =   "frmValSegDes.frx":0452
         Left            =   960
         List            =   "frmValSegDes.frx":0454
         TabIndex        =   19
         Top             =   1320
         Width           =   1095
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   6
         ItemData        =   "frmValSegDes.frx":0456
         Left            =   960
         List            =   "frmValSegDes.frx":047E
         TabIndex        =   17
         Top             =   960
         Width           =   1095
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   5
         ItemData        =   "frmValSegDes.frx":04C6
         Left            =   960
         List            =   "frmValSegDes.frx":04EE
         TabIndex        =   16
         Top             =   600
         Width           =   1095
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   4
         ItemData        =   "frmValSegDes.frx":0536
         Left            =   960
         List            =   "frmValSegDes.frx":0540
         TabIndex        =   15
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label1 
         Caption         =   "Serie:"
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   18
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Diámtros"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   14
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "x"
         Height          =   255
         Index           =   4
         Left            =   1920
         TabIndex        =   13
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   12
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Marca Modelo y Tipo de la Válvula"
      Height          =   2175
      Index           =   4
      Left            =   120
      TabIndex        =   7
      Top             =   1440
      Width           =   3735
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmValSegDes.frx":0558
         Left            =   960
         List            =   "frmValSegDes.frx":055A
         Sorted          =   -1  'True
         TabIndex        =   2
         Top             =   1320
         Width           =   2655
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmValSegDes.frx":055C
         Left            =   960
         List            =   "frmValSegDes.frx":055E
         Sorted          =   -1  'True
         TabIndex        =   0
         Top             =   600
         Width           =   2655
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmValSegDes.frx":0560
         Left            =   960
         List            =   "frmValSegDes.frx":0562
         TabIndex        =   1
         Top             =   960
         Width           =   2655
      End
      Begin VB.Label Label1 
         Caption         =   "Marca:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   10
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   22
         Left            =   240
         TabIndex        =   9
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   255
         Index           =   18
         Left            =   240
         TabIndex        =   8
         Top             =   1320
         Width           =   855
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   3
      Left            =   7080
      TabIndex        =   6
      Top             =   6600
      Width           =   2295
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   4560
      TabIndex        =   5
      Top             =   6600
      Width           =   2415
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2160
      TabIndex        =   4
      Top             =   6600
      Width           =   2295
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   6600
      Width           =   1935
   End
End
Attribute VB_Name = "frmValSegDes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim strActa As String
Dim strNom As String
Dim strMod As String
Dim strID As String
Dim strTag As String
Dim lngC As Long
Dim sngSGG As Single
Dim sngZ As Single
Dim sngM As Single
Dim sngV As Single
Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private ValSeg As clsValSeg
Private Fluido As clsFluido

Private Sub Combo1_Change(Index As Integer)
    If Index = 9 Then
        LoadCombo10
    End If
End Sub

Private Sub Combo1_Click(Index As Integer)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Dim sngOrf As Single
    Select Case Index
        Case 0 ' Con la seleccion de la Marca se buscan los modelos
            Combo1(1).Clear
            Combo1(2).Clear
            FormClear
            Set rst = ValSeg.GetListMod(Combo1(0).Text)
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
        Case 1 ' Con la seleccion del Modelo se buscan los tipos
            Combo1(2).Clear
            FormClear
            Set rst = ValSeg.GetListTip(Combo1(0).Text, Combo1(1).Text)
            Debug.Print rst.RecordCount
            With rst
                If .EOF And .BOF Then
                Else
                    Do Until .EOF
                        Combo1(2).AddItem !Tipo
                        .MoveNext
                    Loop
                End If
            End With
            rst.Close
            Set rst = Nothing
        Case 2
            
        Case 3
            FormFill
        Case 4
            LoadCombo78
        Case 9
            Set rst = ValSeg.GetListOrf(Combo1(9).Text)
            Debug.Print rst.RecordCount
            With rst
                If .EOF And .BOF Then
                Else
                    Do Until .EOF
                        Combo1(10).AddItem !Orificio
                        .MoveNext
                    Loop
                End If
            End With
        Case 10
            Set rst = ValSeg.GetDataOrf(Combo1(9).Text, Combo1(10).Text)
            sngOrf = rst!DiaOrf
            Text1(0).Text = Format(sngOrf, "0.00")
            Text1(1).Text = Format(3.1416 / 4 * sngOrf ^ 2, "0.000")
            Text1(2).Text = Format(rst!Kd, "0.000")
        Case 13
            Set Fluido = New clsFluido
            Set rst = Fluido.GetData(Combo1(13).Text)
            With rst
                If Not .EOF And Not .BOF Then
                    lngC = ValSeg.CoefC(!k)
                    sngZ = !Z
                    sngSGG = !SGG
                    sngM = !m
                End If
                
            End With
    End Select
End Sub

Private Sub Command1_Click(Index As Integer)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Dim wdApp As Object
    Dim sngMin As Single
    sngMin = 100
    Select Case Index
        Case 0 ' Grabar
            If Label3(0).Caption <> "" And Label3(1).Caption <> "" And Label3(2).Caption <> "" And Label3(3).Caption <> "" Then
                ValSeg.Usuario = Label3(0).Caption & ""
                ValSeg.ModApa = Label3(1).Caption & ""
                ValSeg.IDApa = Label3(2).Caption & ""
                ValSeg.Tag = Label3(3).Caption & ""
                ValSeg.Marca = Combo1(0).Text & ""
                ValSeg.Modelo = Combo1(1).Text & ""
                ValSeg.Tipo = Combo1(2).Text & ""
                ValSeg.Conex = Combo1(4).Text & ""
                ValSeg.DiaEnt = Combo1(5).Text & ""
                ValSeg.DiaSal = Combo1(6).Text & ""
                ValSeg.SerEnt = Combo1(7).Text & ""
                ValSeg.SerSal = Combo1(8).Text & ""
                ValSeg.NormaOrf = Combo1(9).Text & ""
                ValSeg.Orificio = Combo1(10).Text & ""
                ValSeg.DiaOrf = CSng(Text1(0).Text)
                ValSeg.Area = CSng(Text1(1).Text)
                ValSeg.Fluido = Combo1(13).Text & ""
                ValSeg.Kd = CSng(Text1(2).Text)
                ValSeg.m = sngM
                ValSeg.SGG = sngSGG
                ValSeg.Z = sngZ
                ValSeg.C = lngC
                ValSeg.P = CSng(Text1(3).Text)
                ValSeg.Pc = CSng(Text1(4).Text)
                ValSeg.T = CLng(Text1(5).Text) + 273
                ValSeg.P1 = CSng(Label2(0).Caption)
                ValSeg.V = CSng(Label2(1).Caption)
                ValSeg.W = CSng(Label2(1).Caption) * 1.292 'Densidad del aire a 0ºC (Nm³/h)
                ValSeg.SaveDes strActa
            End If
        Case 3
            Unload Me
    End Select
End Sub

Private Sub Command2_Click()
    Dim sngP As Single
    Dim sngP1 As Single
    Dim sngk As Single
    Dim sngA As Single
    Dim lngT As Long
    sngP = CSng(Text1(3).Text)
    sngP1 = 1.1 * sngP + 1.033
    sngk = CSng(Text1(2).Text)
    sngA = CSng(Text1(1).Text)
    lngT = CLng(Text1(5).Text) + 273
    Label2(0).Caption = sngP1
    sngV = ValSeg.CaudalV(lngC, sngk, sngP1, sngA, sngM, lngT, sngZ)
    Label2(1).Caption = Format(sngV, "0.0")
    Label2(2).Caption = Format(sngV * 1.292, "0.0")
End Sub

Private Sub Form_Load()
    Dim sngP As Single
    Me.Height = 7560
    Me.Width = 9615
    Me.Left = frmValSegCal.Left + 500
    Me.Top = frmValSegCal.Top + 500
    strNom = frmValSegCal.Combo1(0).Text
    strMod = frmValSegCal.Combo1(1).Text
    strID = frmValSegCal.Combo1(2).Text
    strTag = frmValSegCal.Combo1(3).Text
    strActa = frmValSegCal.Combo1(4).Text
    sngP = CSng(frmValSegCal.Text1.Text)
    Label3(0).Caption = strNom
    Label3(1).Caption = strMod
    Label3(2).Caption = strID
    Label3(3).Caption = strTag
    Text1(3).Text = sngP
    Dim rst As DAO.Recordset
    Set ValSeg = New clsValSeg
    Set rst = ValSeg.GetList
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(0).AddItem !Marca
                .MoveNext
            Loop
        End If
    End With
    Set rst = ValSeg.GetListNorOrf
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(9).AddItem !Norma
                .MoveNext
            Loop
        End If
    End With
    Set Fluido = New clsFluido
    Set rst = Fluido.GetList
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(13).AddItem !Nombre
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
    FormFill
End Sub

Private Sub FormClear()
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim rst As DAO.Recordset
    Set rst = ValSeg.GetDataDesAc(strActa)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            For I = 0 To Combo1(0).ListCount - 1
                If Combo1(0).List(I) = !Marca Then
                    Combo1(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(1).ListCount - 1
                If Combo1(1).List(I) = !Modelo Then
                    Combo1(1).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(2).ListCount - 1
                If Combo1(2).List(I) = !Tipo Then
                    Combo1(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(4).ListCount - 1
                If Combo1(4).List(I) = !Conex Then
                    Combo1(4).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(5).ListCount - 1
                If Combo1(5).List(I) = !DiaEnt Then
                    Combo1(5).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(6).ListCount - 1
                If Combo1(6).List(I) = !DiaSal Then
                    Combo1(6).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(7).ListCount - 1
                If Combo1(7).List(I) = !SerEnt Then
                    Combo1(7).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(8).ListCount - 1
                If Combo1(8).List(I) = !SerSal Then
                    Combo1(8).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(9).ListCount - 1
                If Combo1(9).List(I) = !NormaOrf Then
                    Combo1(9).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(10).ListCount - 1
                If Combo1(10).List(I) = !Orificio Then
                    Combo1(10).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(13).ListCount - 1
                If Combo1(13).List(I) = !Fluido Then
                    Combo1(13).ListIndex = I
                End If
            Next
        End If
        Text1(2).Text = Format(!Kd, "0.000")
        Text1(3).Text = Format(!P, "0.0")
        Text1(4).Text = Format(!Pc, "0.0")
        Text1(5).Text = Format(!T - 273, "0")
        Label2(0).Caption = Format(!P1, "0.0")
        Label2(1).Caption = Format(!V, "0.0")
        Label2(2).Caption = Format(!W, "0.0")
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

Private Sub LoadCombo10()
    Combo1(10).Clear
    Combo1(10).AddItem "D"
    Combo1(10).AddItem "E"
    Combo1(10).AddItem "F"
    Combo1(10).AddItem "G"
    Combo1(10).AddItem "H"
    Combo1(10).AddItem "J"
    Combo1(10).AddItem "K"
    Combo1(10).AddItem "L"
    Combo1(10).AddItem "M"
    Combo1(10).AddItem "N"
    Combo1(10).AddItem "P"
    Combo1(10).AddItem "Q"
    Combo1(10).AddItem "R"
    Combo1(10).AddItem "T"
End Sub

Private Sub LoadCombo78()
    Combo1(7).Clear
    Combo1(8).Clear
    If Combo1(4).Text = "ROSCADAS" Then
        Combo1(7).AddItem "NPT-M"
        Combo1(7).AddItem "NPT-H"
        Combo1(7).AddItem "BSP-M"
        Combo1(7).AddItem "BSP-H"
        Combo1(8).AddItem "NPT-M"
        Combo1(8).AddItem "NPT-H"
        Combo1(8).AddItem "BSP-M"
        Combo1(8).AddItem "BSP-H"
    ElseIf Combo1(4).Text = "BRIDADAS" Then
        Combo1(7).AddItem "S-150"
        Combo1(7).AddItem "S-300"
        Combo1(7).AddItem "S-400"
        Combo1(7).AddItem "S-600"
        Combo1(8).AddItem "S-150"
        Combo1(8).AddItem "S-300"
        Combo1(8).AddItem "S-400"
        Combo1(8).AddItem "S-600"
    End If
End Sub

