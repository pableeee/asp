VERSION 5.00
Begin VB.Form frmAparato 
   Caption         =   "Equipamiento de Aparatos a Presión"
   ClientHeight    =   8370
   ClientLeft      =   255
   ClientTop       =   600
   ClientWidth     =   11145
   Icon            =   "frmAparato.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8370
   ScaleWidth      =   11145
   Begin VB.Frame Frame11 
      Caption         =   "Descripcion"
      Height          =   855
      Left            =   120
      TabIndex        =   72
      Top             =   1320
      Width           =   10935
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   240
         TabIndex        =   73
         Text            =   "Text1"
         Top             =   240
         Width           =   10575
      End
   End
   Begin VB.Frame Frame10 
      Caption         =   "Aislación"
      Height          =   1095
      Left            =   120
      TabIndex        =   67
      Top             =   7200
      Width           =   5415
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   27
         ItemData        =   "frmAparato.frx":0442
         Left            =   1800
         List            =   "frmAparato.frx":0444
         TabIndex        =   69
         Top             =   240
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   28
         ItemData        =   "frmAparato.frx":0446
         Left            =   1800
         List            =   "frmAparato.frx":0448
         TabIndex        =   68
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo Aislación:"
         Height          =   315
         Index           =   8
         Left            =   480
         TabIndex        =   71
         Top             =   270
         Width           =   1950
      End
      Begin VB.Label Label1 
         Caption         =   "Material:"
         Height          =   315
         Index           =   30
         Left            =   480
         TabIndex        =   70
         Top             =   630
         Width           =   1950
      End
   End
   Begin VB.Frame Frame9 
      Caption         =   "Manómetros"
      Height          =   1095
      Left            =   120
      TabIndex        =   62
      Top             =   6000
      Width           =   5415
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   14
         ItemData        =   "frmAparato.frx":044A
         Left            =   1800
         List            =   "frmAparato.frx":044C
         TabIndex        =   64
         Top             =   240
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   15
         ItemData        =   "frmAparato.frx":044E
         Left            =   1800
         List            =   "frmAparato.frx":0450
         TabIndex        =   63
         Top             =   600
         Width           =   2295
      End
      Begin VB.Label Label1 
         Caption         =   "Diámetro"
         Height          =   315
         Index           =   20
         Left            =   600
         TabIndex        =   66
         Top             =   285
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Rango:"
         Height          =   315
         Index           =   35
         Left            =   600
         TabIndex        =   65
         Top             =   645
         Width           =   1935
      End
   End
   Begin VB.Frame Frame8 
      Caption         =   "Presostatos"
      Height          =   1455
      Left            =   5640
      TabIndex        =   47
      Top             =   4800
      Width           =   5415
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   21
         ItemData        =   "frmAparato.frx":0452
         Left            =   2400
         List            =   "frmAparato.frx":0454
         TabIndex        =   50
         Top             =   240
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   22
         ItemData        =   "frmAparato.frx":0456
         Left            =   2400
         List            =   "frmAparato.frx":0458
         TabIndex        =   49
         Top             =   600
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   23
         ItemData        =   "frmAparato.frx":045A
         Left            =   2400
         List            =   "frmAparato.frx":045C
         TabIndex        =   48
         Top             =   960
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   25
         Left            =   1080
         TabIndex        =   53
         Top             =   270
         Width           =   1950
      End
      Begin VB.Label Label1 
         Caption         =   "Calibración:"
         Height          =   315
         Index           =   27
         Left            =   1080
         TabIndex        =   52
         Top             =   630
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Cantidad:"
         Height          =   315
         Index           =   37
         Left            =   1080
         TabIndex        =   51
         Top             =   990
         Width           =   1695
      End
   End
   Begin VB.Frame Frame6 
      Caption         =   "Conexiones"
      Height          =   1095
      Left            =   120
      TabIndex        =   46
      Top             =   4800
      Width           =   5415
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   10
         ItemData        =   "frmAparato.frx":045E
         Left            =   840
         List            =   "frmAparato.frx":0460
         TabIndex        =   57
         Top             =   240
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   11
         ItemData        =   "frmAparato.frx":0462
         Left            =   840
         List            =   "frmAparato.frx":0464
         TabIndex        =   56
         Top             =   600
         Width           =   2415
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   12
         ItemData        =   "frmAparato.frx":0466
         Left            =   3600
         List            =   "frmAparato.frx":0468
         TabIndex        =   55
         Top             =   240
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   13
         ItemData        =   "frmAparato.frx":046A
         Left            =   3600
         List            =   "frmAparato.frx":046C
         TabIndex        =   54
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   17
         Left            =   120
         TabIndex        =   61
         Top             =   240
         Width           =   1965
      End
      Begin VB.Label Label1 
         Caption         =   "Serie:"
         Height          =   315
         Index           =   18
         Left            =   120
         TabIndex        =   60
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Material:"
         Height          =   315
         Index           =   19
         Left            =   2760
         TabIndex        =   59
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Medidas:"
         Height          =   315
         Index           =   4
         Left            =   3240
         TabIndex        =   58
         Top             =   720
         Width           =   1695
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "Niveles"
      Height          =   1095
      Left            =   5640
      TabIndex        =   41
      Top             =   3720
      Width           =   5415
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   19
         ItemData        =   "frmAparato.frx":046E
         Left            =   2400
         List            =   "frmAparato.frx":0470
         TabIndex        =   43
         Top             =   240
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   20
         ItemData        =   "frmAparato.frx":0472
         Left            =   2400
         List            =   "frmAparato.frx":0474
         TabIndex        =   42
         Top             =   600
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Cantidad:"
         Height          =   315
         Index           =   24
         Left            =   1080
         TabIndex        =   45
         Top             =   240
         Width           =   2025
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   26
         Left            =   1080
         TabIndex        =   44
         Top             =   600
         Width           =   1695
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Juntas"
      Height          =   1095
      Left            =   120
      TabIndex        =   36
      Top             =   3600
      Width           =   5415
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   8
         ItemData        =   "frmAparato.frx":0476
         Left            =   1455
         List            =   "frmAparato.frx":0478
         TabIndex        =   38
         Top             =   240
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   9
         ItemData        =   "frmAparato.frx":047A
         Left            =   1440
         List            =   "frmAparato.frx":047C
         TabIndex        =   37
         Top             =   600
         Width           =   3855
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   13
         Left            =   480
         TabIndex        =   40
         Top             =   240
         Width           =   1980
      End
      Begin VB.Label Label1 
         Caption         =   "Material:"
         Height          =   315
         Index           =   39
         Left            =   480
         TabIndex        =   39
         Top             =   600
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Termómetros"
      Height          =   1335
      Index           =   1
      Left            =   5640
      TabIndex        =   23
      Top             =   2280
      Width           =   5415
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   16
         ItemData        =   "frmAparato.frx":047E
         Left            =   2400
         List            =   "frmAparato.frx":0480
         TabIndex        =   32
         Top             =   240
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   17
         ItemData        =   "frmAparato.frx":0482
         Left            =   2400
         List            =   "frmAparato.frx":0484
         TabIndex        =   31
         Top             =   600
         Width           =   1680
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   18
         ItemData        =   "frmAparato.frx":0486
         Left            =   2400
         List            =   "frmAparato.frx":0488
         TabIndex        =   30
         Top             =   960
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Diámetro"
         Height          =   315
         Index           =   22
         Left            =   1200
         TabIndex        =   35
         Top             =   270
         Width           =   1995
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   23
         Left            =   1200
         TabIndex        =   34
         Top             =   660
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Rango:"
         Height          =   315
         Index           =   38
         Left            =   1200
         TabIndex        =   33
         Top             =   1005
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Bocas de Acceso"
      Height          =   1095
      Index           =   0
      Left            =   120
      TabIndex        =   22
      Top             =   2280
      Width           =   5415
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   5
         ItemData        =   "frmAparato.frx":048A
         Left            =   1455
         List            =   "frmAparato.frx":048C
         TabIndex        =   26
         Top             =   240
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   6
         ItemData        =   "frmAparato.frx":048E
         Left            =   1440
         List            =   "frmAparato.frx":0490
         TabIndex        =   25
         Top             =   600
         Width           =   3855
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   7
         ItemData        =   "frmAparato.frx":0492
         Left            =   3720
         List            =   "frmAparato.frx":0494
         TabIndex        =   24
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Cantidad:"
         Height          =   315
         Index           =   1
         Left            =   360
         TabIndex        =   29
         Top             =   285
         Width           =   1395
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   10
         Left            =   360
         TabIndex        =   28
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Dimensiones:"
         Height          =   315
         Index           =   12
         Left            =   3120
         TabIndex        =   27
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   372
      Index           =   2
      Left            =   9360
      TabIndex        =   12
      Top             =   7920
      Width           =   1692
   End
   Begin VB.Frame Frame7 
      Caption         =   "Purgas"
      Height          =   1455
      Left            =   5640
      TabIndex        =   9
      Top             =   6360
      Width           =   5415
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   26
         ItemData        =   "frmAparato.frx":0496
         Left            =   2280
         List            =   "frmAparato.frx":0498
         TabIndex        =   21
         Top             =   960
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   25
         ItemData        =   "frmAparato.frx":049A
         Left            =   2280
         List            =   "frmAparato.frx":049C
         TabIndex        =   20
         Top             =   600
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   24
         ItemData        =   "frmAparato.frx":049E
         Left            =   2280
         List            =   "frmAparato.frx":04A0
         TabIndex        =   19
         Top             =   240
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   7
         Left            =   960
         TabIndex        =   16
         Top             =   255
         Width           =   1950
      End
      Begin VB.Label Label1 
         Caption         =   "Diámetro:"
         Height          =   315
         Index           =   34
         Left            =   960
         TabIndex        =   11
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Cantidad:"
         Height          =   315
         Index           =   33
         Left            =   960
         TabIndex        =   10
         Top             =   615
         Width           =   1695
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Listado"
      Height          =   372
      Index           =   1
      Left            =   7560
      TabIndex        =   3
      Top             =   7920
      Width           =   1692
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   372
      Index           =   0
      Left            =   5640
      TabIndex        =   2
      Top             =   7920
      Width           =   1815
   End
   Begin VB.Frame Frame2 
      Caption         =   "Identificación del Aparato"
      Height          =   1095
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   6015
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmAparato.frx":04A2
         Left            =   720
         List            =   "frmAparato.frx":04A4
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   600
         Width           =   5175
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmAparato.frx":04A6
         Left            =   720
         List            =   "frmAparato.frx":04A8
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   240
         Width           =   5175
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   315
         Index           =   32
         Left            =   120
         TabIndex        =   8
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   315
         Index           =   2
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Varios"
      Height          =   1095
      Left            =   6240
      TabIndex        =   4
      Top             =   120
      Width           =   4815
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmAparato.frx":04AA
         Left            =   960
         List            =   "frmAparato.frx":04AC
         Sorted          =   -1  'True
         TabIndex        =   17
         Top             =   240
         Width           =   2415
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   4
         ItemData        =   "frmAparato.frx":04AE
         Left            =   3360
         List            =   "frmAparato.frx":04B0
         TabIndex        =   15
         Top             =   600
         Width           =   1335
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "frmAparato.frx":04B2
         Left            =   960
         List            =   "frmAparato.frx":04B4
         TabIndex        =   13
         Top             =   600
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "No. Interno:"
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Año Fabric.:"
         Height          =   315
         Index           =   3
         Left            =   2520
         TabIndex        =   14
         Top             =   600
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Nº de Serie:"
         Height          =   315
         Index           =   5
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   975
      End
   End
End
Attribute VB_Name = "frmAparato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato

Private Sub Combo1_Change(Index As Integer)
    If Index = 2 Then
        FormClear
        If Combo1(0).Text <> "" And Combo1(1).Text <> "" Then
           FormFill Combo1(0).Text, Combo1(1).Text, Combo1(2).Text
        End If
    End If
End Sub

Private Sub Combo1_Click(Index As Integer)
    Select Case Index
        Case 0 ' Selecciona el Usuario
            Combo1(1).Clear
            Combo1(2).Clear
            ModLoad
            FormClear
        Case 1 ' Selecciona el Modelo
            FormClear
            Combo1(2).Clear
            IDLoad
        Case 2 ' Seleciona el Nº interno
            FormClear
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" Then
               FormFill Combo1(0).Text, Combo1(1).Text, Combo1(2).Text
            End If
    End Select
End Sub

Private Sub Command1_Click(Index As Integer)
    ' On Error GoTo ErrHandle
    Select Case Index
        Case 0 ' Save
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" Then
                Aparato.Usuario = Combo1(0).Text & ""
                Aparato.Modelo = Combo1(1).Text & ""
                Aparato.ID = Combo1(2).Text & ""
                Aparato.NoSerie = Combo1(3).Text & ""
                Aparato.AñoFab = Combo1(4).Text & ""
                Aparato.Descrip = Text1.Text
                Aparato.CanBocAcc = Combo1(5).Text & ""
                Aparato.TipoBocAcc = Combo1(6).Text & ""
                Aparato.DimBocAcc = Combo1(7).Text & ""
                Aparato.TipoJta = Combo1(8).Text & ""
                Aparato.MatJta = Combo1(9).Text & ""
                Aparato.Conex = Combo1(10).Text & ""
                Aparato.TipoConex = Combo1(11).Text & ""
                Aparato.MatConex = Combo1(12).Text & ""
                Aparato.MedConex = Combo1(13).Text & ""
                Aparato.DiaMan = Combo1(14).Text & ""
                Aparato.RangMan = Combo1(15).Text & ""
                Aparato.DiaTerm = Combo1(16).Text & ""
                Aparato.TipoTerm = Combo1(17).Text & ""
                Aparato.RangTerm = Combo1(18).Text & ""
                Aparato.CanNiv = Combo1(19).Text & ""
                Aparato.TipoNiv = Combo1(20).Text & ""
                Aparato.TipoPres = Combo1(21).Text & ""
                Aparato.CalibPres = Combo1(22).Text & ""
                Aparato.CanPres = Combo1(23).Text & ""
                Aparato.TipPurg = Combo1(24).Text & ""
                Aparato.CanPurg = Combo1(25).Text & ""
                Aparato.DiaPurg = Combo1(26).Text & ""
                Aparato.TipoAis = Combo1(27).Text & ""
                Aparato.MatAis = Combo1(28).Text & ""
                Aparato.Save Combo1(0).Text, Combo1(1).Text, Combo1(2).Text
            End If
        Case 1
'            Dim rst As Recordset
'            Set rst = Listado
'            Set Data1.Recordset = rst
'            CrystalReport1.ReportFileName = strDbNombre + "ListApa.rpt"
'            CrystalReport1.PrintReport
        Case 2
            Unload Me
    End Select
End Sub

Private Sub Command2_Click(Index As Integer)
    Dim RetVal
    Select Case Index
        Case 0
            RetVal = Shell("C:\Hugo Ducó\Spa\Visual Basic\Aparatos Silcab\Clientes_SC.EXE", 1)
        Case 1
            ' RetVal = Shell("C:\Hugo Ducó\Spa\Visual Basic\Aparatos Silcab\Fluidos_SC.EXE", 1)
    End Select
End Sub

Private Sub Form_Load()
    'Me.WindowState = 2
    Dim rst As DAO.Recordset
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = (frmInicio.Height - Me.Height) / 2
    Set Empresa = New clsEmpresa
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
    Set Aparato = New clsAparato
    Set rst = Aparato.GetListSerie
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(3).AddItem !NoSerie & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListAño
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !AñoFab <> "" Then
                    Combo1(4).AddItem !AñoFab & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListCBA
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !CanBocAcc <> "" Then
                    Combo1(5).AddItem !CanBocAcc & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListTBA
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !TipoBocAcc <> "" Then
                    Combo1(6).AddItem !TipoBocAcc & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListDBA
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !DimBocAcc <> "" Then
                    Combo1(7).AddItem !DimBocAcc & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListTJTA
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !TipoJta <> "" Then
                    Combo1(8).AddItem !TipoJta & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListMJTA
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !MatJta <> "" Then
                    Combo1(9).AddItem !MatJta & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListCOX
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !Conex <> "" Then
                    Combo1(10).AddItem !Conex & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListTCX
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !TipoConex <> "" Then
                    Combo1(11).AddItem !TipoConex & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListMCX
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !MatConex <> "" Then
                    Combo1(12).AddItem !MatConex & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListMDCX
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !MedConex <> "" Then
                    Combo1(13).AddItem !MedConex & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListDMN
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !DiaMan <> "" Then
                    Combo1(14).AddItem !DiaMan & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListRMN
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !RangMan <> "" Then
                    Combo1(15).AddItem !RangMan & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListDTR
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !DiaTerm <> "" Then
                    Combo1(16).AddItem !DiaTerm & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListTTR
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !TipoTerm <> "" Then
                    Combo1(17).AddItem !TipoTerm & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListRTR
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !RangTerm <> "" Then
                    Combo1(18).AddItem !RangTerm & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListCNI
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !CanNiv <> "" Then
                    Combo1(19).AddItem !CanNiv & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListTNI
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !TipoNiv <> "" Then
                    Combo1(20).AddItem !TipoNiv & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListTPR
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !TipoPres <> "" Then
                    Combo1(21).AddItem !TipoPres & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListCPR
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !CalibPres <> "" Then
                    Combo1(22).AddItem !CalibPres & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListCNPR
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !CanPres <> "" Then
                    Combo1(23).AddItem !CanPres & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListTPG
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !TipPurg <> "" Then
                    Combo1(24).AddItem !TipPurg & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListCPG
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !CanPurg <> "" Then
                    Combo1(25).AddItem !CanPurg & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListDPG
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !DiaPurg <> "" Then
                    Combo1(26).AddItem !DiaPurg & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListTAI
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !TipoAis <> "" Then
                    Combo1(27).AddItem !TipoAis & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = Aparato.GetListMAI
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                If !MatAis <> "" Then
                    Combo1(28).AddItem !MatAis & ""
                End If
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub FormFill(strUsu As String, strMod As String, strID As String)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Set rst = Aparato.GetData(strUsu, strMod, strID)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            For I = 0 To Combo1(3).ListCount - 1
                If Combo1(3).List(I) = !NoSerie Then
                    Combo1(3).ListIndex = I
                    I = Combo1(3).ListCount
                End If
            Next
            For I = 0 To Combo1(4).ListCount - 1
                If Combo1(4).List(I) = !AñoFab Then
                    Combo1(4).ListIndex = I
                    I = Combo1(4).ListCount
                End If
            Next
'            Text1.Text = !Descrip
'            For I = 0 To Combo1(5).ListCount - 1
'                If Combo1(5).List(I) = !CanBocAcc Then
'                    Combo1(5).ListIndex = I
'                    I = Combo1(5).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(6).ListCount - 1
'                If Combo1(6).List(I) = !TipoBocAcc Then
'                    Combo1(6).ListIndex = I
'                    I = Combo1(6).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(7).ListCount - 1
'                If Combo1(7).List(I) = !DimBocAcc Then
'                    Combo1(7).ListIndex = I
'                    I = Combo1(7).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(8).ListCount - 1
'                If Combo1(8).List(I) = !TipoJta Then
'                    Combo1(8).ListIndex = I
'                    I = Combo1(8).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(9).ListCount - 1
'                If Combo1(9).List(I) = !MatJta Then
'                    Combo1(9).ListIndex = I
'                    I = Combo1(9).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(10).ListCount - 1
'                If Combo1(10).List(I) = !Conex Then
'                    Combo1(10).ListIndex = I
'                    I = Combo1(10).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(11).ListCount - 1
'                If Combo1(11).List(I) = !TipoConex Then
'                    Combo1(11).ListIndex = I
'                    I = Combo1(11).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(12).ListCount - 1
'                If Combo1(12).List(I) = !MatConex Then
'                    Combo1(12).ListIndex = I
'                    I = Combo1(12).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(13).ListCount - 1
'                If Combo1(13).List(I) = !MedConex Then
'                    Combo1(13).ListIndex = I
'                    I = Combo1(13).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(14).ListCount - 1
'                If Combo1(14).List(I) = !DiaMan Then
'                    Combo1(14).ListIndex = I
'                    I = Combo1(14).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(15).ListCount - 1
'                If Combo1(15).List(I) = !RangMan Then
'                    Combo1(15).ListIndex = I
'                    I = Combo1(15).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(16).ListCount - 1
'                If Combo1(16).List(I) = !DiaTerm Then
'                    Combo1(16).ListIndex = I
'                    I = Combo1(16).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(17).ListCount - 1
'                If Combo1(17).List(I) = !TipoTerm Then
'                    Combo1(17).ListIndex = I
'                    I = Combo1(17).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(18).ListCount - 1
'                If Combo1(18).List(I) = !RangTerm Then
'                    Combo1(18).ListIndex = I
'                    I = Combo1(18).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(19).ListCount - 1
'                If Combo1(19).List(I) = !CanNiv Then
'                    Combo1(19).ListIndex = I
'                    I = Combo1(19).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(20).ListCount - 1
'                If Combo1(20).List(I) = !TipoNiv Then
'                    Combo1(20).ListIndex = I
'                    I = Combo1(20).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(21).ListCount - 1
'                If Combo1(21).List(I) = !TipoPres Then
'                    Combo1(21).ListIndex = I
'                    I = Combo1(21).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(22).ListCount - 1
'                If Combo1(22).List(I) = !CalibPres Then
'                    Combo1(22).ListIndex = I
'                    I = Combo1(22).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(23).ListCount - 1
'                If Combo1(23).List(I) = !CanPres Then
'                    Combo1(23).ListIndex = I
'                    I = Combo1(23).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(24).ListCount - 1
'                If Combo1(24).List(I) = !TipPurg Then
'                    Combo1(24).ListIndex = I
'                    I = Combo1(24).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(25).ListCount - 1
'                If Combo1(25).List(I) = !CanPurg Then
'                    Combo1(25).ListIndex = I
'                    I = Combo1(25).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(26).ListCount - 1
'                If Combo1(26).List(I) = !DiaPurg Then
'                    Combo1(26).ListIndex = I
'                    I = Combo1(26).ListCount
'                End If
'            Next
'            For I = 0 To Combo1(27).ListCount - 1
'                If Combo1(27).List(I) = !TipoAis Then
'                    Combo1(27).ListIndex = I
'                    I = Combo1(27).ListCount
'                End If
'            Next
            For I = 0 To Combo1(28).ListCount - 1
                If Combo1(28).List(I) = !MatAis Then
                    Combo1(28).ListIndex = I
                    I = Combo1(28).ListCount
                End If
            Next
        End If
    End With
End Sub

Private Sub FormClear()
    Dim I As Integer
    For I = 3 To 28
        Combo1(I).ListIndex = -1
    Next
End Sub

Private Sub ModLoad()
    Dim rst As DAO.Recordset
    'FormClear
    Set Modelo = New clsModelo
    Set rst = Modelo.GetList(Combo1(0).Text)
    With rst
        If .EOF And .BOF Then
        Else
            Combo1(1).Clear
            Do Until .EOF
                Combo1(1).AddItem !Modelo
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub IDLoad()
    Dim rst As DAO.Recordset
    'FormClear
    Set Modelo = New clsModelo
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
    'FormFill
End Sub

