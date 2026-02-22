VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmValSegCal 
   Caption         =   "Calibración de Válvulas de Seguridad"
   ClientHeight    =   5745
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9720
   Icon            =   "frmValSegCal.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5745
   ScaleWidth      =   9720
   Begin VB.Frame Frame5 
      Caption         =   "Reparaciones"
      Height          =   2055
      Left            =   3600
      TabIndex        =   27
      Top             =   1800
      Width           =   6015
      Begin VB.ComboBox Combo4 
         Height          =   315
         Left            =   2880
         TabIndex        =   37
         Top             =   1560
         Width           =   2895
      End
      Begin VB.CheckBox Check2 
         Caption         =   "Mecanizado del Obturador"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   36
         Top             =   1080
         Width           =   2415
      End
      Begin VB.CheckBox Check2 
         Caption         =   "Mecanizado del Asiento"
         Height          =   255
         Index           =   3
         Left            =   3600
         TabIndex        =   35
         Top             =   720
         Width           =   2055
      End
      Begin VB.CheckBox Check2 
         Caption         =   "Reemplazo del Resorte"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   34
         Top             =   720
         Width           =   2055
      End
      Begin VB.CheckBox Check2 
         Caption         =   "Reemplazo del Obturador"
         Height          =   255
         Index           =   1
         Left            =   3600
         TabIndex        =   33
         Top             =   360
         Width           =   2175
      End
      Begin VB.CheckBox Check2 
         Caption         =   "Limpieza"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   32
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Otras Reparaciones:"
         Height          =   315
         Index           =   2
         Left            =   240
         TabIndex        =   38
         Top             =   1560
         Width           =   1455
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Manómetro Utilizado"
      Height          =   2055
      Left            =   120
      TabIndex        =   26
      Top             =   1800
      Width           =   3375
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   3
         ItemData        =   "frmValSegCal.frx":0442
         Left            =   1200
         List            =   "frmValSegCal.frx":0444
         TabIndex        =   43
         Top             =   1440
         Width           =   2055
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   2
         ItemData        =   "frmValSegCal.frx":0446
         Left            =   1200
         List            =   "frmValSegCal.frx":0448
         TabIndex        =   42
         Top             =   1080
         Width           =   2055
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   1
         ItemData        =   "frmValSegCal.frx":044A
         Left            =   1200
         List            =   "frmValSegCal.frx":044C
         TabIndex        =   39
         Top             =   720
         Width           =   2055
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   0
         ItemData        =   "frmValSegCal.frx":044E
         Left            =   1200
         List            =   "frmValSegCal.frx":0450
         TabIndex        =   28
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Otros Disp.:"
         Height          =   315
         Index           =   9
         Left            =   120
         TabIndex        =   45
         Top             =   1440
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Taller:"
         Height          =   315
         Index           =   8
         Left            =   120
         TabIndex        =   44
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Rango:"
         Height          =   315
         Index           =   6
         Left            =   120
         TabIndex        =   40
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Manómetro:"
         Height          =   315
         Index           =   1
         Left            =   120
         TabIndex        =   29
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Actas"
      Height          =   1575
      Left            =   6840
      TabIndex        =   14
      Top             =   120
      Width           =   2775
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   5
         ItemData        =   "frmValSegCal.frx":0452
         Left            =   960
         List            =   "frmValSegCal.frx":0454
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   30
         Top             =   720
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   4
         ItemData        =   "frmValSegCal.frx":0456
         Left            =   960
         List            =   "frmValSegCal.frx":0458
         Sorted          =   -1  'True
         TabIndex        =   24
         Text            =   "Combo1"
         Top             =   360
         Width           =   1335
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Left            =   960
         TabIndex        =   17
         Top             =   1080
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         _Version        =   393216
         Format          =   108396545
         CurrentDate     =   38821
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Left            =   2400
         TabIndex        =   16
         Top             =   360
         Width           =   255
      End
      Begin VB.Label Label1 
         Caption         =   "Act.Ver.:"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   31
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   18
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Acta Nro.:"
         Height          =   255
         Index           =   17
         Left            =   120
         TabIndex        =   15
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Calibración"
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   10
      Top             =   3960
      Width           =   9495
      Begin VB.CommandButton Command3 
         Caption         =   "Cálculo de la Descarga"
         Height          =   375
         Left            =   7320
         TabIndex        =   41
         Top             =   720
         Width           =   2055
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   8280
         TabIndex        =   12
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         ItemData        =   "frmValSegCal.frx":045A
         Left            =   1920
         List            =   "frmValSegCal.frx":0461
         TabIndex        =   1
         Top             =   720
         Width           =   2895
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         ItemData        =   "frmValSegCal.frx":0476
         Left            =   1920
         List            =   "frmValSegCal.frx":0478
         TabIndex        =   0
         Top             =   360
         Width           =   2895
      End
      Begin VB.Label Label1 
         Caption         =   "Fluido de Prueba:"
         Height          =   315
         Index           =   5
         Left            =   360
         TabIndex        =   19
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Presión de Timbre[Kg/cm²]:"
         Height          =   315
         Index           =   3
         Left            =   6240
         TabIndex        =   13
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Norma Empleada:"
         Height          =   315
         Index           =   0
         Left            =   360
         TabIndex        =   11
         Top             =   720
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Identificación de la Válvula y el Aparato Protegido"
      Height          =   1575
      Index           =   4
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   6615
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "frmValSegCal.frx":047A
         Left            =   4800
         List            =   "frmValSegCal.frx":047C
         Sorted          =   -1  'True
         TabIndex        =   25
         Top             =   1080
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmValSegCal.frx":047E
         Left            =   1080
         List            =   "frmValSegCal.frx":0480
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   1080
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmValSegCal.frx":0482
         Left            =   1080
         List            =   "frmValSegCal.frx":0484
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   720
         Width           =   5295
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmValSegCal.frx":0486
         Left            =   1080
         List            =   "frmValSegCal.frx":0488
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   360
         Width           =   5295
      End
      Begin VB.Label Label1 
         Caption         =   "Tag:"
         Height          =   255
         Index           =   7
         Left            =   3960
         TabIndex        =   21
         Top             =   1080
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   9
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   22
         Left            =   240
         TabIndex        =   8
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Nº Interno:"
         Height          =   255
         Index           =   18
         Left            =   240
         TabIndex        =   7
         Top             =   1080
         Width           =   975
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   3
      Left            =   7320
      TabIndex        =   5
      Top             =   5280
      Width           =   2295
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   4800
      TabIndex        =   4
      Top             =   5280
      Width           =   2415
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2280
      TabIndex        =   3
      Top             =   5280
      Width           =   2415
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   5280
      Width           =   2055
   End
End
Attribute VB_Name = "frmValSegCal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private ValSeg As clsValSeg
Private Fluido As clsFluido
Private ActVer As clsActVer

Private Sub Combo1_Click(Index As Integer)
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Con la seleccion del Usuario se buscan los modelos
            Combo1(1).Clear
            Combo1(2).Clear
            Combo1(3).Clear
            Combo1(4).Clear
            FormClear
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
            Combo1(4).Clear
            FormClear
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
        Case 2 ' Con la selecion del Nº interno se busca la VALVULA DE SEGURIDAD
            Combo1(3).Clear
            Combo1(4).Clear
            FormClear
            Set rst = ValSeg.GetListTag(Combo1(0).Text, Combo1(1).Text, Combo1(2).Text)
            With rst
                If .EOF And .BOF Then
                Else
                    Do Until .EOF
                        Combo1(3).AddItem !Tag
                        .MoveNext
                    Loop
                End If
            End With
        Case 3 ' Con el Tag se buscan los datos
            Combo1(4).Clear
            FormClear
            Set rst = db.OpenRecordset("ValSeg", dbOpenTable)
            With rst
                .Index = "InxActa"
                .Seek "=", Combo1(0).Text, Combo1(1).Text, Combo1(2).Text, Combo1(3).Text
                If .NoMatch Then
                    MsgBox "¡No hay Actas de Calibración para esta Válvula!"
                Else
                    Do Until .EOF
                        If !Usuario = Combo1(0).Text And !ModApa = Combo1(1).Text And !IDApa = Combo1(2).Text And !Tag = Combo1(3).Text Then
                            Debug.Print rst.RecordCount
                            Combo1(4).AddItem !NroActa
                        End If
                        .MoveNext
                    Loop
                End If
                .Close
            End With
        Case 4
            FormFill
        Case 5
            Set rst = ActVer.GetFec(Combo1(5).Text)
            If Not rst.EOF And Not rst.BOF Then
                DTPicker1.Value = rst!Fecha
            Else
                MsgBox "No está establecida la fecha de Acta de Verificación", vbInformation + vbOKOnly, "Falta Acta de Verificación"
            End If
    End Select
End Sub

Private Sub Combo1_Change(Index As Integer)
    Dim rst As DAO.Recordset
    Select Case Index
        Case 3 ' Con el Tag se buscan los datos
            Combo1(4).Clear
            FormClear
            Set rst = db.OpenRecordset("ValSeg", dbOpenTable)
            With rst
                .Index = "InxActa"
                .Seek "=", Combo1(0).Text, Combo1(1).Text, Combo1(2).Text, Combo1(3).Text
                If .NoMatch Then
                    FormClear
                Else
                    Do Until .EOF
                        If !Usuario = Combo1(0).Text And !ModApa = Combo1(1).Text And !IDApa = Combo1(2).Text And !Tag = Combo1(3).Text Then
                            Debug.Print rst.RecordCount
                            Combo1(4).AddItem !NroActa
                            .MoveNext
                        End If
                        .MoveNext
                    Loop
                End If
                .Close
            End With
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
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" Then
                ValSeg.Usuario = Combo1(0).Text & ""
                ValSeg.ModApa = Combo1(1).Text & ""
                ValSeg.IDApa = Combo1(2).Text & ""
                ValSeg.Tag = Combo1(3).Text & ""
                ValSeg.NroActa = Combo1(4).Text & ""
                ValSeg.NroAcVer = Combo1(5).Text & ""
                ValSeg.Fecha = DTPicker1.Value
                If IsNumeric(Text1.Text) Then ValSeg.P = CSng(Text1.Text)
                ValSeg.FluidCal = Combo2(0).Text & ""
                ValSeg.NorCal = Combo2(1).Text & ""
                ValSeg.ManoCal = Combo3(0).Text & ""
                ValSeg.RangCal = Combo3(1).Text & ""
                ValSeg.TalVS = Combo3(2).Text & ""
                ValSeg.OtrVS = Combo3(3).Text & ""
                If Check2(0).Value = 1 Then
                    ValSeg.Limpiez = "X"
                Else
                    ValSeg.Limpiez = ""
                End If
                If Check2(1).Value = 1 Then
                    ValSeg.ReemObt = "X"
                Else
                    ValSeg.ReemObt = ""
                End If
                If Check2(2).Value = 1 Then
                    ValSeg.ReemRes = "X"
                Else
                    ValSeg.ReemRes = ""
                End If
                If Check2(3).Value = 1 Then
                    ValSeg.MecAto = "X"
                Else
                    ValSeg.MecAto = ""
                End If
                If Check2(4).Value = 1 Then
                    ValSeg.MecObt = "X"
                Else
                    ValSeg.MecObt = ""
                End If
                ValSeg.OtrasRep = Combo4.Text & ""
                ValSeg.SaveCal Combo1(4).Text
            End If
        Case 1 ' Cancelar
            FormFill
        Case 2 ' Eliminar
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" And Combo1(3).Text <> "" Then
                If MsgBox("Está seguro de eliminar la Válvula?", vbExclamation + vbOKCancel, "Eliminación") = vbOK Then
                    ValSeg.Delete Combo1(4).Text
                End If
            Else
                MsgBox "Debe seleccionar la Válvula a eliminar", vbInformation + vbOKOnly, "Falta de Información"
                Exit Sub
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

Private Sub Command2_Click()
    Combo1(4).Text = ValSeg.GetNext & "/" & Mid(CStr(Year(Date)), 3, 2)
End Sub

Private Sub Command3_Click()
    frmValSegDes.Show vbModal
End Sub

Private Sub Form_Load()
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = (frmInicio.ScaleHeight - Me.Height) / 2
    Dim rst As DAO.Recordset
    Set Empresa = New clsEmpresa
    Set Modelo = New clsModelo
    Set ValSeg = New clsValSeg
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
    Set Fluido = New clsFluido
    Set rst = Fluido.GetList
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(0).AddItem !Nombre
                .MoveNext
            Loop
        End If
    End With
    Set rst = ValSeg.GetListNorCal
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(1).AddItem !NorCal
                .MoveNext
            Loop
        End If
    End With
    Set rst = ValSeg.GetListManoCal
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo3(0).AddItem !ManoCal
                .MoveNext
            Loop
        End If
    End With
    Set rst = ValSeg.GetListRangCal
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo3(1).AddItem !RangCal
                .MoveNext
            Loop
        End If
    End With
    
    Set rst = ValSeg.GetListTalVS
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo3(2).AddItem !TalVS
                .MoveNext
            Loop
        End If
    End With
    Set rst = ValSeg.GetListOtrVS
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo3(3).AddItem !OtrVS
                .MoveNext
            Loop
        End If
    End With
    
    
    
    Set rst = ValSeg.GetListOtrasRep
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo4.AddItem !OtrasRep
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
    'FillDatos
End Sub

Private Sub FormClear()
    Text1.Text = ""
    Combo1(5).ListIndex = -1
    DTPicker1.Value = Date
    Combo2(0).ListIndex = -1
    Combo2(1).ListIndex = -1
    Combo3(0).ListIndex = -1
    Combo3(1).ListIndex = -1
    Combo3(2).ListIndex = -1
    Combo3(3).ListIndex = -1
    Combo4.ListIndex = -1
    Check2(0).Value = 0
    Check2(1).Value = 0
    Check2(2).Value = 0
    Check2(3).Value = 0
    Check2(4).Value = 0
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim rst As DAO.Recordset
    Set rst = ValSeg.GetDataCal(Combo1(4).Text)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            For I = 0 To Combo1(5).ListCount - 1
                If Combo1(5).List(I) = !NroAcVer Then
                    Combo1(5).ListIndex = I
                End If
            Next
            If IsDate(!Fecha) Then DTPicker1.Value = !Fecha
            For I = 0 To Combo2(0).ListCount - 1
                If Combo2(0).List(I) = !FluidCal Then
                    Combo2(0).ListIndex = I
                End If
            Next
            If !P <> 0 Then Text1.Text = Format(!P, "0.0") Else Text1.Text = ""
            For I = 0 To Combo2(1).ListCount - 1
                If Combo2(1).List(I) = !NorCal Then
                    Combo2(1).ListIndex = I
                End If
            Next
            For I = 0 To Combo3(0).ListCount - 1
                If Combo3(0).List(I) = !ManoCal Then
                    Combo3(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo3(1).ListCount - 1
                If Combo3(1).List(I) = !RangCal Then
                    Combo3(1).ListIndex = I
                End If
            Next
            For I = 0 To Combo3(2).ListCount - 1
                If Combo3(2).List(I) = !TalVS Then
                    Combo3(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo3(3).ListCount - 1
                If Combo3(3).List(I) = !OtrVS Then
                    Combo3(3).ListIndex = I
                End If
            Next
            For I = 0 To Combo4.ListCount - 1
                If Combo4.List(I) = !OtrasRep Then
                    Combo4.ListIndex = I
                End If
            Next
            If !Limpiez = "X" Then
                Check2(0).Value = 1
            Else
                Check2(0).Value = 0
            End If
            If !ReemObt = "X" Then
                Check2(1).Value = 1
            Else
                Check2(1).Value = 0
            End If
            If !ReemRes = "X" Then
                Check2(2).Value = 1
            Else
                Check2(2).Value = 0
            End If
            If !MecAto = "X" Then
                Check2(3).Value = 1
            Else
                Check2(3).Value = 0
            End If
            If !MecObt = "X" Then
                Check2(4).Value = 1
            Else
                Check2(4).Value = 0
            End If
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub Text1_GotFocus()
    With Text1
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub


