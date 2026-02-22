VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmInspec 
   Caption         =   "Inspecciones, otros Ensayos y Reparaciones"
   ClientHeight    =   7185
   ClientLeft      =   255
   ClientTop       =   600
   ClientWidth     =   9450
   Icon            =   "frmInspec.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7185
   ScaleWidth      =   9450
   Begin VB.Frame Frame2 
      Caption         =   "Refuerzos y otros Ensayos"
      Height          =   1455
      Left            =   120
      TabIndex        =   31
      Top             =   1800
      Width           =   9255
      Begin VB.CheckBox Check2 
         Caption         =   "Alivio de Tensiones"
         Height          =   255
         Left            =   5760
         TabIndex        =   40
         Top             =   240
         Width           =   2655
      End
      Begin VB.ComboBox Combo4 
         Height          =   315
         Index           =   3
         Left            =   5760
         TabIndex        =   36
         Top             =   960
         Width           =   3255
      End
      Begin VB.ComboBox Combo4 
         Height          =   315
         Index           =   2
         Left            =   5760
         TabIndex        =   35
         Top             =   600
         Width           =   3255
      End
      Begin VB.ComboBox Combo4 
         Height          =   315
         Index           =   1
         Left            =   960
         TabIndex        =   34
         Top             =   960
         Width           =   3255
      End
      Begin VB.ComboBox Combo4 
         Height          =   315
         Index           =   0
         Left            =   960
         TabIndex        =   32
         Top             =   600
         Width           =   3255
      End
      Begin VB.Label Label1 
         Caption         =   "Método:"
         Height          =   255
         Index           =   10
         Left            =   4920
         TabIndex        =   39
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   255
         Index           =   9
         Left            =   4920
         TabIndex        =   38
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Otros Ens.:"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   37
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Refuerzos:"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   33
         Top             =   600
         Width           =   1095
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Reparaciones a Efectuar"
      Height          =   1215
      Left            =   120
      TabIndex        =   13
      Top             =   5400
      Width           =   9255
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   2
         Left            =   1080
         Sorted          =   -1  'True
         TabIndex        =   26
         Top             =   720
         Width           =   7335
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   1
         Left            =   5160
         Sorted          =   -1  'True
         TabIndex        =   25
         Top             =   360
         Width           =   3255
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   0
         Left            =   1080
         Sorted          =   -1  'True
         TabIndex        =   24
         Top             =   360
         Width           =   2895
      End
      Begin VB.Label Label1 
         Caption         =   "Observ.:"
         Height          =   255
         Index           =   6
         Left            =   360
         TabIndex        =   29
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Tubos:"
         Height          =   255
         Index           =   5
         Left            =   4320
         TabIndex        =   28
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Cuerpo:"
         Height          =   255
         Index           =   4
         Left            =   360
         TabIndex        =   27
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos Generales del Modelo"
      Height          =   1575
      Index           =   4
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   6015
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Left            =   5640
         TabIndex        =   44
         Top             =   1080
         Width           =   255
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "frmInspec.frx":0442
         Left            =   3960
         List            =   "frmInspec.frx":0444
         Sorted          =   -1  'True
         TabIndex        =   42
         Top             =   1080
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmInspec.frx":0446
         Left            =   960
         List            =   "frmInspec.frx":0448
         Style           =   2  'Dropdown List
         TabIndex        =   9
         Top             =   720
         Width           =   4935
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmInspec.frx":044A
         Left            =   960
         List            =   "frmInspec.frx":044C
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   360
         Width           =   4935
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmInspec.frx":044E
         Left            =   960
         List            =   "frmInspec.frx":0450
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Nro.Acta:"
         Height          =   255
         Index           =   17
         Left            =   3120
         TabIndex        =   41
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Nº Int.:"
         Height          =   255
         Index           =   18
         Left            =   240
         TabIndex        =   12
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   22
         Left            =   240
         TabIndex        =   11
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Actas"
      Height          =   1575
      Index           =   1
      Left            =   6240
      TabIndex        =   5
      Top             =   120
      Width           =   3135
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Left            =   1200
         TabIndex        =   47
         Top             =   840
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   556
         _Version        =   393216
         Format          =   108396545
         CurrentDate     =   38903
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   4
         ItemData        =   "frmInspec.frx":0452
         Left            =   1200
         List            =   "frmInspec.frx":0454
         Sorted          =   -1  'True
         TabIndex        =   43
         Top             =   480
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha:"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   46
         Top             =   840
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Nro.Acta Ver.:"
         Height          =   255
         Index           =   11
         Left            =   120
         TabIndex        =   45
         Top             =   480
         Width           =   1215
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Inspecciones"
      Height          =   1935
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   3360
      Width           =   9255
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1440
         TabIndex        =   30
         Top             =   360
         Width           =   975
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Placa de Identificación"
         Height          =   195
         Index           =   1
         Left            =   240
         TabIndex        =   23
         Top             =   720
         Width           =   2055
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Registro Nº"
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   22
         Top             =   360
         Width           =   2655
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   3
         Left            =   5280
         Sorted          =   -1  'True
         TabIndex        =   17
         Top             =   1440
         Width           =   3735
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   2
         Left            =   5280
         Sorted          =   -1  'True
         TabIndex        =   16
         Top             =   1080
         Width           =   3735
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         Left            =   5280
         Sorted          =   -1  'True
         TabIndex        =   15
         Top             =   720
         Width           =   3735
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         Left            =   5280
         Sorted          =   -1  'True
         TabIndex        =   14
         Top             =   360
         Width           =   3735
      End
      Begin VB.Label Label1 
         Caption         =   "Instrumental:"
         Height          =   255
         Index           =   3
         Left            =   4200
         TabIndex        =   21
         Top             =   1440
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo Ins.Ext.:"
         Height          =   255
         Index           =   2
         Left            =   4200
         TabIndex        =   20
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Instrumental:"
         Height          =   255
         Index           =   1
         Left            =   4200
         TabIndex        =   19
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo Insp.Int.:"
         Height          =   255
         Index           =   0
         Left            =   4200
         TabIndex        =   18
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   372
      Index           =   3
      Left            =   7200
      TabIndex        =   3
      Top             =   6720
      Width           =   2175
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   372
      Index           =   2
      Left            =   4800
      TabIndex        =   2
      Top             =   6720
      Width           =   2295
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   372
      Index           =   1
      Left            =   2400
      TabIndex        =   1
      Top             =   6720
      Width           =   2295
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   372
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   6720
      Width           =   2175
   End
End
Attribute VB_Name = "frmInspec"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private Inspec As clsInspec
Private ActVer As clsActVer

Private Sub Combo1_Click(Index As Integer)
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
            Set Inspec = New clsInspec
            Set rst = Inspec.GetList(Combo1(0).Text, Combo1(1).Text, Combo1(2).Text)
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
        Case 4
            Set rst = ActVer.GetFec(Combo1(4).Text)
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
                Inspec.Usuario = Combo1(0).Text & ""
                Inspec.Modelo = Combo1(1).Text & ""
                Inspec.ID = Combo1(2).Text & ""
                Inspec.NroActa = Combo1(3).Text & ""
                Inspec.NroAcVer = Combo1(4).Text
                Inspec.Fecha = DTPicker1.Value
                Inspec.TipoInsInt = Combo2(0).Text & ""
                Inspec.InstInsInt = Combo2(1).Text & ""
                Inspec.TipoInsExt = Combo2(2).Text & ""
                Inspec.InstInsExt = Combo2(3).Text & ""
                Inspec.Cuerpo = Combo3(0).Text & ""
                Inspec.CamTubo = Combo3(1).Text & ""
                Inspec.Observ = Combo3(2).Text & ""
                Inspec.Refuerz = Combo4(0).Text & ""
                Inspec.OtrosEns = Combo4(1).Text & ""
                If Check2.Value = 1 Then
                    Inspec.Alivio = True
                Else
                    Inspec.Alivio = False
                End If
                If Check1(0).Value = 1 Then
                    Inspec.Registro = True
                Else
                    Inspec.Registro = False
                End If
                If Check1(1).Value = 1 Then
                    Inspec.PlacaId = True
                Else
                    Inspec.PlacaId = False
                End If
                Inspec.NroReg = Text1.Text & ""
                Inspec.TipAliv = Combo4(2).Text & ""
                Inspec.MetAliv = Combo4(3).Text & ""
                Inspec.Save Combo1(3).Text
            End If
        Case 1 ' Cancelar
            FormFill
        Case 2 ' Eliminar
            If Combo1(3).Text <> "" Then
                Inspec.Delete Combo1(3).Text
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
    Combo1(3).Text = Inspec.GetNext & "/" & Mid(CStr(Year(Date)), 3, 2)
    
End Sub

Private Sub Form_Load()
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = (frmInicio.ScaleHeight - Me.Height) / 2
    Dim rst As DAO.Recordset
    Set Empresa = New clsEmpresa
    Set Modelo = New clsModelo
    Set Inspec = New clsInspec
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
                    Combo1(4).AddItem !ActaNro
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
    Text1.Text = ""
    Check1(0).Value = 0
    Check1(1).Value = 0
    DTPicker1.Value = Date
    Combo1(4).ListIndex = -1
    Combo2(0).ListIndex = -1
    Combo2(1).ListIndex = -1
    Combo2(2).ListIndex = -1
    Combo2(3).ListIndex = -1
    Combo3(0).ListIndex = -1
    Combo3(1).ListIndex = -1
    Combo3(2).ListIndex = -1
    Check2.Value = 0
    Combo4(0).ListIndex = -1
    Combo4(1).ListIndex = -1
    Combo4(2).ListIndex = -1
    Combo4(3).ListIndex = -1
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim rst As DAO.Recordset
    Set Inspec = New clsInspec
    Set rst = Inspec.GetData(Combo1(3).Text)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            For I = 0 To Combo1(4).ListCount - 1
                If Combo1(4).List(I) = !NroAcVer Then
                    Combo1(4).ListIndex = I
                End If
            Next
            If IsDate(!Fecha) Then DTPicker1.Value = !Fecha
            If !Registro = True Then Check1(0).Value = 1 Else Check1(0).Value = 0
            If !PlacaId = True Then Check1(1).Value = 1 Else Check1(1).Value = 0
            Text1.Text = !NroReg & ""
            For I = 0 To Combo2(0).ListCount - 1
                If Combo2(0).List(I) = !TipoInsInt Then
                    Combo2(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(1).ListCount - 1
                If Combo2(1).List(I) = !InstInsInt Then
                    Combo2(1).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(2).ListCount - 1
                If Combo2(2).List(I) = !TipoInsExt Then
                    Combo2(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(3).ListCount - 1
                If Combo2(3).List(I) = !InstInsExt Then
                    Combo2(3).ListIndex = I
                End If
            Next
            For I = 0 To Combo3(0).ListCount - 1
                If Combo3(0).List(I) = !Cuerpo Then
                    Combo3(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo3(1).ListCount - 1
                If Combo3(1).List(I) = !CamTubo Then
                    Combo3(1).ListIndex = I
                End If
            Next
            For I = 0 To Combo3(2).ListCount - 1
                If Combo3(2).List(I) = !Observ Then
                    Combo3(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo4(0).ListCount - 1
                If Combo4(0).List(I) = !Refuerz Then
                    Combo4(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo4(1).ListCount - 1
                If Combo4(1).List(I) = !OtrosEns Then
                    Combo4(1).ListIndex = I
                End If
            Next
            For I = 0 To Combo4(2).ListCount - 1
                If Combo4(2).List(I) = !TipAliv Then
                    Combo4(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo4(3).ListCount - 1
                If Combo4(3).List(I) = !MetAliv Then
                    Combo4(3).ListIndex = I
                End If
            Next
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

Private Sub FillCombos()
    Dim rst As DAO.Recordset
    Set rst = Inspec.GetListTipI
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(0).AddItem !TipoInsInt & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Inspec.GetListInsI
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(1).AddItem !InstInsInt & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Inspec.GetListTipE
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(2).AddItem !TipoInsExt & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Inspec.GetListInsE
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(3).AddItem !InstInsExt & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Inspec.GetListCpo
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo3(0).AddItem !Cuerpo & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Inspec.GetListTub
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo3(1).AddItem !CamTubo & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Inspec.GetListObs
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo3(2).AddItem !Observ & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Inspec.GetListRef
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo4(0).AddItem !Refuerz & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Inspec.GetListOtr
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo4(1).AddItem !OtrosEns & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Inspec.GetListTAlv
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo4(2).AddItem !TipAliv & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = Inspec.GetListMAlv
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo4(3).AddItem !MetAliv & ""
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub


