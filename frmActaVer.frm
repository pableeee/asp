VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmActaVer 
   Caption         =   "Actas de Verificación"
   ClientHeight    =   6360
   ClientLeft      =   255
   ClientTop       =   600
   ClientWidth     =   8760
   Icon            =   "frmActaVer.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6360
   ScaleWidth      =   8760
   Begin VB.Frame Frame4 
      Caption         =   "Ensayos Realizados"
      Height          =   2775
      Index           =   0
      Left            =   120
      TabIndex        =   23
      Top             =   2040
      Width           =   8535
      Begin VB.ListBox List1 
         BackColor       =   &H00C0E0FF&
         Height          =   645
         ItemData        =   "frmActaVer.frx":0442
         Left            =   2280
         List            =   "frmActaVer.frx":0444
         TabIndex        =   45
         Top             =   1920
         Width           =   1455
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Index           =   6
         Left            =   7920
         TabIndex        =   44
         Top             =   1560
         Width           =   255
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Index           =   5
         Left            =   7920
         TabIndex        =   43
         Top             =   1200
         Width           =   255
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Index           =   4
         Left            =   7920
         TabIndex        =   42
         Top             =   840
         Width           =   255
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Index           =   3
         Left            =   3840
         TabIndex        =   36
         Top             =   1920
         Width           =   255
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Index           =   2
         Left            =   3840
         TabIndex        =   35
         Top             =   1560
         Width           =   255
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Index           =   1
         Left            =   3840
         TabIndex        =   34
         Top             =   1200
         Width           =   255
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Index           =   0
         Left            =   3840
         TabIndex        =   33
         Top             =   840
         Width           =   255
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   6360
         TabIndex        =   46
         Top             =   840
         Width           =   1455
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   5
         Left            =   6360
         TabIndex        =   41
         Top             =   1560
         Width           =   1455
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   6360
         TabIndex        =   40
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Inspección Visual:"
         Height          =   255
         Index           =   11
         Left            =   4800
         TabIndex        =   39
         Top             =   840
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Radiografía de Sold.:"
         Height          =   255
         Index           =   10
         Left            =   4800
         TabIndex        =   38
         Top             =   1200
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Ultrasonido de Sold.:"
         Height          =   255
         Index           =   9
         Left            =   4800
         TabIndex        =   37
         Top             =   1560
         Width           =   1815
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   2280
         TabIndex        =   32
         Top             =   1560
         Width           =   1455
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   2280
         TabIndex        =   31
         Top             =   1200
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Nros. de Actas"
         Height          =   255
         Index           =   3
         Left            =   2640
         TabIndex        =   30
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   "Nros. de Actas"
         Height          =   255
         Index           =   4
         Left            =   7080
         TabIndex        =   29
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label1 
         Caption         =   "Medición de Espesores:"
         Height          =   255
         Index           =   5
         Left            =   480
         TabIndex        =   28
         Top             =   840
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Calib. Válvula de Seg.:"
         Height          =   255
         Index           =   6
         Left            =   480
         TabIndex        =   27
         Top             =   1920
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Prueba Neumática:"
         Height          =   255
         Index           =   7
         Left            =   480
         TabIndex        =   26
         Top             =   1560
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Prueba Hidráulica:"
         Height          =   255
         Index           =   8
         Left            =   480
         TabIndex        =   25
         Top             =   1200
         Width           =   1815
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   2280
         TabIndex        =   24
         Top             =   840
         Width           =   1455
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Encuadre de la Tarea"
      Height          =   855
      Left            =   120
      TabIndex        =   18
      Top             =   4920
      Width           =   8535
      Begin VB.OptionButton Option1 
         Caption         =   "Extensión de Vida Util"
         Height          =   255
         Index           =   2
         Left            =   6360
         TabIndex        =   21
         Top             =   360
         Width           =   1935
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Inspección Periódica"
         Height          =   255
         Index           =   1
         Left            =   3120
         TabIndex        =   20
         Top             =   360
         Width           =   1935
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Habilitación"
         Height          =   255
         Index           =   0
         Left            =   600
         TabIndex        =   19
         Top             =   360
         Value           =   -1  'True
         Width           =   1815
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   372
      Index           =   3
      Left            =   6600
      TabIndex        =   10
      Top             =   5880
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   372
      Index           =   2
      Left            =   4440
      TabIndex        =   9
      Top             =   5880
      Width           =   2055
   End
   Begin VB.Frame Frame5 
      Caption         =   "Fechas "
      Height          =   1815
      Left            =   5520
      TabIndex        =   5
      Top             =   120
      Width           =   3135
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Index           =   0
         Left            =   1680
         TabIndex        =   14
         Top             =   600
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   108462081
         CurrentDate     =   38340
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Index           =   2
         Left            =   1680
         TabIndex        =   16
         Top             =   1320
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   108462081
         CurrentDate     =   38340
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Index           =   1
         Left            =   1680
         TabIndex        =   22
         Top             =   960
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         _Version        =   393216
         Format          =   108462081
         CurrentDate     =   38340
      End
      Begin VB.Label Label1 
         Caption         =   "Vencimiento de PH:"
         Height          =   255
         Index           =   17
         Left            =   120
         TabIndex        =   17
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha de Auditoría"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   7
         Top             =   600
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha de Ultima PH:"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   6
         Top             =   960
         Width           =   1575
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   372
      Index           =   1
      Left            =   2280
      TabIndex        =   2
      Top             =   5880
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   372
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   5880
      Width           =   2055
   End
   Begin VB.Frame Frame2 
      Caption         =   "Acta de Verificación"
      Height          =   1815
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   5295
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmActaVer.frx":0446
         Left            =   840
         List            =   "frmActaVer.frx":0448
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   47
         Top             =   600
         Width           =   4335
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "frmActaVer.frx":044A
         Left            =   3600
         List            =   "frmActaVer.frx":044C
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   1320
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmActaVer.frx":044E
         Left            =   840
         List            =   "frmActaVer.frx":0450
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   960
         Width           =   4335
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmActaVer.frx":0452
         Left            =   3360
         List            =   "frmActaVer.frx":0454
         Sorted          =   -1  'True
         TabIndex        =   0
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "IDInterno:"
         Height          =   255
         Index           =   13
         Left            =   120
         TabIndex        =   13
         Top             =   1320
         Width           =   1935
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   12
         Top             =   960
         Width           =   1935
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   14
         Left            =   120
         TabIndex        =   8
         Top             =   600
         Width           =   1935
      End
      Begin VB.Label Label1 
         Caption         =   "Nro Acta Verificación:"
         Height          =   255
         Index           =   32
         Left            =   360
         TabIndex        =   4
         Top             =   240
         Width           =   1695
      End
   End
End
Attribute VB_Name = "frmActaVer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strUsu As String
Private strMod As String
Private strID As String
Private dteFec As Date
Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private ActVer As clsActVer
Private MedEsp As clsMedEsp
Private PruebaH As clsPruebaH
Private PruebaN As clsPruebaN
Private ValSeg As clsValSeg
Private Inspec As clsInspec
Private RadSol As clsRadSol
Private UltSol As clsUltSol

Private Sub Combo1_Change(Index As Integer)
    If Index = 0 Then
        FormFill Combo1(0).Text
    End If
End Sub

Private Sub Combo1_Click(Index As Integer)
    Dim strActaNro As String
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0
            strActaNro = Combo1(0).Text
            FormClear
            FormFill strActaNro
        Case 1 ' Selecciona el Usuario
            Combo1(2).Clear
            Combo1(3).Clear
            ModLoad
        Case 2 ' Selecciona el Modelo
            Combo1(3).Clear
            IDLoad
        Case 3 ' Seleciona el Nº interno
            If Combo1(1).Text <> "" And Combo1(2).Text <> "" Then
               'FormFill strActaNro
            End If
    End Select
End Sub

Private Sub Command1_Click(Index As Integer)
    Dim I As Integer
    Dim lngCanVS As Long
    Dim strAcVer As String
    ' On Error GoTo ErrHandle
    Select Case Index
        Case 0 ' Save
            If Combo1(0).Text <> "" Then
                ActVer.ActaNro = Combo1(0).Text & ""
                ActVer.Usuario = Combo1(1).Text & ""
                ActVer.Modelo = Combo1(2).Text & ""
                ActVer.ID = Combo1(3).Text & ""
                ActVer.Fecha = DTPicker1(0).Value
                ActVer.FechaPH = DTPicker1(1).Value
                ActVer.ProxPH = DTPicker1(2).Value
                If Option1(0) Then
                    ActVer.Encuadre = "HABILITACION"
                ElseIf Option1(1) Then
                    ActVer.Encuadre = "INSP.PERIOD."
                ElseIf Option1(2) Then
                    ActVer.Encuadre = "EXT.VIDA UTIL"
                End If
                ActVer.ActaME = Label2(0).Caption & ""
                ActVer.ActaPH = Label2(1).Caption & ""
                ActVer.ActaPN = Label2(2).Caption & ""
                ActVer.ActaIE = Label2(3).Caption & ""
                ActVer.ActaRD = Label2(4).Caption & ""
                ActVer.ActaUS = Label2(5).Caption & ""
                lngCanVS = List1.ListCount
                For I = 0 To lngCanVS - 1
                    strAcVer = strAcVer & "/" & List1.List(I)
                Next
                Select Case lngCanVS
                    Case 0
                        ActVer.CanVS = ""
                    Case 1
                        ActVer.CanVS = "1(UNA)"
                    Case 2
                        ActVer.CanVS = "2(DOS)"
                End Select
                ActVer.ActaVS = Mid(strAcVer, 2, Len(strAcVer)) & ""
                ActVer.Save Combo1(0).Text
            Else
                MsgBox "El Número de Acta debe estar definido", vbInformation + vbOKOnly, "Identificación del ActVer"
            End If
        Case 1 ' Cancel
            FormFill Combo1(0).Text
        Case 2 ' Delete
            If Combo1(0).Text <> "" Then
                ActVer.Delete Combo1(0).Text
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
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Vincular Medición de Espesores c/ AV
            Label2(0).Caption = ""
            Set MedEsp = New clsMedEsp
            Set rst = MedEsp.GetDataAcVer(Combo1(0).Text)
            If Not rst.EOF And Not rst.BOF Then
                Label2(0).Caption = rst!NroActa
            End If
        Case 1 ' Vincular Prueba hidráulica c/ AV
            Label2(1).Caption = ""
            Set PruebaH = New clsPruebaH
            Set rst = PruebaH.GetDataAcVer(Combo1(0).Text)
            If Not rst.EOF And Not rst.BOF Then
                Label2(1).Caption = rst!NroActa
            End If
        Case 2 ' Vincular Prueba Neumatica c/ AV
            Label2(2).Caption = ""
            Set PruebaN = New clsPruebaN
            Set rst = PruebaN.GetDataAcVer(Combo1(0).Text)
            If Not rst.EOF And Not rst.BOF Then
                Label2(2).Caption = rst!NroActa
            End If
        Case 3 ' Vincular Valvula de Seguridad c/ AV
            List1.Clear
            Set rst = ValSeg.GetDataAcVer(Combo1(0).Text)
            If Not rst.EOF And Not rst.BOF Then
                With rst
                    Do Until .EOF
                        List1.AddItem !NroActa
                        .MoveNext
                    Loop
                End With
            End If
        Case 4 ' Vincular Inspeccion Visual c/ AV
            Label2(3).Caption = ""
            Set Inspec = New clsInspec
            Set rst = Inspec.GetDataAcVer(Combo1(0).Text)
            If Not rst.EOF And Not rst.BOF Then
                Label2(3).Caption = rst!NroActa
            End If
        Case 5 ' Inspeccion radiografica c/ AV
        
        Case 6 ' Inspecion ultrasonica c/ AV
        
    End Select
End Sub

Private Sub Form_Load()
    Me.Height = 6870
    Me.Width = 8880
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = 400
    Dim rst As DAO.Recordset
    Set ValSeg = New clsValSeg
    Set ActVer = New clsActVer
    Set rst = ActVer.GetList
    With rst
        If .RecordCount > 0 Then
            .MoveFirst
            Do Until .EOF
                If !ActaNro <> "" Then
                    Combo1(0).AddItem !ActaNro
                End If
                .MoveNext
            Loop
        End If
    End With
    Set Empresa = New clsEmpresa
    Set rst = Empresa.GetList
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(1).AddItem !Empresa
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub FormFill(strAct As String)
    Dim I As Integer
    Dim strNro As String
    Dim rst As DAO.Recordset
    Dim rst1 As DAO.Recordset
    Set rst = ActVer.GetData(strAct)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            For I = 0 To Combo1(1).ListCount - 1
                If Combo1(1).List(I) = !Usuario Then
                    strUsu = !Usuario
                    Combo1(1).ListIndex = I
                    I = Combo1(1).ListCount
                End If
            Next
            For I = 0 To Combo1(2).ListCount - 1
                If Combo1(2).List(I) = !Modelo Then
                    strMod = !Modelo
                    Combo1(2).ListIndex = I
                    I = Combo1(2).ListCount
                End If
            Next
            For I = 0 To Combo1(3).ListCount - 1
                If Combo1(3).List(I) = !IDInterno Then
                    strID = !IDInterno
                    Combo1(3).ListIndex = I
                    I = Combo1(3).ListCount
                End If
            Next
            If IsDate(!Fecha) Then
                dteFec = !Fecha
                DTPicker1(0).Value = dteFec
            End If
            If IsDate(!FechaPH) Then DTPicker1(1).Value = !FechaPH
            If IsDate(!ProxPH) Then DTPicker1(2).Value = !ProxPH
            If !Encuadre = "HABILITACION" Then Option1(0).Value = True
            If !Encuadre = "INSP.PERIOD." Then Option1(1).Value = True
            If !Encuadre = "EXT.VIDA UTIL" Then Option1(2).Value = True
            If !ActaME <> "" Then Label2(0).Caption = !ActaME
            If !ActaPH <> "" Then Label2(1).Caption = !ActaPH
            If !ActaPN <> "" Then Label2(2).Caption = !ActaPN
            If !ActaVS <> "" Then
                Set rst = ValSeg.GetDataAcVer(Combo1(0).Text)
                If Not rst.EOF And Not rst.BOF Then
                    With rst
                        Do Until .EOF
                            List1.AddItem !NroActa
                            .MoveNext
                        Loop
                    End With
                End If
            End If
            If !ActaIE <> "" Then Label2(3).Caption = !ActaIE
        End If
    End With
End Sub

Private Sub FormClear()
    Dim I As Integer
    For I = 1 To 3
        Combo1(I).ListIndex = -1
    Next
    For I = 0 To 5
        Label2(I).Caption = ""
    Next
    List1.Clear
    DTPicker1(0).Value = Date
    DTPicker1(1).Value = Date
    DTPicker1(2).Value = Date
End Sub

Private Sub ModLoad()
    Dim str As String
    Dim rst As DAO.Recordset
    Set Modelo = New clsModelo
    str = Combo1(1).Text
    Set rst = Modelo.GetList(str)
    Debug.Print rst.RecordCount
    With rst
        If .EOF And .BOF Then
        Else
            Combo1(2).Clear
            Do Until .EOF
                Combo1(2).AddItem !Modelo
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub IDLoad()
    Dim rst As DAO.Recordset
    Set Aparato = New clsAparato
    Set rst = Aparato.GetListID(Combo1(1).Text, Combo1(2).Text)
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(3).AddItem !IDInterno
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

