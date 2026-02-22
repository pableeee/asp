VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmPruebaH 
   Caption         =   "Prueba Hidráulica"
   ClientHeight    =   5745
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8475
   Icon            =   "frmPruebaH.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5745
   ScaleWidth      =   8475
   Begin VB.Frame Frame3 
      Caption         =   "Actas"
      Height          =   1575
      Left            =   5520
      TabIndex        =   25
      Top             =   120
      Width           =   2895
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   4
         ItemData        =   "frmPruebaH.frx":0442
         Left            =   1200
         List            =   "frmPruebaH.frx":0444
         Sorted          =   -1  'True
         TabIndex        =   34
         Top             =   360
         Width           =   1575
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Left            =   1200
         TabIndex        =   26
         Top             =   720
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         Format          =   81330177
         CurrentDate     =   38821
      End
      Begin VB.Label Label1 
         Caption         =   "Nro.Acta Ver.:"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   35
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   27
         Top             =   720
         Width           =   975
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Datos de la Prueba"
      Height          =   3375
      Index           =   0
      Left            =   120
      TabIndex        =   13
      Top             =   1800
      Width           =   8295
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   6
         ItemData        =   "frmPruebaH.frx":0446
         Left            =   3480
         List            =   "frmPruebaH.frx":0448
         TabIndex        =   30
         Top             =   2880
         Width           =   1455
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   5
         ItemData        =   "frmPruebaH.frx":044A
         Left            =   3480
         List            =   "frmPruebaH.frx":044C
         TabIndex        =   29
         Top             =   2520
         Width           =   2415
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   4
         ItemData        =   "frmPruebaH.frx":044E
         Left            =   3480
         List            =   "frmPruebaH.frx":0464
         TabIndex        =   24
         Top             =   2160
         Width           =   1455
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   3480
         TabIndex        =   21
         Top             =   720
         Width           =   1455
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   3
         ItemData        =   "frmPruebaH.frx":047F
         Left            =   3480
         List            =   "frmPruebaH.frx":0481
         TabIndex        =   20
         Top             =   1800
         Width           =   2415
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   2
         ItemData        =   "frmPruebaH.frx":0483
         Left            =   3480
         List            =   "frmPruebaH.frx":0485
         TabIndex        =   19
         Top             =   1440
         Width           =   1455
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         ItemData        =   "frmPruebaH.frx":0487
         Left            =   3480
         List            =   "frmPruebaH.frx":0489
         TabIndex        =   4
         Top             =   1080
         Width           =   2415
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         ItemData        =   "frmPruebaH.frx":048B
         Left            =   5040
         List            =   "frmPruebaH.frx":0495
         TabIndex        =   3
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Manómetro:"
         Height          =   315
         Index           =   6
         Left            =   1200
         TabIndex        =   31
         Top             =   2520
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Fluido de Prueba:"
         Height          =   315
         Index           =   5
         Left            =   1200
         TabIndex        =   28
         Top             =   1800
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Presión de Diseño:"
         Height          =   315
         Index           =   3
         Left            =   1200
         TabIndex        =   23
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   3480
         TabIndex        =   22
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Rango del Manómetro:"
         Height          =   315
         Index           =   2
         Left            =   1200
         TabIndex        =   18
         Top             =   2880
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Temperatura del Agua:"
         Height          =   315
         Index           =   1
         Left            =   1200
         TabIndex        =   17
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Bomba Empleada:"
         Height          =   315
         Index           =   0
         Left            =   1200
         TabIndex        =   16
         Top             =   1080
         Width           =   1695
      End
      Begin VB.Label Label1 
         Caption         =   "Presión de Prueba:"
         Height          =   315
         Index           =   14
         Left            =   1200
         TabIndex        =   15
         Top             =   720
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Duración de Prueba:"
         Height          =   315
         Index           =   13
         Left            =   1200
         TabIndex        =   14
         Top             =   1440
         Width           =   1695
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos Generales del Aparato"
      Height          =   1575
      Index           =   4
      Left            =   120
      TabIndex        =   9
      Top             =   120
      Width           =   5295
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Left            =   4920
         TabIndex        =   36
         Top             =   1080
         Width           =   255
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "frmPruebaH.frx":04A3
         Left            =   3240
         List            =   "frmPruebaH.frx":04A5
         Sorted          =   -1  'True
         TabIndex        =   32
         Top             =   1080
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmPruebaH.frx":04A7
         Left            =   960
         List            =   "frmPruebaH.frx":04A9
         Sorted          =   -1  'True
         TabIndex        =   2
         Top             =   1080
         Width           =   1335
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmPruebaH.frx":04AB
         Left            =   960
         List            =   "frmPruebaH.frx":04AD
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   360
         Width           =   3855
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmPruebaH.frx":04AF
         Left            =   960
         List            =   "frmPruebaH.frx":04B1
         TabIndex        =   1
         Top             =   720
         Width           =   3855
      End
      Begin VB.Label Label1 
         Caption         =   "Acta Nro.:"
         Height          =   255
         Index           =   17
         Left            =   2400
         TabIndex        =   33
         Top             =   1080
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   12
         Top             =   360
         Width           =   735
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
         Caption         =   "Nº Int.:"
         Height          =   255
         Index           =   18
         Left            =   240
         TabIndex        =   10
         Top             =   1080
         Width           =   615
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   3
      Left            =   6360
      TabIndex        =   8
      Top             =   5280
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   4200
      TabIndex        =   7
      Top             =   5280
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2040
      TabIndex        =   6
      Top             =   5280
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   5
      Top             =   5280
      Width           =   1815
   End
End
Attribute VB_Name = "frmPruebaH"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private PruebaH As clsPruebaH
Private ActVer As clsActVer


Private Sub Combo1_Click(Index As Integer)
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Con la seleccion del Usuario se buscan los modelos
            Combo1(1).Clear
            Combo1(2).Clear
            Combo1(3).Clear
            Label2.Caption = ""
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
            With rst
                If .EOF And .BOF Then
                Else
                    Label2.Caption = Format(!PresionMaxAdm, "0.0")
                End If
            End With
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
                y las fechas de los distintos ensatos
            Combo1(3).Clear
            FormClear
            Set PruebaH = New clsPruebaH
            Set rst = PruebaH.GetList(Combo1(0).Text, Combo1(1).Text, Combo1(2).Text)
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
            Set rst = Aparato.GetData(Combo1(0).Text, Combo1(1).Text, Combo1(2).Text)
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

Private Sub Combo2_Click(Index As Integer)
    Select Case Index
        Case 0
            If IsNumeric(Label2.Caption) And IsNumeric(Combo2(0).Text) Then
                Text1.Text = Format(CSng(Label2.Caption) * CSng(Combo2(0).Text), "0.0")
            Else
                MsgBox "Debe Ingresar los valores de Presión y Coeficiente de PH", vbInformation + vbOKOnly, "Faltan Datos"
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
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" Then
                PruebaH.Usuario = Combo1(0).Text & ""
                PruebaH.Modelo = Combo1(1).Text & ""
                PruebaH.ID = Combo1(2).Text & ""
                PruebaH.NroActa = Combo1(3).Text
                PruebaH.NroAcVer = Combo1(4).Text
                PruebaH.Fecha = DTPicker1.Value
                If IsNumeric(Text1.Text) Then PruebaH.Presion = CSng(Text1.Text)
                PruebaH.Bomba = Combo2(1).Text & ""
                PruebaH.Duracion = Combo2(2).Text & ""
                PruebaH.Fluido = Combo2(3).Text & ""
                If IsNumeric(Combo2(4).Text) Then PruebaH.Tempagua = CLng(Combo2(4).Text)
                PruebaH.Manometro = Combo2(5).Text & ""
                PruebaH.Rango = Combo2(6).Text & ""
                PruebaH.Save Combo1(3).Text
            End If
        Case 1 ' Cancelar
            FormFill
        Case 2 ' Eliminar
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" And Combo1(3).Text <> "" Then
                PruebaH.Delete Combo1(3).Text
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
    Combo1(3).Text = PruebaH.GetNext & "/" & Mid(CStr(Year(Date)), 3, 2)
End Sub

Private Sub Form_Load()
    Me.Height = 6255
    Me.Width = 8595
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = (frmInicio.ScaleHeight - Me.Height) / 2
    Dim rst As DAO.Recordset
    Set Empresa = New clsEmpresa
    Set Modelo = New clsModelo
    Set PruebaH = New clsPruebaH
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
    FillDatos
End Sub

Private Sub FormClear()
    Text1.Text = ""
    DTPicker1.Value = Date
    Combo1(4).ListIndex = -1
    Combo2(0).ListIndex = -1
    Combo2(1).ListIndex = -1
    Combo2(2).ListIndex = -1
    Combo2(3).ListIndex = -1
    Combo2(4).ListIndex = -1
    Combo2(5).ListIndex = -1
    Combo2(6).ListIndex = -1
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim rst As DAO.Recordset
    Set PruebaH = New clsPruebaH
    Set rst = PruebaH.GetData(Combo1(3).Text)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            For I = 0 To Combo1(4).ListCount - 1
                If Combo1(4).List(I) = !NroAcVer Then
                    Combo1(4).ListIndex = I
                End If
            Next
            If !Presion <> 0 Then Text1.Text = Format(!Presion, "0.0") Else Text1.Text = ""
            If IsDate(!Fecha) Then DTPicker1.Value = !Fecha
            For I = 0 To Combo2(1).ListCount - 1
                If Combo2(1).List(I) = !Bomba Then
                    Combo2(1).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(2).ListCount - 1
                If Combo2(2).List(I) = !Duracion Then
                    Combo2(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(3).ListCount - 1
                If Combo2(3).List(I) = !Fluido Then
                    Combo2(3).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(4).ListCount - 1
                If Combo2(4).List(I) = !Tempagua Then
                    Combo2(4).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(5).ListCount - 1
                If Combo2(5).List(I) = !Manometro Then
                    Combo2(5).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(6).ListCount - 1
                If Combo2(6).List(I) = !Rango Then
                    Combo2(6).ListIndex = I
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

Private Sub FillDatos()
    Dim rst As DAO.Recordset
    Set rst = PruebaH.GetListBba
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(1).AddItem !Bomba & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = PruebaH.GetListDur
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(2).AddItem !Duracion & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = PruebaH.GetListFlu
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(3).AddItem !Fluido & ""
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
    Set rst = PruebaH.GetListMan
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(5).AddItem !Manometro & ""
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
    Set rst = PruebaH.GetListRan
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(6).AddItem !Rango & ""
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub
