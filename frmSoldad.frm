VERSION 5.00
Begin VB.Form frmSoldad 
   Caption         =   "Inspección de Soldaduras"
   ClientHeight    =   5745
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8475
   Icon            =   "frmSoldad.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5745
   ScaleWidth      =   8475
   Begin VB.Frame Frame3 
      Caption         =   "Alivio de Tensiones"
      Height          =   1335
      Left            =   120
      TabIndex        =   33
      Top             =   3840
      Width           =   8295
      Begin VB.ComboBox Combo4 
         Height          =   315
         Index           =   1
         Left            =   2160
         TabIndex        =   37
         Text            =   "Combo4"
         Top             =   720
         Width           =   4815
      End
      Begin VB.ComboBox Combo4 
         Height          =   315
         Index           =   0
         Left            =   2160
         TabIndex        =   36
         Text            =   "Combo4"
         Top             =   360
         Width           =   4815
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Método:"
         Height          =   315
         Index           =   9
         Left            =   1200
         TabIndex        =   35
         Top             =   720
         Width           =   1815
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   8
         Left            =   1200
         TabIndex        =   34
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Soldadura Circunferencial"
      Height          =   2295
      Index           =   1
      Left            =   4320
      TabIndex        =   17
      Top             =   1440
      Width           =   4095
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   4
         Left            =   1560
         TabIndex        =   32
         Text            =   "Combo3"
         Top             =   1800
         Width           =   2415
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   3
         Left            =   1560
         TabIndex        =   31
         Text            =   "Combo3"
         Top             =   1440
         Width           =   2415
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   2
         Left            =   2520
         TabIndex        =   30
         Text            =   "Combo3"
         Top             =   1080
         Width           =   1455
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   1
         Left            =   1080
         TabIndex        =   29
         Text            =   "Combo3"
         Top             =   720
         Width           =   2895
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   0
         Left            =   1080
         TabIndex        =   28
         Text            =   "Combo3"
         Top             =   360
         Width           =   2895
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Radiografiado:"
         Height          =   315
         Index           =   7
         Left            =   360
         TabIndex        =   22
         Top             =   1080
         Width           =   1695
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Método:"
         Height          =   315
         Index           =   6
         Left            =   360
         TabIndex        =   21
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Refuerzos:"
         Height          =   315
         Index           =   5
         Left            =   360
         TabIndex        =   20
         Top             =   1440
         Width           =   1695
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Otros Ensayos"
         Height          =   315
         Index           =   4
         Left            =   360
         TabIndex        =   19
         Top             =   1800
         Width           =   1695
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   2
         Left            =   360
         TabIndex        =   18
         Top             =   360
         Width           =   615
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Soldadura Longitudinal"
      Height          =   2295
      Index           =   0
      Left            =   120
      TabIndex        =   11
      Top             =   1440
      Width           =   4095
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   4
         ItemData        =   "frmSoldad.frx":0442
         Left            =   1560
         List            =   "frmSoldad.frx":0452
         TabIndex        =   27
         Text            =   "Combo2"
         Top             =   1800
         Width           =   2415
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   3
         ItemData        =   "frmSoldad.frx":04A0
         Left            =   1560
         List            =   "frmSoldad.frx":04A7
         TabIndex        =   26
         Text            =   "Combo2"
         Top             =   1440
         Width           =   2415
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   2
         ItemData        =   "frmSoldad.frx":04B5
         Left            =   2280
         List            =   "frmSoldad.frx":04C2
         TabIndex        =   25
         Text            =   "Combo2"
         Top             =   1080
         Width           =   1695
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         ItemData        =   "frmSoldad.frx":04D7
         Left            =   1080
         List            =   "frmSoldad.frx":04E4
         TabIndex        =   24
         Text            =   "Combo2"
         Top             =   720
         Width           =   2895
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         ItemData        =   "frmSoldad.frx":0515
         Left            =   1080
         List            =   "frmSoldad.frx":0522
         TabIndex        =   23
         Text            =   "Combo2"
         Top             =   360
         Width           =   2895
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   3
         Left            =   360
         TabIndex        =   16
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Otros Ensayos"
         Height          =   315
         Index           =   1
         Left            =   360
         TabIndex        =   15
         Top             =   1800
         Width           =   1695
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Refuerzos:"
         Height          =   315
         Index           =   0
         Left            =   360
         TabIndex        =   14
         Top             =   1440
         Width           =   1695
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Método:"
         Height          =   315
         Index           =   14
         Left            =   360
         TabIndex        =   13
         Top             =   720
         Width           =   1815
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Radiografiado:"
         Height          =   315
         Index           =   13
         Left            =   360
         TabIndex        =   12
         Top             =   1080
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos Generales del Aparato"
      Height          =   1215
      Index           =   4
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   8295
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmSoldad.frx":0546
         Left            =   6600
         List            =   "frmSoldad.frx":0548
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   360
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmSoldad.frx":054A
         Left            =   1080
         List            =   "frmSoldad.frx":054C
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   360
         Width           =   3855
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmSoldad.frx":054E
         Left            =   1080
         List            =   "frmSoldad.frx":0550
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   720
         Width           =   3855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   22
         Left            =   240
         TabIndex        =   9
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Nº Interno:"
         Height          =   255
         Index           =   18
         Left            =   5520
         TabIndex        =   8
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   3
      Left            =   6360
      TabIndex        =   6
      Top             =   5280
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   4200
      TabIndex        =   5
      Top             =   5280
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2040
      TabIndex        =   4
      Top             =   5280
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   5280
      Width           =   1815
   End
End
Attribute VB_Name = "frmSoldad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Option Explicit
'
'Private Empresa As clsEmpresa
'Private Modelo As clsModelo
'Private Aparato As clsAparato
'Private PruebaH As clsPruebaH
'
'Private Sub Combo1_Click(Index As Integer)
'    Dim rst As DAO.Recordset
'    Select Case Index
'        Case 0 ' Con la seleccion del Usuario se buscan los modelos
'            Combo1(1).Clear
'            Combo1(2).Clear
'            FormClear
'            Set Modelo = New clsModelo
'            Set rst = Modelo.GetList(Combo1(0).Text)
'            With rst
'                If .EOF And .BOF Then
'                Else
'                    Do Until .EOF
'                        Combo1(1).AddItem !Modelo
'                        .MoveNext
'                    Loop
'                End If
'            End With
'            rst.Close
'            Set rst = Nothing
'        Case 1 ' Con la seleccion del Modelo se buscan los ID
'            Combo1(2).Clear
'            FormClear
'            Set Aparato = New clsAparato
'            Set rst = Aparato.GetListID(Combo1(0).Text, Combo1(1).Text)
'            With rst
'                If .EOF And .BOF Then
'                Else
'                    Do Until .EOF
'                        Combo1(2).AddItem !IDInterno
'                        .MoveNext
'                    Loop
'                End If
'            End With
'            rst.Close
'            Set rst = Nothing
'        Case 2 ' Con la selecion del Nº interno se busca la config y las etiquetas _
'                y las fechas de los distintos ensatos
'            FormClear
'            Set PruebaH = New clsPruebaH
'            Set rst = PruebaH.GetList(Combo1(0).Text, Combo1(1).Text, Combo1(2).Text)
'            With rst
'                If .EOF And .BOF Then
'                Else
'                    Do Until .EOF
'                        Combo1(3).AddItem !Fecha
'                        .MoveNext
'                    Loop
'                End If
'            End With
'            rst.Close
'            Set rst = Nothing
'        Case 3 ' Selecciona el ensayo
'            Set rst = Aparato.GetData(Combo1(0).Text, Combo1(1).Text, Combo1(2).Text)
'            FormFill
'    End Select
'End Sub
'
'Private Sub Command1_Click(Index As Integer)
'    Dim I As Integer
'    Dim rst As DAO.Recordset
'    Dim wdApp As Object
'    Dim sngMin As Single
'    sngMin = 100
'    On Error GoTo ErrHandle
'    Select Case Index
'        Case 0 ' Grabar
'            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" Then
'                PruebaH.Usuario = Combo1(0).Text & ""
'                PruebaH.Modelo = Combo1(1).Text & ""
'                PruebaH.ID = Combo1(2).Text & ""
'                If IsDate(Combo1(3).Text) Then PruebaH.Fecha = CDate(Combo1(3).Text)
'                If IsNumeric(Text1.Text) Then PruebaH.Presion = CSng(Text1.Text)
'                PruebaH.Duracion = Combo2(1).Text & ""
'                PruebaH.Bomba = Combo2(2).Text & ""
'                If IsNumeric(Combo2(3).Text) Then PruebaH.Tempagua = CLng(Combo2(3).Text)
'                PruebaH.Rango = Combo2(4).Text & ""
'                PruebaH.Save Combo1(0).Text, Combo1(1).Text, Combo1(2).Text, Combo1(3).Text
'            End If
'        Case 1 ' Cancelar
'            FormFill
'        Case 2 ' Eliminar
'            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" And Combo1(3).Text <> "" Then
'                PruebaH.Delete Combo1(0).Text, Combo1(1).Text, Combo1(2).Text, Combo1(3).Text
'            End If
'    Case 3 ' Unload
'            Unload Me
'    End Select
'    Exit Sub
'ErrHandle:
'    If Err.Number = 91 Then
'        MsgBox "Debe seleccionar un registro", vbInformation + vbOKOnly
'    Else
'        Resume Next
'    End If
'End Sub
'
'Private Sub Form_Load()
'    Me.Height = 6150
'    Me.Width = 8595
'    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
'    Me.Top = (frmInicio.ScaleHeight - Me.Height) / 2
'    Dim rst As DAO.Recordset
'    Set Empresa = New clsEmpresa
'    Set Modelo = New clsModelo
'    Set PruebaH = New clsPruebaH
'    Set rst = Empresa.GetList
'    With rst
'        If .EOF And .BOF Then
'        Else
'            Do Until .EOF
'                Combo1(0).AddItem !Empresa
'                .MoveNext
'            Loop
'        End If
'    End With
'    rst.Close
'    Set rst = Nothing
'    FillDatos
'End Sub
'
'Private Sub FormClear()
'    Combo2(0).ListIndex = -1
'    Combo2(1).ListIndex = -1
'    Combo2(2).ListIndex = -1
'    Combo2(3).ListIndex = -1
'    Combo2(4).ListIndex = -1
'    Combo3(0).ListIndex = -1
'    Combo3(1).ListIndex = -1
'    Combo3(2).ListIndex = -1
'    Combo3(3).ListIndex = -1
'    Combo3(4).ListIndex = -1
'    Combo4(0).ListIndex = -1
'    Combo4(1).ListIndex = -1
'End Sub
'
'Private Sub FormFill()
'    Dim I As Integer
'    Dim rst As DAO.Recordset
'    Set PruebaH = New clsPruebaH
'    Set rst = PruebaH.GetData(Combo1(0).Text, Combo1(1).Text, Combo1(2).Text, Combo1(3).Text)
'    With rst
'        If .EOF And .BOF Then
'            FormClear
'        Else
'            If !Presion <> 0 Then Text1.Text = Format(!Presion, "0.0") Else Text1.Text = ""
'            For I = 0 To Combo2(1).ListCount - 1
'                If Combo2(1).List(I) = !Duracion Then
'                    Combo2(1).ListIndex = I
'                End If
'            Next
'            For I = 0 To Combo2(2).ListCount - 1
'                If Combo2(2).List(I) = !Bomba Then
'                    Combo2(2).ListIndex = I
'                End If
'            Next
'            For I = 0 To Combo2(3).ListCount - 1
'                If Combo2(3).List(I) = !Tempagua Then
'                    Combo2(3).ListIndex = I
'                End If
'            Next
'            For I = 0 To Combo2(4).ListCount - 1
'                If Combo2(4).List(I) = !Rango Then
'                    Combo2(4).ListIndex = I
'                End If
'            Next
'        End If
'    End With
'    rst.Close
'    Set rst = Nothing
'End Sub
'
'Private Sub Text1_GotFocus()
'    With Text1
'        .SelStart = 0
'        .SelLength = Len(.Text)
'    End With
'End Sub
'
'Private Sub FillDatos()
'    Dim rst As DAO.Recordset
'    Set rst = PruebaH.GetListDur
'    With rst
'        If .EOF And .BOF Then
'        Else
'            Do Until .EOF
'                Combo2(1).AddItem !Duracion & ""
'                .MoveNext
'            Loop
'        End If
'    End With
'    Set rst = PruebaH.GetListBba
'    With rst
'        If .EOF And .BOF Then
'        Else
'            Do Until .EOF
'                Combo2(2).AddItem !Bomba & ""
'                .MoveNext
'            Loop
'        End If
'    End With
'    Set rst = PruebaH.GetListRan
'    With rst
'        If .EOF And .BOF Then
'        Else
'            Do Until .EOF
'                Combo2(4).AddItem !Rango & ""
'                .MoveNext
'            Loop
'        End If
'    End With
'    rst.Close
'    Set rst = Nothing
'End Sub
