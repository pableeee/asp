VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "CRYSTL32.OCX"
Begin VB.Form frmDecJurCI 
   Caption         =   "Asistente de Impresión de Declaraciones Juradas para el Colegio de Ingenieros"
   ClientHeight    =   5985
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8760
   Icon            =   "frmDecJurCI.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5985
   ScaleWidth      =   8760
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   300
      Left            =   3720
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   0
      Width           =   1140
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Bindings        =   "frmDecJurCI.frx":0442
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "C:\Documents and Settings\Administrador\Software\Recipientes a Presion\Reportes\Colegio Ingenieros\decjuradaci.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin VB.Frame Frame3 
      Caption         =   "Recipientes Seleccionados"
      Height          =   3375
      Left            =   120
      TabIndex        =   15
      Top             =   2040
      Width           =   8535
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   2
         ItemData        =   "frmDecJurCI.frx":0456
         Left            =   6840
         List            =   "frmDecJurCI.frx":0458
         TabIndex        =   18
         Top             =   720
         Width           =   1575
      End
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   1
         ItemData        =   "frmDecJurCI.frx":045A
         Left            =   5160
         List            =   "frmDecJurCI.frx":045C
         TabIndex        =   17
         Top             =   720
         Width           =   1575
      End
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   0
         ItemData        =   "frmDecJurCI.frx":045E
         Left            =   120
         List            =   "frmDecJurCI.frx":0460
         TabIndex        =   16
         Top             =   720
         Width           =   4935
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Año"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Index           =   2
         Left            =   6840
         TabIndex        =   21
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Tag"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Index           =   1
         Left            =   5160
         TabIndex        =   20
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Modelo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Index           =   0
         Left            =   120
         TabIndex        =   19
         Top             =   360
         Width           =   4935
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   3
      Left            =   6600
      TabIndex        =   14
      Top             =   5520
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Limpiar"
      Height          =   375
      Index           =   2
      Left            =   4440
      TabIndex        =   13
      Top             =   5520
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Seleccionar"
      Height          =   375
      Index           =   1
      Left            =   2280
      TabIndex        =   9
      Top             =   5520
      Width           =   2055
   End
   Begin VB.Frame Frame2 
      Caption         =   "Firmante"
      Height          =   1695
      Index           =   0
      Left            =   6000
      TabIndex        =   6
      Top             =   240
      Width           =   2655
      Begin VB.OptionButton Option1 
         Caption         =   "Ing. Ducó"
         Height          =   375
         Index           =   1
         Left            =   360
         TabIndex        =   8
         Top             =   840
         Width           =   2175
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Ing. Villanueva"
         Height          =   375
         Index           =   0
         Left            =   360
         TabIndex        =   7
         Top             =   480
         Value           =   -1  'True
         Width           =   1935
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   5
      Top             =   5520
      Width           =   2055
   End
   Begin VB.Frame Frame1 
      Caption         =   "Identificación de Aparatos"
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5775
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "frmDecJurCI.frx":0462
         Left            =   4800
         List            =   "frmDecJurCI.frx":0478
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   960
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3240
         TabIndex        =   22
         Top             =   960
         Width           =   975
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         Left            =   1200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   960
         Width           =   1455
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   600
         Width           =   4455
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         Left            =   1200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   240
         Width           =   4455
      End
      Begin VB.Label Label3 
         BackColor       =   &H0080C0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Left            =   1200
         TabIndex        =   26
         Top             =   1320
         Width           =   4455
      End
      Begin VB.Label Label1 
         Caption         =   "Tarea:"
         Height          =   315
         Index           =   5
         Left            =   240
         TabIndex        =   25
         Top             =   1320
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Item:"
         Height          =   315
         Index           =   4
         Left            =   4320
         TabIndex        =   23
         Top             =   960
         Width           =   495
      End
      Begin VB.Label Label1 
         Caption         =   "Año:"
         Height          =   315
         Index           =   3
         Left            =   2760
         TabIndex        =   12
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Nro. Interno:"
         Height          =   315
         Index           =   2
         Left            =   240
         TabIndex        =   11
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   315
         Index           =   1
         Left            =   240
         TabIndex        =   3
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   315
         Index           =   0
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmDecJurCI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private Honor As clsHonor

Private Sub Form_Load()
    Me.Height = 6495
    Me.Width = 8880
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = (frmInicio.ScaleHeight - Me.Height) / 2
    Dim rst As DAO.Recordset
    Set Usuario = New clsUsuario
    Set rst = Usuario.GetList
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(0).AddItem !Empresa
                .MoveNext
            Loop
        End If
    End With
    LoadList
End Sub

Private Sub Combo1_Click(Index As Integer)
    Dim strTar As String
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Selecciona el
            Combo1(1).Clear
            Combo1(2).Clear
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
        Case 1 ' Selecciona el Modelo
            Combo1(2).Clear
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
        Case 3 ' Seleciona la Tarea
            If Combo1(3).Text <> "" Then
                Set Honor = New clsHonor
                Set rst = Honor.GetListTab(Combo1(3).Text)
                With rst
                    If Not .EOF And Not .BOF Then
                        strTar = !Descrip
                        Label3.Caption = strTar
                    Else
                    
                    End If
                End With
            End If
    End Select
End Sub


Private Sub Command1_Click(Index As Integer)
    Dim I As Integer
    Dim K As Single
    Dim strCod As String
    Dim rst As DAO.Recordset
    Dim wdApp As Object
    Dim strSQL As String
'    On Error GoTo ErrHandle
    Select Case Index
        Case 0
            Set rst = Honor.GetData
            Set Data1.Recordset = rst
            CrystalReport1.PrintReport
        Case 1
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" Then
                Set rst = Modelo.GetData(Combo1(0).Text, Combo1(1).Text)
                With rst
                    If Not .EOF And Not .BOF Then
                        Honor.Usuario = !Usuario
                        Honor.Modelo = !Modelo
                        If !Codigo = "ASME VIII-DIV.1" Then
                            Honor.Presion = !PresionMaxAdm
                        ElseIf !Codigo = "IRAM 2526/97" Then
                            Honor.Presion = !PresionMaxAdm * 6.66
                        Else
                            MsgBox "No se ha establecido el Código en el Modelo", vbExclamation + vbOKOnly, "Establecer Código de Verificación"
                        End If
                        Honor.Volumen = !CapacNom
                    Else
                        MsgBox "El acta no tiene cargado el modelo"
                    End If
                End With
                Honor.ID = Combo1(2).Text
                Honor.Año = CLng(Text1.Text)
                Honor.Item = Combo1(3).Text
                Honor.Encuadre = Label3.Caption
                Honor.Save Honor.Usuario, Honor.Modelo, Honor.ID, Honor.Año
                LoadList
            Else
                MsgBox "Debe completar los datos de busqueda", vbInformation + vbOKOnly, "Fatan datos"
            End If
        Case 2 'Limpiar Archivo
            Honor.CleanFile
            LoadList
        Case 3 ' Salir
            Unload Me
    End Select
End Sub

Private Sub LoadList()
    Dim I As Integer
    Dim J As Integer
    Dim lngInd As Long
    Dim lngIndex() As Long
    Dim strUsu As String
    Dim strMod As String
    Dim strID As String
    Dim dteFec As Date
    Dim rst As DAO.Recordset
    Dim rst1 As DAO.Recordset
    Set Honor = New clsHonor
    Set rst = Honor.GetList
    Debug.Print rst.RecordCount
    With rst
        List1(0).Clear
        List1(1).Clear
        List1(2).Clear
        If Not .EOF And Not .BOF Then
            strUsu = !Usuario
            Do Until .EOF
                strMod = !Modelo
                strID = !ID
                List1(0).AddItem rst!Modelo
                List1(1).AddItem rst!ID
                List1(2).AddItem rst!Año
                .MoveNext
            Loop
        End If
    End With
    If List1(0).ListCount > 0 Then
        ReDim lngIndex(List1(2).ListCount - 1)
        For I = 0 To List1(2).ListCount - 1
            lngIndex(I) = I
            For J = I + 1 To List1(2).ListCount - 1
                lngIndex(J) = J
                If List1(2).List(I) > List1(2).List(J) Then
                    lngIndex(I) = lngIndex(I) + 1
                    lngIndex(J) = J - 1
                End If
            Next J
        Next I
        For I = 0 To List1(2).ListCount - 1
            List1(2).ItemData(I) = lngIndex(I)
        Next
    End If
End Sub

Private Sub Setlist(lstCon As Control)
    Dim I As Integer
    Static lngPrev As Long
    Dim lngTop As Long
    lngTop = lstCon.TopIndex
    If lngTop <> lngPrev Then
        For I = 0 To 2
            List1(I).TopIndex = lngTop
        Next I
        lngPrev = lngTop
    End If
    For I = 0 To 2
        List1(I).ListIndex = lstCon.ListIndex
    Next I
End Sub

Private Sub List1_Click(Index As Integer)
    Setlist List1(Index)
End Sub


