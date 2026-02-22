VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#4.6#0"; "CRYSTL32.OCX"
Begin VB.Form frmDecJurSPA 
   Caption         =   "Asistente de Impresión de Declaraciones Juradas de la S.P.A."
   ClientHeight    =   6990
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8760
   Icon            =   "frmDecJurSPA.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6990
   ScaleWidth      =   8760
   Begin VB.Frame Frame2 
      Caption         =   "Membrete"
      Height          =   975
      Index           =   1
      Left            =   120
      TabIndex        =   33
      Top             =   2160
      Width           =   4335
      Begin VB.OptionButton Option1 
         Caption         =   "Whole Consulting"
         Height          =   375
         Index           =   1
         Left            =   840
         TabIndex        =   35
         Top             =   480
         Width           =   1695
      End
      Begin VB.OptionButton Option1 
         Caption         =   "V&&A"
         Height          =   375
         Index           =   0
         Left            =   840
         TabIndex        =   34
         Top             =   120
         Value           =   -1  'True
         Width           =   1575
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   4
      Left            =   7080
      TabIndex        =   32
      Top             =   6600
      Width           =   1575
   End
   Begin VB.Frame Frame2 
      Caption         =   "Firmante"
      Height          =   975
      Index           =   0
      Left            =   4560
      TabIndex        =   6
      Top             =   2160
      Width           =   4095
      Begin VB.OptionButton Option2 
         Caption         =   "Ing.Ducó"
         Height          =   255
         Index           =   1
         Left            =   840
         TabIndex        =   37
         Top             =   600
         Width           =   1695
      End
      Begin VB.OptionButton Option2 
         Caption         =   "Ing. Villanueva"
         Height          =   255
         Index           =   0
         Left            =   840
         TabIndex        =   36
         Top             =   240
         Value           =   -1  'True
         Width           =   1695
      End
   End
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
      Visible         =   0   'False
      Width           =   1140
   End
   Begin Crystal.CrystalReport CrystalReport1 
      Bindings        =   "frmDecJurSPA.frx":0442
      Left            =   0
      Top             =   0
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   262150
   End
   Begin VB.Frame Frame3 
      Caption         =   "Recipientes Seleccionados"
      Height          =   3255
      Left            =   120
      TabIndex        =   12
      Top             =   3240
      Width           =   8535
      Begin VB.ListBox List1 
         Height          =   2010
         Index           =   4
         ItemData        =   "frmDecJurSPA.frx":0456
         Left            =   7200
         List            =   "frmDecJurSPA.frx":0458
         TabIndex        =   29
         Top             =   960
         Width           =   1215
      End
      Begin VB.ListBox List1 
         Height          =   2010
         Index           =   3
         ItemData        =   "frmDecJurSPA.frx":045A
         Left            =   6120
         List            =   "frmDecJurSPA.frx":045C
         TabIndex        =   28
         Top             =   960
         Width           =   1095
      End
      Begin VB.ListBox List1 
         Height          =   2010
         Index           =   2
         ItemData        =   "frmDecJurSPA.frx":045E
         Left            =   5040
         List            =   "frmDecJurSPA.frx":0460
         TabIndex        =   15
         Top             =   960
         Width           =   1095
      End
      Begin VB.ListBox List1 
         Height          =   2010
         Index           =   1
         ItemData        =   "frmDecJurSPA.frx":0462
         Left            =   960
         List            =   "frmDecJurSPA.frx":0464
         TabIndex        =   14
         Top             =   960
         Width           =   4095
      End
      Begin VB.ListBox List1 
         Height          =   2010
         Index           =   0
         ItemData        =   "frmDecJurSPA.frx":0466
         Left            =   120
         List            =   "frmDecJurSPA.frx":0468
         TabIndex        =   13
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Arancel"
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
         Index           =   4
         Left            =   7200
         TabIndex        =   31
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Código"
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
         Index           =   3
         Left            =   6120
         TabIndex        =   30
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario:"
         Height          =   315
         Index           =   6
         Left            =   840
         TabIndex        =   27
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H0080C0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   3
         Left            =   1560
         TabIndex        =   26
         Top             =   240
         Width           =   3375
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H0080C0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   2
         Left            =   6120
         TabIndex        =   25
         Top             =   240
         Width           =   2295
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Expediente:"
         Height          =   315
         Index           =   3
         Left            =   5160
         TabIndex        =   22
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Vol./Sup."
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
         Left            =   5040
         TabIndex        =   18
         Top             =   600
         Width           =   1095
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
         Index           =   1
         Left            =   960
         TabIndex        =   17
         Top             =   600
         Width           =   4095
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "ID"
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
         TabIndex        =   16
         Top             =   600
         Width           =   855
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Borrar"
      Height          =   375
      Index           =   3
      Left            =   5400
      TabIndex        =   11
      Top             =   6600
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Limpiar"
      Height          =   375
      Index           =   2
      Left            =   3720
      TabIndex        =   10
      Top             =   6600
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Seleccionar"
      Height          =   375
      Index           =   1
      Left            =   1920
      TabIndex        =   7
      Top             =   6600
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   5
      Top             =   6600
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Caption         =   "Identificación de Aparatos"
      Height          =   1935
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   8535
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "frmDecJurSPA.frx":046A
         Left            =   1200
         List            =   "frmDecJurSPA.frx":049B
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   1440
         Width           =   6855
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         Left            =   1200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   1080
         Width           =   1335
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   720
         Width           =   6855
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         Left            =   1200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   360
         Width           =   6855
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Código:"
         Height          =   315
         Index           =   7
         Left            =   5520
         TabIndex        =   38
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H0080C0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   1
         Left            =   6360
         TabIndex        =   24
         Top             =   1080
         Width           =   1695
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Volumen:"
         Height          =   315
         Index           =   4
         Left            =   2640
         TabIndex        =   23
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H0080C0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   315
         Index           =   0
         Left            =   3480
         TabIndex        =   21
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Servicio:"
         Height          =   315
         Index           =   5
         Left            =   240
         TabIndex        =   20
         Top             =   1440
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Nro. Interno:"
         Height          =   315
         Index           =   2
         Left            =   240
         TabIndex        =   9
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   315
         Index           =   1
         Left            =   240
         TabIndex        =   3
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   315
         Index           =   0
         Left            =   240
         TabIndex        =   2
         Top             =   720
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmDecJurSPA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private Arancel As clsArancel

Private Sub Form_Load()
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = (frmInicio.ScaleHeight - Me.Height) / 2
    Dim rst As DAO.Recordset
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
    LoadList
End Sub

Private Sub Combo1_Click(Index As Integer)
    Dim strExp As String
    Dim strArc As String
    Dim lngVol As String
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Selecciona el
            Combo1(1).Clear
            Combo1(2).Clear
            Set rst = Empresa.GetData(Combo1(0).Text)
            strExp = rst!Expediente
            Label3(2).Caption = strExp
            Label3(3).Caption = Combo1(0).Text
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
            Set rst = Modelo.GetData(Combo1(0).Text, Combo1(1).Text)
            lngVol = rst!CapacNom * 1000
            Label3(0).Caption = lngVol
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
        Case 3 ' Seleciona el arancel
            If Combo1(3).Text <> "" Then
                Set Arancel = New clsArancel
                strArc = Arancel.Codigo(Combo1(3).Text)
                Label3(1).Caption = strArc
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
            Set rst = Arancel.GetList
            Set Data1.Recordset = rst
            Debug.Print rst.RecordCount
            If Option1(0).Value = True Then
                If Option2(0).Value = True Then
                    CrystalReport1.ReportFileName = "C:\Documents and Settings\Hugo Duco\Aplicaciones Propias\Recipientes a Presion\Reportes\SPA\ddjjspa-v&a-v.rpt"
                Else
                    CrystalReport1.ReportFileName = "C:\Documents and Settings\Hugo Duco\Aplicaciones Propias\Recipientes a Presion\Reportes\SPA\ddjjspa-v&a-d.rpt"
                End If
            Else
                CrystalReport1.ReportFileName = "C:\Documents and Settings\Hugo Duco\Aplicaciones Propias\Recipientes a Presion\Reportes\SPA\ddjjspa-wc.rpt"
            End If
            CrystalReport1.PrintReport
        Case 1
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" Then
                Set rst = Empresa.GetData(Combo1(0).Text)
                With rst
                    If Not .EOF And Not .BOF Then
                        Arancel.Empresa = !Empresa
                        Arancel.Calle = !Calle
                        Arancel.Numero = !Numero
                        Arancel.Localidad = !Localidad
                        Arancel.CodPos = !CodPos
                        Arancel.Telefono = !Telefono
                        Arancel.CUIT = !CUIT
                        Arancel.Rubro = !Rubro
                    Else
                        MsgBox "No se ha seleccionado el Usuario", vbInformation + vbOKOnly, "Faltan datos"
                    End If
                End With
                Set rst = Modelo.GetData(Combo1(0).Text, Combo1(1).Text)
                With rst
                    If Not .EOF And Not .BOF Then
                        Arancel.Modelo = !Modelo
                        Arancel.Volumen = !CapacNom * 1000
                    Else
                        MsgBox "El acta no tiene cargado el modelo"
                    End If
                End With
                Arancel.ID = Combo1(2).Text
                Arancel.CodAran = Label3(1).Caption
                Arancel.Save
                LoadList
            Else
                MsgBox "Debe completar los datos de busqueda", vbInformation + vbOKOnly, "Fatan datos"
            End If
        Case 2 'Limpiar Archivo
            Arancel.CleanFile
            LoadList
        Case 3 'Borrar el Aparato seleccionado
            For I = 0 To List1(0).ListCount - 1
                If List1(0).Selected(I) = True Then
                    Arancel.Delone (List1(0).Text)
                End If
            Next
            LoadList
        Case 4 ' Salir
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
    Set Arancel = New clsArancel
    Set rst = Arancel.GetList
    Debug.Print rst.RecordCount
    With rst
        List1(0).Clear
        List1(1).Clear
        List1(2).Clear
        List1(3).Clear
        List1(4).Clear
        If Not .EOF And Not .BOF Then
            strUsu = !Usuario
            Do Until .EOF
                List1(0).AddItem rst!IDInterno
                List1(1).AddItem rst!Modelo
                List1(2).AddItem rst!Volumen
                List1(3).AddItem rst!Codigo
                List1(4).AddItem rst!Arancel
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
    For I = 0 To 4
        List1(I).ListIndex = lstCon.ListIndex
    Next I
End Sub

Private Sub List1_Click(Index As Integer)
    Setlist List1(Index)
End Sub


