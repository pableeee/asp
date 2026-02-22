VERSION 5.00
Begin VB.Form frmImpDesVS 
   Caption         =   "Asistente de Impresión de Descarga de Válvulas de Seguridad"
   ClientHeight    =   5985
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10290
   Icon            =   "frmImpDesVS.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5985
   ScaleWidth      =   10290
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   3
      Left            =   7800
      TabIndex        =   22
      Top             =   5520
      Width           =   2415
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Limpiar"
      Height          =   375
      Index           =   2
      Left            =   5280
      TabIndex        =   21
      Top             =   5520
      Width           =   2415
   End
   Begin VB.Frame Frame3 
      Caption         =   "Válvulas Seleccionadas"
      Height          =   3375
      Left            =   120
      TabIndex        =   12
      Top             =   2040
      Width           =   10095
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   0
         ItemData        =   "frmImpDesVS.frx":0442
         Left            =   120
         List            =   "frmImpDesVS.frx":0444
         TabIndex        =   16
         Top             =   720
         Width           =   3735
      End
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   1
         ItemData        =   "frmImpDesVS.frx":0446
         Left            =   3840
         List            =   "frmImpDesVS.frx":0448
         TabIndex        =   15
         Top             =   720
         Width           =   3615
      End
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   2
         ItemData        =   "frmImpDesVS.frx":044A
         Left            =   7440
         List            =   "frmImpDesVS.frx":044C
         TabIndex        =   14
         Top             =   720
         Width           =   1335
      End
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   3
         ItemData        =   "frmImpDesVS.frx":044E
         Left            =   8760
         List            =   "frmImpDesVS.frx":0450
         TabIndex        =   13
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Usuario"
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
         TabIndex        =   20
         Top             =   360
         Width           =   3735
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
         Left            =   3840
         TabIndex        =   19
         Top             =   360
         Width           =   3615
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
         Index           =   2
         Left            =   7440
         TabIndex        =   18
         Top             =   360
         Width           =   1335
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
         Index           =   3
         Left            =   8760
         TabIndex        =   17
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Identificación del Aparato y la Válvula de Seguridad"
      Height          =   1815
      Left            =   120
      TabIndex        =   4
      Top             =   120
      Width           =   6975
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   4
         Left            =   1200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   25
         Top             =   1320
         Width           =   1815
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         Left            =   5160
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   24
         Top             =   960
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         Left            =   1200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   240
         Width           =   5535
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   600
         Width           =   5535
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         Left            =   1200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   960
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Acta Nro.:"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   26
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Tag V.S.:"
         Height          =   255
         Index           =   3
         Left            =   4200
         TabIndex        =   23
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   10
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   9
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Nro. Interno:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   8
         Top             =   960
         Width           =   1095
      End
   End
   Begin VB.PictureBox CrystalReport1 
      Height          =   480
      Left            =   3720
      ScaleHeight     =   420
      ScaleWidth      =   1140
      TabIndex        =   27
      Top             =   0
      Width           =   1200
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   5640
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Seleccionar"
      Height          =   375
      Index           =   1
      Left            =   2640
      TabIndex        =   3
      Top             =   5520
      Width           =   2535
   End
   Begin VB.Frame Frame2 
      Caption         =   "Membrete a Imprimir"
      Height          =   1815
      Left            =   7200
      TabIndex        =   1
      Top             =   120
      Width           =   3015
      Begin VB.OptionButton Option1 
         Caption         =   "Villanueva y Asociados"
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   11
         Top             =   1080
         Width           =   2055
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Whole Consulting"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Value           =   -1  'True
         Width           =   1935
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   5520
      Width           =   2415
   End
End
Attribute VB_Name = "frmImpDesVS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private ValSeg As clsValSeg

Private Sub Combo1_Click(Index As Integer)
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Con la seleccion del Usuario se buscan los modelos
            Combo1(1).Clear
            Combo1(2).Clear
            Combo1(3).Clear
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
            Set ValSeg = New clsValSeg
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
            rst.Close
            Set rst = Nothing
        Case 3 ' Selecciona el ensayo
            Combo1(4).Clear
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
    End Select
End Sub

Private Sub Command1_Click(Index As Integer)
    Dim I As Integer
    Dim strUsu As String
    Dim strMod As String
    Dim strID As String
    Dim wdApp As Object
    Dim sngMin As Single
    Dim rst As Recordset
    sngMin = 100
    On Error GoTo ErrHandle
    Select Case Index
        Case 0 ' Imprimir
        Case 1
            If Combo1(4).Text <> "" Then
                Set rst = ValSeg.PrintRep(Combo1(4).Text)
                LoadList
            Else
                MsgBox "Debe completar los datos de busqueda", vbInformation + vbOKOnly, "Fatan datos"
            End If
        Case 2
            ValSeg.CleanFile
            LoadList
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

Private Sub Form_Load()
    Me.Height = 6495
    Me.Width = 10410
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = (frmInicio.ScaleHeight - Me.Height) / 2
    Dim rst As DAO.Recordset
    Set Empresa = New clsEmpresa
'    Set Modelo = New clsModelo
'    Set MemCalc = New clsMemCalc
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
    rst.Close
    Set rst = Nothing
    LoadList
End Sub

Private Sub LoadList()
    Dim I As Integer
    Dim J As Integer
    Dim lngInd As Long
    Dim lngIndex() As Long
    Dim strUsu As String
    Dim strMod As String
    Dim strID As String
    Dim strAct As Date
    Dim rst As DAO.Recordset
    Set ValSeg = New clsValSeg
    Set rst = ValSeg.GetListRep
    With rst
        List1(0).Clear
        List1(1).Clear
        List1(2).Clear
        List1(3).Clear
        If Not .EOF And Not .BOF Then
            Debug.Print rst.RecordCount
            Do Until .EOF
                List1(0).AddItem !Usuario
                List1(1).AddItem !Modelo
                List1(2).AddItem !IDApa
                List1(3).AddItem !Tag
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
                    'lngInd
                    lngIndex(I) = lngIndex(I) + 1
                    lngIndex(J) = J - 1
                End If
            Next J
        Next I
        For I = 0 To List1(2).ListCount - 1
            List1(2).ItemData(I) = lngIndex(I)
        Next
    End If
    Combo1(1).Clear
    Combo1(2).Clear
    Combo1(3).Clear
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
End Sub

