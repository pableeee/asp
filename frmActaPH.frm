VERSION 5.00
Begin VB.Form frmActaPH 
   Caption         =   "Asistente de Impresión de Actas de Prueba Hidráulica"
   ClientHeight    =   5985
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8760
   Icon            =   "frmActaPH.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5985
   ScaleWidth      =   8760
   Begin VB.Frame Frame3 
      Caption         =   "Recipientes Seleccionados"
      Height          =   3375
      Left            =   120
      TabIndex        =   15
      Top             =   2040
      Width           =   8535
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   3
         ItemData        =   "frmActaPH.frx":0442
         Left            =   7560
         List            =   "frmActaPH.frx":0444
         TabIndex        =   19
         Top             =   720
         Width           =   855
      End
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   2
         ItemData        =   "frmActaPH.frx":0446
         Left            =   6600
         List            =   "frmActaPH.frx":0448
         TabIndex        =   18
         Top             =   720
         Width           =   855
      End
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   1
         ItemData        =   "frmActaPH.frx":044A
         Left            =   3360
         List            =   "frmActaPH.frx":044C
         TabIndex        =   17
         Top             =   720
         Width           =   3135
      End
      Begin VB.ListBox List1 
         Height          =   2400
         Index           =   0
         ItemData        =   "frmActaPH.frx":044E
         Left            =   120
         List            =   "frmActaPH.frx":0450
         TabIndex        =   16
         Top             =   720
         Width           =   3135
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00800000&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Fecha"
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
         Left            =   7560
         TabIndex        =   23
         Top             =   360
         Width           =   855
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
         Index           =   2
         Left            =   6600
         TabIndex        =   22
         Top             =   360
         Width           =   855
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
         Left            =   3360
         TabIndex        =   21
         Top             =   360
         Width           =   3135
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
         Width           =   3135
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
      TabIndex        =   8
      Top             =   5520
      Width           =   2055
   End
   Begin VB.Frame Frame2 
      Caption         =   "Membrete a Imprimir"
      Height          =   1695
      Index           =   0
      Left            =   6000
      TabIndex        =   6
      Top             =   240
      Width           =   2655
      Begin VB.OptionButton Option1 
         Caption         =   "Whole Consulting"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   24
         Top             =   480
         Value           =   -1  'True
         Width           =   2175
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Villanueva y Asociados"
         Height          =   375
         Index           =   1
         Left            =   240
         TabIndex        =   7
         Top             =   960
         Width           =   2175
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
         Left            =   1200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1320
         Width           =   1455
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         Left            =   1200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   9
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
      Begin VB.Label Label1 
         Caption         =   "Acta Nro.:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   12
         Top             =   1320
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Nro. Interno:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   10
         Top             =   960
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   3
         Top             =   240
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   2
         Top             =   600
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmActaPH"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private PruebaH As clsPruebaH

Private Sub Form_Load()
    Me.Height = 6495
    Me.Width = 8880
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
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Selecciona el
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
        Case 1 ' Selecciona el Modelo
            Combo1(2).Clear
            Combo1(3).Clear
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
    End Select
End Sub


Private Sub Command1_Click(Index As Integer)
    Dim I As Integer
    Dim strConfig As String
    Dim strCod As String
    Dim rst As Recordset
    Dim wdApp As Object
    Dim strUsu As String
    Dim strMod As String
    Dim strID As String
    Dim dteFec As Date
    Dim strSQL As String
'    On Error GoTo ErrHandle
    Select Case Index
        Case 0
            Set wdApp = CreateObject("Word.application")
            wdApp.Visible = True
            ChangeFileOpenDirectory "C:\Hugo Ducó\Spa\Visual Basic\Recipientes Final\Reportes\V&A\Medicion de Espesores\"
            Documents.Open FileName:="PruebaHV12.doc"
            For I = 0 To List1(0).ListCount - 1
                strUsu = List1(0).List(I)
                strMod = List1(1).List(I)
                strID = List1(2).List(I)
                dteFec = CDate(List1(3).List(I))
                strSQL = strSQL & "SELECT PruebaH.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Capacidad,Modelos.Config,Envolvente.DiamEnvol,Envolvente.LongEnvol "
                strSQL = strSQL & "FROM PruebaH,Modelos,Envolvente "
                strSQL = strSQL & "WHERE PruebaH.Usuario=" & strUsu & " AND PruebaH.Modelo=" & strMod & " AND PruebaH.IDInterno=" & strID & " AND PruebaH.FechaMed= " & dteFec & ""
                strSQL = strSQL & " AND Modelos.Usuario=" & strUsu & " AND Modelos.Modelo=" & strMod & " AND Modelos.IDInterno=" & strID & " AND Envolvente.Usuario= " & strUsu & " AND Envolvente.Modelo=" & strMod
                ActiveDocument.MailMerge.OpenDataSource Name:= _
                    "C:\Hugo Ducó\Spa\Visual Basic\Recipientes Final\Recipientes a Presion2.mdb", _
                    Connection:="QUERY GetDataREP", _
                    SQLStatement:=strSQL, SQLStatement1:=""
                With ActiveDocument.MailMerge
                    .Destination = wdSendToNewDocument
                    .MailAsAttachment = False
                    .MailAddressFieldName = ""
                    .MailSubject = ""
                    .SuppressBlankLines = True
                    With .DataSource
                        .FirstRecord = wdDefaultFirstRecord
                        .LastRecord = wdDefaultLastRecord
                    End With
                    .Execute Pause:=True
                End With
                Windows("PruebaHV12").Activate
                Windows("Cartas modelo1").Activate
            Next
        Case 1
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" And Combo1(3).Text <> "" Then
                Set rst = PruebaH.GetData(Combo1(3).Text)
                With rst
                    If Not .EOF And Not .BOF Then
                        strUsu = !Usuario
                        strMod = !Modelo
                        strID = !IDInterno
                    Else
                        MsgBox "El acta no tiene cargado el modelo"
                    End If
                End With
                Set rst = PruebaH.PrintRep(Combo1(3).Text)
                LoadList
            Else
                MsgBox "Debe completar los datos de busqueda", vbInformation + vbOKOnly, "Fatan datos"
            End If
        Case 2 'Limpiar Archivo
            PruebaH.CleanFile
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
    Dim strAct As Date
    Dim rst As DAO.Recordset
    Set PruebaH = New clsPruebaH
    Set rst = PruebaH.GetListRep
    With rst
        Debug.Print rst.RecordCount
        List1(0).Clear
        List1(1).Clear
        List1(2).Clear
        List1(3).Clear
        If Not .EOF And Not .BOF Then
            Do Until .EOF
                List1(0).AddItem !Usuario
                List1(1).AddItem !Modelo
                List1(2).AddItem !IDInterno
                List1(3).AddItem !NroActa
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
End Sub

Private Sub Setlist(lstCon As Control)
    Dim I As Integer
    Static lngPrev As Long
    Dim lngTop As Long
    lngTop = lstCon.TopIndex
    If lngTop <> lngPrev Then
        For I = 0 To 3
            List1(I).TopIndex = lngTop
        Next I
        lngPrev = lngTop
    End If
    For I = 0 To 3
        List1(I).ListIndex = lstCon.ListIndex
    Next I
End Sub

Private Sub List1_Click(Index As Integer)
    Setlist List1(Index)
End Sub
