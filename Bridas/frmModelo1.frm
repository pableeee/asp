VERSION 5.00
Begin VB.Form frmModelo1 
   Caption         =   "Modelos"
   ClientHeight    =   6240
   ClientLeft      =   1065
   ClientTop       =   1350
   ClientWidth     =   9690
   Icon            =   "frmModelo1.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6240
   ScaleWidth      =   9690
   Begin VB.Frame Frame2 
      Caption         =   "Identificación de la Brida"
      Height          =   3495
      Left            =   120
      TabIndex        =   11
      Top             =   2160
      Width           =   9495
      Begin VB.TextBox Text1 
         Height          =   315
         Left            =   1440
         TabIndex        =   16
         Top             =   720
         Width           =   4455
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Left            =   1440
         TabIndex        =   14
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Función:"
         Height          =   315
         Index           =   5
         Left            =   360
         TabIndex        =   17
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Brida Nº:"
         Height          =   315
         Index           =   4
         Left            =   360
         TabIndex        =   15
         Top             =   360
         Width           =   1215
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   375
      Index           =   3
      Left            =   6000
      TabIndex        =   5
      Top             =   5760
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   4080
      TabIndex        =   4
      Top             =   5760
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2160
      TabIndex        =   3
      Top             =   5760
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Calcular"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   5760
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos Generales del Modelo"
      Height          =   1935
      Index           =   0
      Left            =   120
      TabIndex        =   6
      Top             =   120
      Width           =   9495
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmModelo1.frx":0442
         Left            =   960
         List            =   "frmModelo1.frx":0444
         Sorted          =   -1  'True
         TabIndex        =   0
         Top             =   360
         Width           =   4935
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmModelo1.frx":0446
         Left            =   960
         List            =   "frmModelo1.frx":0448
         TabIndex        =   1
         Top             =   720
         Width           =   4935
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   4800
         TabIndex        =   13
         Top             =   1440
         Width           =   1095
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   4800
         TabIndex        =   12
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label1 
         Caption         =   "Presión Máx. Adm.:"
         Height          =   255
         Index           =   2
         Left            =   3240
         TabIndex        =   10
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Temp. Máx. Consid.:"
         Height          =   255
         Index           =   3
         Left            =   3240
         TabIndex        =   9
         Top             =   1440
         Width           =   1455
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   0
         Left            =   240
         TabIndex        =   8
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario:"
         Height          =   315
         Index           =   1
         Left            =   240
         TabIndex        =   7
         Top             =   360
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmModelo1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim blnChange As Boolean
Private Usuario1 As clsUsuario1
Private Modelo1 As clsModelo1
Private Brida1 As clsBrida1

Private Sub Combo1_Click(Index As Integer)
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0
            'FormClear
            ModLoad
        Case 1
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" Then
                Set rst = Brida1.GetList(Combo1(0).Text, Combo1(1).Text)
                With rst
                    FormFill
                    If .EOF And .BOF Then
                    Else
                        Combo2.Clear
                        Do Until .EOF
                            Combo2.AddItem !BridaNro
                            .MoveNext
                        Loop
                    End If
                End With
            End If
    End Select
End Sub

Private Sub Combo2_Click()
    Dim rst As DAO.Recordset
    Set rst = Brida1.GetListFun(Combo1(0).Text, Combo1(1).Text, Combo2.Text)
    Text1.Text = rst!Funcion
    
End Sub

Private Sub Command1_Click(Index As Integer)
    Dim strConfig As String
    Dim strMod As String
    Dim I As Integer
    On Error GoTo ErrHandle
    Select Case Index
        Case 0 ' Calcular
            frmBridas1.Show vbModal
        Case 1 ' Cancel
'            FormFill
        Case 2 ' Delete
'            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" Then
'                Modelo.Delete Combo1(0).Text, Combo1(1).Text
'            End If
        Case 3 ' Unload
            If blnChange = True Then
                If MsgBox("Desea guardar el modelo antes de cerrar? ", vbInformation + vbOKCancel, "Guardar Modelo") = vbOK Then
                End If
            End If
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
    Me.Height = 6750
    Me.Width = 8025
    Me.Left = 1000
    Me.Top = 1000
    Dim rst As DAO.Recordset
    blnChange = False
    Set Usuario1 = New clsUsuario1
    Set rst = Usuario1.GetList
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(0).AddItem !Empresa
                .MoveNext
            Loop
        End If
    End With
    Set Brida1 = New clsBrida1
    rst.Close
    Set rst = Nothing
End Sub

Private Sub FormClear()
    Label2(0).Caption = ""
    Label2(1).Caption = ""
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim J As Integer
    Dim rst As DAO.Recordset
    Set Modelo1 = New clsModelo1
    Set rst = Modelo1.GetData(Combo1(0).Text, Combo1(1).Text)
    FormClear
    With rst
        If !PresionMaxAdm <> 0 Then Label2(0).Caption = Format(!PresionMaxAdm * 14.2233, "0.0") Else Label2(0).Caption = ""
        If !TempMaxAdm <> 0 Then Label2(1).Caption = Format(!TempMaxAdm * 9 / 5 + 32, "0") Else Label2(1).Caption = ""
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub ModLoad()
    Dim rst As DAO.Recordset
    'FormClear
    Set Modelo1 = New clsModelo1
    Set rst = Modelo1.GetList(Combo1(0).Text)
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



