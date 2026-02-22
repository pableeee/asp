VERSION 5.00
Begin VB.Form frmSelBulon 
   Caption         =   "Adopción de los Bulones"
   ClientHeight    =   5625
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7905
   Icon            =   "frmBulon.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5625
   ScaleWidth      =   7905
   Begin VB.Frame Frame2 
      Caption         =   "Cantidad de Bulones y Area Total Adoptada"
      Height          =   3135
      Left            =   120
      TabIndex        =   4
      Top             =   1920
      Width           =   7695
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmBulon.frx":0442
         Left            =   4680
         List            =   "frmBulon.frx":045E
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   960
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Area Total de Bulones (inch²):"
         Height          =   255
         Index           =   5
         Left            =   1680
         TabIndex        =   15
         Top             =   1320
         Width           =   2775
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   4680
         TabIndex        =   9
         Top             =   600
         Width           =   975
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   4680
         TabIndex        =   7
         Top             =   1320
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Area Unitaria del Bulon Elegido (inch²):"
         Height          =   255
         Index           =   4
         Left            =   1680
         TabIndex        =   6
         Top             =   600
         Width           =   2775
      End
      Begin VB.Label Label1 
         Caption         =   "Cantidad de Bulones:"
         Height          =   255
         Index           =   3
         Left            =   1680
         TabIndex        =   5
         Top             =   960
         Width           =   2055
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2040
      TabIndex        =   2
      Top             =   5160
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Aceptar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   1
      Top             =   5160
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Caption         =   "Selección del Bulón"
      Height          =   1695
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7695
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmBulon.frx":0480
         Left            =   4560
         List            =   "frmBulon.frx":0482
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   1080
         Width           =   975
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmBulon.frx":0484
         Left            =   2760
         List            =   "frmBulon.frx":0486
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   720
         Width           =   2775
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   4560
         TabIndex        =   13
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Area Mínima Requerida (inch²):"
         Height          =   255
         Index           =   1
         Left            =   1680
         TabIndex        =   12
         Top             =   360
         Width           =   2775
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Norma:"
         Height          =   255
         Index           =   0
         Left            =   1680
         TabIndex        =   8
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Medida:"
         Height          =   255
         Index           =   2
         Left            =   1680
         TabIndex        =   3
         Top             =   1080
         Width           =   855
      End
   End
End
Attribute VB_Name = "frmSelBulon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Bulon As clsBulon

Private Sub Combo1_Click(Index As Integer)
    Dim rst As DAO.Recordset
    Dim strNor As String
    Select Case Index
        Case 0
            Combo1(1).Clear
            Label2(1).Caption = ""
            Label2(1).Caption = ""
            Combo1(2).ListIndex = -1
            strNor = Combo1(0).Text
            Set rst = Bulon.GetListDen(strNor)
            With rst
                Do Until .EOF
                    Combo1(1).AddItem !Denominacion
                    .MoveNext
                Loop
            End With
            rst.Close
            Set rst = Nothing
        Case 1
            FormFill Combo1(0).Text, Combo1(1).Text
        Case 2
            If Combo1(2).Text <> "" Then
                Label2(2).Caption = Format(CSng(Label2(1).Caption) * CLng(Combo1(2).Text), "0.00")
            End If
    End Select
End Sub

Private Sub Command1_Click(Index As Integer)
    Select Case Index
        Case 0
            If Label2(1).Caption <> "" And Label2(2).Caption <> "" Then
                Me.Hide
            Else
                MsgBox "Debe adoptar el Area Total de Bulones", vbExclamation + vbOKOnly, "Selección de Bulones"
                Exit Sub
            End If
        Case 1
'            Label2(0).Caption = ""
'            Label2(1).Caption = ""
'            Label2(3).Caption = ""
'            Me.Hide
    End Select
End Sub

Private Sub Form_Load()
    Dim I As Integer
    Dim rst As DAO.Recordset
    Me.Left = frmModelo.Left + 660
    Me.Top = frmModelo.Top + 660
    Set Bulon = New clsBulon
    Set rst = Bulon.GetListNor
    With rst
        Do Until .EOF
            Combo1(0).AddItem !Norma
            .MoveNext
        Loop
    End With
    Label2(0).Caption = frmBridas.Label4(3).Caption
    'FormFill
End Sub

Private Sub FormFill(strNor As String, strDen As String)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Set rst = Bulon.GetData(strNor, strDen)
    With rst
        Label2(1).Caption = Format(!RootArea, "0.000")
        If Combo1(2).Text <> "" Then
            Label2(2).Caption = Format(CSng(Label2(1).Caption) * CLng(Combo1(2).Text), "0.00")
        Else
            Label2(2).Caption = ""
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub
