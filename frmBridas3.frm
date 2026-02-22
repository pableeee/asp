VERSION 5.00
Begin VB.Form frmBridas3 
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   300
   ClientWidth     =   7905
   Icon            =   "frmBridas3.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6345
   ScaleWidth      =   7905
   Visible         =   0   'False
   Begin VB.Frame Frame1 
      Caption         =   "Selección de Bulones"
      Height          =   3975
      Index           =   6
      Left            =   4200
      TabIndex        =   18
      Tag             =   "98"
      Top             =   1800
      Width           =   3615
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   2
         ItemData        =   "frmBridas3.frx":0442
         Left            =   2040
         List            =   "frmBridas3.frx":0464
         Style           =   2  'Dropdown List
         TabIndex        =   34
         Top             =   2160
         Width           =   975
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   1
         ItemData        =   "frmBridas3.frx":048E
         Left            =   2040
         List            =   "frmBridas3.frx":04C5
         Style           =   2  'Dropdown List
         TabIndex        =   33
         Top             =   1440
         Width           =   975
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         Index           =   0
         ItemData        =   "frmBridas3.frx":052B
         Left            =   1560
         List            =   "frmBridas3.frx":0535
         Style           =   2  'Dropdown List
         TabIndex        =   32
         Top             =   1080
         Width           =   1455
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   2040
         TabIndex        =   36
         Tag             =   "105"
         Top             =   2520
         Width           =   975
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   2040
         TabIndex        =   35
         Tag             =   "105"
         Top             =   1800
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Area Total (sq.in.):"
         Height          =   255
         Index           =   29
         Left            =   240
         TabIndex        =   27
         Tag             =   "108"
         Top             =   2520
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Cantidad de Bulones:"
         Height          =   255
         Index           =   28
         Left            =   240
         TabIndex        =   26
         Tag             =   "106"
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Area Nucleo (sq.in.):"
         Height          =   255
         Index           =   27
         Left            =   240
         TabIndex        =   25
         Tag             =   "104"
         Top             =   1800
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Medida:"
         Height          =   255
         Index           =   26
         Left            =   240
         TabIndex        =   24
         Tag             =   "102"
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Tipo de Rosca:"
         Height          =   255
         Index           =   61
         Left            =   240
         TabIndex        =   19
         Tag             =   "99"
         Top             =   1080
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cargas y Areas Requeridas"
      Height          =   3975
      Index           =   5
      Left            =   120
      TabIndex        =   4
      Tag             =   "83"
      Top             =   1800
      Width           =   3975
      Begin VB.Line Line2 
         Tag             =   "95"
         X1              =   240
         X2              =   3480
         Y1              =   2760
         Y2              =   2760
      End
      Begin VB.Line Line1 
         Tag             =   "89"
         X1              =   240
         X2              =   3480
         Y1              =   1560
         Y2              =   1560
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Wm2 Corregido: "
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   30
         Left            =   240
         TabIndex        =   29
         Tag             =   "96"
         Top             =   3240
         Width           =   1695
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   2160
         TabIndex        =   28
         Tag             =   "97"
         Top             =   3240
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   2640
         TabIndex        =   23
         Tag             =   "94"
         Top             =   2160
         Width           =   735
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   2640
         TabIndex        =   22
         Tag             =   "88"
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   840
         TabIndex        =   21
         Tag             =   "92"
         Top             =   2160
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   840
         TabIndex        =   20
         Tag             =   "86"
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Am2:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   37
         Left            =   2160
         TabIndex        =   17
         Tag             =   "93"
         Top             =   2160
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Am1:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   34
         Left            =   2160
         TabIndex        =   16
         Tag             =   "87"
         Top             =   960
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Para Ajuste de Junta:"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   18
         Left            =   240
         TabIndex        =   15
         Tag             =   "90"
         Top             =   1800
         Width           =   3015
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Para Condiciones Operativas"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   17
         Left            =   240
         TabIndex        =   14
         Tag             =   "84"
         Top             =   600
         Width           =   3015
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Wm1 :"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   35
         Left            =   240
         TabIndex        =   8
         Tag             =   "85"
         Top             =   960
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Wm2: "
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   36
         Left            =   240
         TabIndex        =   7
         Tag             =   "91"
         Top             =   2160
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Identificación de la Brida"
      Height          =   1575
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Tag             =   "4"
      Top             =   120
      Width           =   7695
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   1680
         TabIndex        =   37
         Tag             =   "8"
         Top             =   1080
         Width           =   4335
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   6240
         TabIndex        =   31
         Tag             =   "11"
         Top             =   1080
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Función:"
         Height          =   255
         Index           =   1
         Left            =   600
         TabIndex        =   30
         Tag             =   "9"
         Top             =   1080
         Width           =   615
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1680
         TabIndex        =   13
         Tag             =   "8"
         Top             =   720
         Width           =   4335
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1680
         TabIndex        =   12
         Tag             =   "6"
         Top             =   360
         Width           =   4335
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Plano y Posición:"
         Height          =   252
         Index           =   54
         Left            =   840
         TabIndex        =   11
         Tag             =   "13"
         Top             =   2640
         Visible         =   0   'False
         Width           =   1332
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Función:"
         Height          =   252
         Index           =   53
         Left            =   840
         TabIndex        =   10
         Tag             =   "9"
         Top             =   1680
         Visible         =   0   'False
         Width           =   1332
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   52
         Left            =   600
         TabIndex        =   9
         Tag             =   "5"
         Top             =   360
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diámetro:"
         Height          =   252
         Index           =   58
         Left            =   840
         TabIndex        =   6
         Tag             =   "11"
         Top             =   2160
         Visible         =   0   'False
         Width           =   1332
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   57
         Left            =   600
         TabIndex        =   5
         Tag             =   "7"
         Top             =   720
         Width           =   615
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   372
      Index           =   2
      Left            =   6000
      TabIndex        =   2
      Tag             =   "3"
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Siguiente"
      Height          =   372
      Index           =   1
      Left            =   4080
      TabIndex        =   1
      Tag             =   "2"
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Anterior"
      Height          =   372
      Index           =   0
      Left            =   2160
      TabIndex        =   0
      Tag             =   "1"
      Top             =   5880
      Width           =   1812
   End
End
Attribute VB_Name = "frmBridas3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Brida As clsBrida
Private Bulon As clsBulon
Private P As Single ' Presion maxima admisible
Private G As Single
Private lngTC As Long ' Temperatura en ºC
Private m As Single
Private yo As Single
Private bo As Single
Private Sbd As Long
Private Sba As Long
Private Wm1 As Long
Private Wm2 As Long
Private W As Long
Private Am1 As Single
Private Am2 As Single
Private Ab As Single


Private Sub Combo3_Click(Index As Integer)
    Dim sngDia As Single
    Dim sngAre As Single
    Dim rst As Recordset
    Set Bulon = New clsBulon
    Select Case Index
        Case 0

        Case 1
            If Combo3(0).Text = "METRICA" Then
                Set rst = Bulon.GetData("METRICA", Combo3(1).Text)
                sngDia = rst!DiamNucleo
                Label5(0).Caption = Format(sngDia, "0.00")
            ElseIf Combo3(0).Text = "UNC" Then
                Set rst = Bulon.GetData("UNC", Combo3(1).Text)
                sngDia = rst!DiamNucleo
                Label5(0).Caption = Format(sngDia, "0.00")
            Else
                MsgBox "Seleccione el tipo de rosca", vbExclamation + vbOKOnly, "Tipo de Rosca"
            End If
        Case 2
            If Combo3(0).Text = "METRICA" Then

            ElseIf Combo3(0).Text = "UNC" Then
                Set rst = Bulon.GetData("UNC", Combo3(1).Text)
                sngAre = rst!RootArea
                Ab = sngAre * CLng(Combo3(2).Text)
                Label5(1).Caption = Format(Ab, "0.00")
                If Am1 >= Am2 Then
                    W = (Am1 + Ab) * Sba / 2
                Else
                    W = (Am2 + Ab) * Sba / 2
                End If
                Label4(4).Caption = Format(W, "0")
            Else
                MsgBox "Seleccione el tipo de rosca", vbExclamation + vbOKOnly, "Tipo de Rosca"
            End If
    End Select

End Sub

Private Sub Command1_Click(Index As Integer)
    Select Case Index
        Case 0
            Unload Me
        Case 1
            frmBridas4.Show vbModal
        Case 2
            Unload Me
            Unload frmBridas2
            Unload frmBridas1
    End Select
End Sub

Private Sub Form_Load()
    Dim strUsu As String
    Dim strMod As String
    Dim strFun As String
    Dim lngBri As Long
    Dim rst As DAO.Recordset
    Me.Height = 6855
    Me.Width = 8025
    Me.Left = frmBridas2.Left
    Me.Top = frmBridas2.Top
    strUsu = frmModelo.Combo1(0).Text
    strMod = frmModelo.Combo1(1).Text
    strFun = frmBridas1.Text4.Text
    Set Brida = New clsBrida
    Set Bulon = New clsBulon
    lngBri = frmBridas1.Label1(3).Caption
    Label1(0).Caption = strUsu
    Label1(1).Caption = strMod
    Label1(2).Caption = strFun
    Label1(3).Caption = lngBri
    P = CSng(frmModelo.Text1(0).Text) * 14.2233
    G = CSng(frmBridas1.Text1(3).Text)
    m = CSng(frmBridas2.Label3(0).Caption)
    yo = CSng(frmBridas2.Label3(1).Caption)
    bo = CSng(frmBridas2.Label3(2).Caption)
    Sbd = CLng(frmBridas2.Text2(5).Text)
    Sba = CLng(frmBridas2.Text2(4).Text)
    Wm1 = Brida.Wm1º(G, P, bo, m)
    Wm2 = Brida.Wm2º(G, bo, yo)
    Am1 = Brida.Am1º(Wm1, Sbd)
    Am2 = Brida.Am2º(Wm2, Sba)
    FormFill lngBri
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set Brida = Nothing
End Sub

Private Sub FormFill(ByVal lngBri As Long)
    Dim I As Integer
    If Label1(0).Caption <> "" And Label1(1).Caption <> "" Then
        Dim rst As DAO.Recordset
        Set Brida = New clsBrida
        Set rst = Brida.GetData(Label1(0).Caption, Label1(1).Caption, lngBri)
        With rst
            If .EOF And .BOF Then
                FormClear
            Else
                Label4(0).Caption = Format(Wm1, "0")
                Label4(1).Caption = Format(Wm2, "0")
                Label4(2).Caption = Format(Am1, "0.00")
                Label4(3).Caption = Format(Am2, "0.00")
                For I = 0 To Combo3(0).ListCount - 1
                    If Combo3(0).List(I) = !NormaBulon Then
                        Combo3(0).ListIndex = I
                    End If
                Next
                For I = 0 To Combo3(1).ListCount - 1
                    If Combo3(1).List(I) = !Medida Then
                        Combo3(1).ListIndex = I
                    End If
                Next
                For I = 0 To Combo3(2).ListCount - 1
                    If Combo3(2).List(I) = !Nb Then
                        Combo3(2).ListIndex = I
                    End If
                Next
            End If
            Label4(0).Caption = Format(Wm1, "0")
            Label4(2).Caption = Format(Am1, "0.00")
            Label4(1).Caption = Format(Wm2, "0")
            Label4(3).Caption = Format(Am2, "0.00")
        End With
    End If
'    rst.Close
'    Set rst = Nothing
End Sub
'
Private Sub FormClear()


End Sub
