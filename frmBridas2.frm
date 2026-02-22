VERSION 5.00
Begin VB.Form frmBridas2 
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   300
   ClientWidth     =   7905
   Icon            =   "frmBridas2.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6345
   ScaleWidth      =   7905
   Visible         =   0   'False
   Begin VB.Frame Frame1 
      Caption         =   "Materiales y Tensiones Admisibles"
      Height          =   3975
      Index           =   3
      Left            =   120
      TabIndex        =   27
      Tag             =   "47"
      Top             =   1800
      Width           =   3975
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   2
         Left            =   3480
         TabIndex        =   39
         Tag             =   "64"
         Top             =   2040
         Width           =   375
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   1
         Left            =   3480
         TabIndex        =   38
         Tag             =   "57"
         Top             =   1320
         Width           =   375
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   840
         TabIndex        =   37
         Tag             =   "52"
         Top             =   960
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   2520
         TabIndex        =   36
         Tag             =   "54"
         Top             =   960
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   840
         TabIndex        =   35
         Tag             =   "59"
         Top             =   1680
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   2520
         TabIndex        =   34
         Tag             =   "61"
         Top             =   1680
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   4
         Left            =   840
         TabIndex        =   33
         Tag             =   "66"
         Top             =   2400
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   5
         Left            =   2520
         TabIndex        =   32
         Tag             =   "68"
         Top             =   2400
         Width           =   855
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   0
         Left            =   3480
         TabIndex        =   31
         Tag             =   "50"
         Top             =   600
         Width           =   375
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmBridas2.frx":0442
         Left            =   1680
         List            =   "frmBridas2.frx":0444
         Style           =   2  'Dropdown List
         TabIndex        =   30
         Tag             =   "49"
         Top             =   600
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   29
         Tag             =   "56"
         Top             =   1320
         Width           =   1695
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   28
         Tag             =   "63"
         Top             =   2040
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Material de la Brida:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   48
         Tag             =   "48"
         Top             =   600
         Width           =   1455
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Material de Bulones:"
         Height          =   255
         Index           =   4
         Left            =   120
         TabIndex        =   47
         Tag             =   "62"
         Top             =   2040
         Width           =   1455
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Material de Cuello:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   46
         Tag             =   "55"
         Top             =   1320
         Width           =   1455
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sfa:"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   45
         Tag             =   "51"
         Top             =   960
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sna :"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   44
         Tag             =   "58"
         Top             =   1680
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sba:"
         Height          =   255
         Index           =   8
         Left            =   120
         TabIndex        =   43
         Tag             =   "65"
         Top             =   2400
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sfd :"
         Height          =   255
         Index           =   9
         Left            =   2040
         TabIndex        =   42
         Tag             =   "53"
         Top             =   960
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Sbd:"
         Height          =   255
         Index           =   10
         Left            =   2040
         TabIndex        =   41
         Tag             =   "67"
         Top             =   2400
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Snd :"
         Height          =   255
         Index           =   11
         Left            =   2040
         TabIndex        =   40
         Tag             =   "60"
         Top             =   1680
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo y Ajuste de Junta"
      Height          =   3975
      Index           =   4
      Left            =   4200
      TabIndex        =   4
      Tag             =   "69"
      Top             =   1800
      Width           =   3615
      Begin VB.TextBox Text5 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   1080
         TabIndex        =   24
         Top             =   2280
         Width           =   975
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   1200
         Width           =   1455
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         Left            =   1080
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   840
         Width           =   2295
      End
      Begin VB.CommandButton Command4 
         Caption         =   "..."
         Height          =   255
         Left            =   2280
         TabIndex        =   14
         Tag             =   "76"
         Top             =   2280
         Width           =   255
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1080
         TabIndex        =   26
         Tag             =   "75"
         Top             =   1920
         Width           =   975
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1080
         TabIndex        =   25
         Tag             =   "75"
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "N (in):"
         Height          =   255
         Index           =   63
         Left            =   120
         TabIndex        =   21
         Tag             =   "79"
         Top             =   2280
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Espesor:"
         Height          =   255
         Index           =   62
         Left            =   120
         TabIndex        =   20
         Tag             =   "72"
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Material::"
         Height          =   255
         Index           =   59
         Left            =   120
         TabIndex        =   19
         Tag             =   "70"
         Top             =   840
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "b (in):"
         Height          =   255
         Index           =   14
         Left            =   120
         TabIndex        =   16
         Tag             =   "81"
         Top             =   2640
         Width           =   855
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   1080
         TabIndex        =   15
         Tag             =   "75"
         Top             =   2640
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "y (psi):"
         Height          =   255
         Index           =   15
         Left            =   120
         TabIndex        =   8
         Tag             =   "77"
         Top             =   1920
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Factor m:"
         Height          =   255
         Index           =   16
         Left            =   120
         TabIndex        =   7
         Tag             =   "74"
         Top             =   1560
         Width           =   855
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
         TabIndex        =   49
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
         TabIndex        =   18
         Tag             =   "11"
         Top             =   1080
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Función:"
         Height          =   255
         Index           =   1
         Left            =   600
         TabIndex        =   17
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
Attribute VB_Name = "frmBridas2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Brida As clsBrida
Private Junta As clsJunta
Private Acero As clsAcero
Private Bulon As clsBulon
Private strSketch(21) As String
Private strPicture As String
Private lngIndex As Double
Private sngP As Single ' Presion maxima admisible
Private lngTC As Long ' Temperatura en ºC

Private Sub Combo2_Click(Index As Integer)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0
            Combo2(1).Clear
            Label3(0).Caption = ""
            Label3(1).Caption = ""
            Label3(2).Caption = ""
            Text5.Text = ""
            If Combo2(0).Text <> "" Then
                Set rst = Junta.GetListEsp(Combo2(0).Text)
                With rst
                    Do Until .EOF
                        Combo2(1).AddItem !EspJta
                        .MoveNext
                    Loop
                End With
                rst.Close
                Set rst = Nothing
            End If
        Case 1
            Label3(0).Caption = ""
            Label3(1).Caption = ""
            Label3(2).Caption = ""
            Text5.Text = ""
            Set rst = Junta.GetData(Combo2(0).Text, Combo2(1).Text)
            With rst
                Label3(0).Caption = Format(!m, "0.00")
                Label3(1).Caption = Format(!Y * 145, "0")
            End With
    End Select
End Sub

Private Sub Command1_Click(Index As Integer)
    Select Case Index
        Case 0
            Unload Me
        Case 1
            frmBridas3.Show vbModal
        Case 2
            Unload Me
            Unload frmBridas1
    End Select
End Sub

Private Sub Command3_Click(Index As Integer)
    Dim lngTF As Long
    Dim strAce As String
    Select Case Index
        Case 0 ' Material de Brida
            strAce = Combo1(0).Text
            lngTF = lngTC * 1.8 + 32
            Text2(0).Text = Format(Acero.TensionAdm(lngTF, strAce), "0")
            Text2(1).Text = Format(Acero.TensionAdm(lngTF, strAce), "0")
        Case 1 ' Material de Cuello
            strAce = Combo1(1).Text
            lngTF = lngTC * 1.8 + 32
            Text2(2).Text = Format(Acero.TensionAdm(lngTF, strAce), "0")
            Text2(3).Text = Format(Acero.TensionAdm(lngTF, strAce), "0")
        Case 2 ' Material de Esparragos
            strAce = Combo1(2).Text
            lngTF = lngTC * 1.8 + 32
            Text2(4).Text = Format(Acero.TensionAdm(lngTF, strAce), "0")
            Text2(5).Text = Format(Acero.TensionAdm(lngTF, strAce), "0")
    End Select
End Sub
'
Private Sub Command4_Click()
    Dim N As Single
    Dim bo As Single
    Dim Wo As Single
    Dim T As Single
    If IsNumeric(Text5.Text) Then
        N = CSng(Text5.Text)
        If N <= 0.5 Then
            bo = N / 2
        Else
            bo = 0.5 * (N / 2) ^ 0.5
        End If
        Label3(2).Caption = Format(bo, "0.000")
    Else
        MsgBox "Debe ingresar el Ancho N de Junta", vbInformation + vbOKOnly, "Falta Ancho de Junta"
        Exit Sub
    End If
End Sub
'
Private Sub Form_Load()
    Dim strUsu As String
    Dim strMod As String
    Dim strFun As String
    Dim lngBri As String
    Dim rst As DAO.Recordset
    Me.Height = 6855
    Me.Width = 8025
    Me.Left = frmBridas1.Left
    Me.Top = frmBridas1.Top
    strUsu = frmModelo.Combo1(0).Text
    strMod = frmModelo.Combo1(1).Text
    strFun = frmBridas1.Text4.Text
    lngBri = frmBridas1.Label1(3).Caption
    Label1(0).Caption = strUsu
    Label1(1).Caption = strMod
    Label1(2).Caption = strFun
    Label1(3).Caption = lngBri
    Set Acero = New clsAcero
    Set rst = Acero.GetListASTM
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(0).AddItem !Acero
                Combo1(1).AddItem !Acero
                Combo1(2).AddItem !Acero
                .MoveNext
            Loop
        End If
    End With
    Set Junta = New clsJunta
    Set rst = Junta.GetList
    With rst
        Do Until .EOF
            Combo2(0).AddItem !Tipo
            .MoveNext
        Loop
    End With
    rst.Close
    Set rst = Nothing
    Set Brida = New clsBrida
    FormFill lngBri
End Sub
'
Private Sub Form_Unload(Cancel As Integer)
    Set Brida = Nothing
End Sub

Private Sub Text2_GotFocus(Index As Integer)
    SendKeys "{End}+{Home}"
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
                For I = 0 To Combo1(0).ListCount - 1
                    If Combo1(0).List(I) = !MaterBrida Then
                        Combo1(0).ListIndex = I
                    End If
                Next
                Text2(0).Text = !Sf
                Text2(1).Text = !Sf
                For I = 0 To Combo1(1).ListCount - 1
                    If Combo1(1).List(I) = !MaterCuello Then
                        Combo1(1).ListIndex = I
                    End If
                Next
                Text2(2).Text = !Sn
                Text2(3).Text = !Sn
                For I = 0 To Combo1(2).ListCount - 1
                    If Combo1(2).List(I) = !MaterBulon Then
                        Combo1(2).ListIndex = I
                    End If
                Next
                Text2(4).Text = !Sba
                Text2(5).Text = !Sbd
                For I = 0 To Combo2(0).ListCount - 1
                    If Combo2(0).List(I) = !MaterJta Then
                        Combo2(0).ListIndex = I
                    End If
                Next
                For I = 0 To Combo2(1).ListCount - 1
                    If Combo2(1).List(I) = !ClaseJta Then
                        Combo2(1).ListIndex = I
                    End If
                Next
                Label3(0).Caption = Format(!m, "0.00")
                Label3(1).Caption = Format(!yo, "0")
                Text5.Text = Format(!N, "0.000")
                Label3(2).Caption = Format(!bo, "0.000")
            End If
        End With
    End If
'    rst.Close
'    Set rst = Nothing
End Sub
'
Private Sub FormClear()


End Sub
