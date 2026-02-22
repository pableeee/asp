VERSION 5.00
Begin VB.Form frmJunta1 
   Caption         =   "Selección de Junta"
   ClientHeight    =   5625
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7905
   Icon            =   "frmJunta1.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5625
   ScaleWidth      =   7905
   Begin VB.Frame Frame1 
      Caption         =   "Determinación del Factor m y la Tensión de Asiento"
      Height          =   3735
      Index           =   1
      Left            =   120
      TabIndex        =   7
      Top             =   1320
      Width           =   7695
      Begin VB.CommandButton Command3 
         Caption         =   "inch"
         Height          =   255
         Index           =   2
         Left            =   6840
         TabIndex        =   28
         Top             =   2400
         Width           =   735
      End
      Begin VB.CommandButton Command3 
         Caption         =   "inch"
         Height          =   255
         Index           =   1
         Left            =   6840
         TabIndex        =   27
         Top             =   2040
         Width           =   735
      End
      Begin VB.CommandButton Command3 
         Caption         =   "inch"
         Height          =   255
         Index           =   0
         Left            =   6840
         TabIndex        =   26
         Top             =   1680
         Width           =   735
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Calcular"
         Enabled         =   0   'False
         Height          =   375
         Left            =   5760
         TabIndex        =   25
         Top             =   3240
         Width           =   1695
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         ItemData        =   "frmJunta1.frx":0442
         Left            =   1920
         List            =   "frmJunta1.frx":0444
         Style           =   2  'Dropdown List
         TabIndex        =   23
         Top             =   1440
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   0
         Left            =   5880
         TabIndex        =   10
         Tag             =   "81"
         Top             =   1680
         Width           =   852
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   1
         Left            =   5880
         TabIndex        =   9
         Tag             =   "83"
         Top             =   2040
         Visible         =   0   'False
         Width           =   852
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   5880
         TabIndex        =   8
         Tag             =   "85"
         Top             =   2400
         Visible         =   0   'False
         Width           =   852
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Facing Sketch:"
         Height          =   255
         Index           =   0
         Left            =   480
         TabIndex        =   24
         Tag             =   "76"
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1695
         Left            =   360
         Stretch         =   -1  'True
         Top             =   1920
         Width           =   3255
      End
      Begin VB.Label lblEtiqueta 
         Alignment       =   2  'Center
         Caption         =   "Grafico de Tabla 2-5.2: "
         Height          =   255
         Index           =   13
         Left            =   360
         TabIndex        =   22
         Tag             =   "78"
         Top             =   360
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Columna:"
         Height          =   255
         Index           =   14
         Left            =   480
         TabIndex        =   21
         Tag             =   "76"
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Tensión del Asiento y:"
         Height          =   255
         Index           =   15
         Left            =   4800
         TabIndex        =   20
         Tag             =   "74"
         Top             =   960
         Width           =   1695
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Factor m:"
         Height          =   255
         Index           =   16
         Left            =   4800
         TabIndex        =   19
         Tag             =   "72"
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   6600
         TabIndex        =   18
         Tag             =   "73"
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   6600
         TabIndex        =   17
         Tag             =   "75"
         Top             =   960
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Ancho de Junta N:"
         Height          =   255
         Index           =   12
         Left            =   3840
         TabIndex        =   16
         Tag             =   "80"
         Top             =   1680
         Width           =   1815
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Ancho de Contacto W:"
         Height          =   255
         Index           =   26
         Left            =   3840
         TabIndex        =   15
         Tag             =   "82"
         Top             =   2040
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Espesor de Junta T:"
         Height          =   255
         Index           =   27
         Left            =   3840
         TabIndex        =   14
         Tag             =   "84"
         Top             =   2400
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Ancho Efectivo de Junta b:"
         Height          =   255
         Index           =   29
         Left            =   3840
         TabIndex        =   13
         Tag             =   "88"
         Top             =   2760
         Width           =   2055
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   1920
         TabIndex        =   12
         Tag             =   "77"
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   5880
         TabIndex        =   11
         Tag             =   "87"
         Top             =   2760
         Width           =   855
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
      Caption         =   "Material de la Junta y Clasificación"
      Height          =   1095
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7695
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmJunta1.frx":0446
         Left            =   5280
         List            =   "frmJunta1.frx":0448
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   600
         Width           =   1335
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmJunta1.frx":044A
         Left            =   2160
         List            =   "frmJunta1.frx":044C
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   240
         Width           =   4455
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor (mm):"
         Height          =   255
         Index           =   17
         Left            =   3720
         TabIndex        =   5
         Tag             =   "70"
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Tipo:"
         Height          =   255
         Index           =   18
         Left            =   1200
         TabIndex        =   4
         Tag             =   "68"
         Top             =   240
         Width           =   1095
      End
   End
End
Attribute VB_Name = "frmJunta1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strPic As String
Private Junta1 As clsJunta1

Private Sub Combo1_Click(Index As Integer)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0
            Combo1(1).Clear
            Combo2.Clear
            Label2(0).Caption = ""
            Label2(1).Caption = ""
            Label2(2).Caption = ""
            Label2(3).Caption = ""
            Text2(0).Text = ""
            Text2(1).Text = ""
            Text2(2).Text = ""
            Command2.Enabled = False
            If Combo1(0).Text <> "" Then
                Set rst = Junta.GetListEsp(Combo1(0).Text)
                With rst
                    Do Until .EOF
                        Combo1(1).AddItem !EspJta
                        .MoveNext
                    Loop
                End With
                rst.Close
                Set rst = Nothing
            End If
        Case 1
            Combo2.Clear
            Label2(0).Caption = ""
            Label2(1).Caption = ""
            Label2(2).Caption = ""
            Label2(3).Caption = ""
            Text2(0).Text = ""
            Text2(1).Text = ""
            Text2(2).Text = ""
            Command2.Enabled = False
            Set rst = Junta.GetData(Combo1(0).Text, Combo1(1).Text)
            With rst
                Label2(0).Caption = Format(!m, "0.00")
                Label2(1).Caption = Format(!Y * 145, "0")
                Label2(2).Caption = !Columna & ""
                For I = 13 To 21
                    If .Fields(I).Value = 1 Then
                        Combo2.AddItem .Fields(I).Name
                    End If
                Next
            End With
    End Select
End Sub

Private Sub Combo2_Click()
    strPic = strPath + "Imagenes\Junta" + Combo2.Text + ".jpg"
    Image1.Picture = LoadPicture(strPic)
    If Combo2.Text = "(1c)" Or Combo2.Text = "(1d)" Then
        lblEtiqueta(26).Visible = True
        lblEtiqueta(27).Visible = True
        Text2(1).Visible = True
        Text2(2).Visible = True
        If IsNumeric(Text2(0).Text) And IsNumeric(Text2(1).Text) And IsNumeric(Text2(2).Text) Then
            Command2.Enabled = True
        End If
    ElseIf Combo2.Text = "(2)" Or Combo2.Text = "(3)" Then
        lblEtiqueta(26).Visible = True
        lblEtiqueta(27).Visible = False
        Text2(1).Visible = True
        Text2(2).Visible = False
        If IsNumeric(Text2(0).Text) And IsNumeric(Text2(1).Text) Then
            Command2.Enabled = True
        End If
    Else
        lblEtiqueta(26).Visible = False
        lblEtiqueta(27).Visible = False
        Text2(1).Visible = False
        Text2(2).Visible = False
        If IsNumeric(Text2(0).Text) Then
            Command2.Enabled = True
        End If
    End If
    Text2(0).SetFocus
End Sub

Private Sub Command1_Click(Index As Integer)
    Dim strMatJta As String
    Dim strEspJta As String
    Dim mo As Single
    Dim yo As Single
    Dim No As Single
    Dim bo As Single
    
    Select Case Index
        Case 0
            If Label2(0).Caption <> "" And Label2(1).Caption <> "" And Label2(3).Caption <> "" Then
                strMatJta = Combo1(0).Text
                strEspJta = Combo1(1).Text
                mo = CSng(Label2(0).Caption)
                yo = CSng(Label2(1).Caption)
                No = CSng(Text2(0).Text)
                bo = CSng(Label2(3).Caption)
                frmBridas.Label3(0).Caption = strMatJta
                frmBridas.Label3(1).Caption = strEspJta
                frmBridas.Label3(2).Caption = mo
                frmBridas.Label3(3).Caption = yo
                frmBridas.Label3(4).Caption = No
                frmBridas.Label3(5).Caption = bo
            Else
                MsgBox "Debe Calcular los Valores de Junta", vbExclamation + vbOKOnly, "Valores de Junta"
                Exit Sub
            End If
        Case 1
            Label2(0).Caption = ""
            Label2(1).Caption = ""
            Label2(3).Caption = ""
    End Select
    Unload Me
End Sub

Private Sub Command2_Click()
    Dim Fsk As String
    Dim N As Single
    Dim Wo As Single
    Dim T As Single
    Dim Col As String
    Fsk = Combo2.Text
    If IsNumeric(Text2(0).Text) Then
        N = CSng(Text2(0).Text)
        If Text2(1).Visible = False Then
            Label2(3).Caption = Format(Junta.EffectiveWidth(Fsk, N, 0, 0, Col), "0.000")
        Else
            Wo = CSng(Text2(1).Text)
            T = CSng(Text2(2).Text)
            Label2(3).Caption = Format(Junta.EffectiveWidth(Fsk, N, Wo, T, Col), "0.000")
        End If
    Else
        MsgBox "Debe ingresar el Ancho N de Junta", vbInformation + vbOKOnly, "Falta Ancho de Junta"
        Exit Sub
    End If
End Sub

Private Sub Command3_Click(Index As Integer)
    If Command3(Index).Caption = "inch" Then
        Command3(Index).Caption = "mm"
        If IsNumeric(Text2(Index).Text) Then
            Text2(Index).Text = Format(CSng(Text2(Index).Text) * 25.4, "0.00")
        End If
    ElseIf Command3(Index).Caption = "mm" Then
        Command3(Index).Caption = "inch"
        If IsNumeric(Text2(Index).Text) Then
            Text2(Index).Text = Format(CSng(Text2(Index).Text) / 25.4, "0.000")
        End If
    End If
End Sub

Private Sub Form_Load()
    Dim rst As DAO.Recordset
    Me.Height = 6750
    Me.Width = 8025
    Me.Left = frmModelo.Left + 660
    Me.Top = frmModelo.Top + 660
    Set Junta = New clsJunta
    Set rst = Junta.GetList
    With rst
        Do Until .EOF
            Combo1(0).AddItem !Tipo
            .MoveNext
        Loop
    End With
    rst.Close
    Set rst = Nothing
    FormFill
End Sub

Private Sub FormFill()

End Sub


Private Sub Text2_Change(Index As Integer)
    Select Case Index
        Case 0
            If IsNumeric(Text2(0).Text) Then
                If Text2(1).Visible And Text2(2).Visible Then
                    If IsNumeric(Text2(1).Text) And IsNumeric(Text2(2).Text) Then
                        Command2.Enabled = True
                    Else
                        Command2.Enabled = False
                    End If
                ElseIf Text2(1).Visible And Not Text2(2).Visible Then
                    If IsNumeric(Text2(1).Text) Then
                        Command2.Enabled = True
                    Else
                        Command2.Enabled = False
                    End If
                ElseIf Not Text2(1).Visible And Not Text2(2).Visible Then
                    Command2.Enabled = False
                End If
            End If
        Case 1
        Case 2
    End Select
End Sub
