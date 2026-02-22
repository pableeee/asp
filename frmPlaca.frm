VERSION 5.00
Begin VB.Form frmPlaca 
   Caption         =   "PLACAS TUBULARES"
   ClientHeight    =   6480
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   7905
   Icon            =   "frmPlaca.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6480
   ScaleWidth      =   7905
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Index           =   3
      Left            =   6000
      TabIndex        =   45
      Top             =   6000
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Index           =   2
      Left            =   4080
      TabIndex        =   44
      Top             =   6000
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Index           =   1
      Left            =   2160
      TabIndex        =   43
      Top             =   6000
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   42
      Top             =   6000
      Width           =   1935
   End
   Begin VB.Frame Frame2 
      Caption         =   "Cálculo del Espesor de la Tapa"
      Height          =   1455
      Index           =   0
      Left            =   120
      TabIndex        =   24
      Top             =   4440
      Width           =   7695
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   1200
         TabIndex        =   40
         Top             =   600
         Width           =   855
      End
      Begin VB.CommandButton Command3 
         Height          =   495
         Index           =   0
         Left            =   7200
         Picture         =   "frmPlaca.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   840
         Width           =   375
      End
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   3720
         TabIndex        =   34
         Top             =   960
         Width           =   855
      End
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   3720
         TabIndex        =   33
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   840
         TabIndex        =   32
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Coef.Refuer:"
         Height          =   255
         Index           =   15
         Left            =   240
         TabIndex        =   41
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   5880
         TabIndex        =   38
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   5880
         TabIndex        =   37
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   5880
         TabIndex        =   36
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   3720
         TabIndex        =   35
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "d[mm]:"
         Height          =   255
         Index           =   17
         Left            =   240
         TabIndex        =   31
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Esp. Nom.[ts]:"
         Height          =   255
         Index           =   14
         Left            =   2520
         TabIndex        =   30
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Tapa:"
         Height          =   255
         Index           =   13
         Left            =   2520
         TabIndex        =   29
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Esp. Calc.[t] :"
         Height          =   255
         Index           =   12
         Left            =   2520
         TabIndex        =   28
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Factor [C]:"
         Height          =   255
         Index           =   11
         Left            =   4800
         TabIndex        =   27
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Desarrollo[m²]:"
         Height          =   255
         Index           =   10
         Left            =   4800
         TabIndex        =   26
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Peso[Kg]:"
         Height          =   255
         Index           =   9
         Left            =   4800
         TabIndex        =   25
         Top             =   960
         Width           =   1215
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Eficiencia de Junta"
      Height          =   1695
      Left            =   4080
      TabIndex        =   17
      Top             =   2640
      Width           =   3735
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         ItemData        =   "frmPlaca.frx":074C
         Left            =   1800
         List            =   "frmPlaca.frx":0759
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   1200
         Width           =   1695
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         ItemData        =   "frmPlaca.frx":076E
         Left            =   1800
         List            =   "frmPlaca.frx":0778
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   840
         Width           =   1695
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   2040
         TabIndex        =   18
         Top             =   480
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Radiografiado"
         Height          =   255
         Index           =   6
         Left            =   600
         TabIndex        =   23
         Top             =   1200
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo de Unión"
         Height          =   255
         Index           =   5
         Left            =   600
         TabIndex        =   22
         Top             =   840
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Efic. de Junta"
         Height          =   255
         Index           =   4
         Left            =   600
         TabIndex        =   21
         Top             =   480
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo de Tapa"
      Height          =   2895
      Index           =   1
      Left            =   120
      TabIndex        =   10
      Top             =   1440
      Width           =   3855
      Begin VB.CommandButton Command2 
         Caption         =   "Siguiente"
         Height          =   375
         Index           =   1
         Left            =   2040
         MaskColor       =   &H8000000F&
         TabIndex        =   12
         Top             =   2400
         Width           =   1695
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Anterior"
         Height          =   375
         Index           =   0
         Left            =   240
         MaskColor       =   &H8000000F&
         TabIndex        =   11
         Top             =   2400
         Width           =   1695
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1935
         Left            =   240
         Stretch         =   -1  'True
         Top             =   360
         Width           =   3495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Consideración del Material"
      Height          =   1095
      Index           =   3
      Left            =   4080
      TabIndex        =   5
      Top             =   1440
      Width           =   3735
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   600
         Width           =   1455
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   4
         Left            =   1920
         TabIndex        =   6
         Top             =   240
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Tensión Admisible:"
         Height          =   255
         Index           =   13
         Left            =   480
         TabIndex        =   9
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Material:"
         Height          =   255
         Index           =   12
         Left            =   480
         TabIndex        =   8
         Top             =   600
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos del Modelo"
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7692
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   1
         Left            =   6600
         TabIndex        =   14
         Top             =   720
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   0
         Left            =   6600
         TabIndex        =   13
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Cantidad:"
         Height          =   255
         Index           =   3
         Left            =   5760
         TabIndex        =   16
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Diámetro:"
         Height          =   255
         Index           =   2
         Left            =   5760
         TabIndex        =   15
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   1
         Left            =   480
         TabIndex        =   4
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   0
         Left            =   480
         TabIndex        =   3
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1320
         TabIndex        =   2
         Top             =   720
         Width           =   4095
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1320
         TabIndex        =   1
         Top             =   360
         Width           =   4095
      End
   End
End
Attribute VB_Name = "frmPlaca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSketch(18) As String
Private strPicture As String
Private Acero As clsAcero
Private Envol As clsEnvol
Private Placa As clsPlaca
Private lngIndex As Long
Private lngTC As Long ' Temperatura en ºC
Private sngP As Single ' Presion maxima admisible

Private Sub Combo1_Click()
    If CLng(frmModelo.Combo1(6).Text) <= 1995 Then
        Text1(4).Text = Format((Acero.TensionAdm(30, Combo1.Text, "")) * 0.875 / 14.2233, "0")
    Else
        Text1(4).Text = Format((Acero.TensionAdm(30, Combo1.Text, "")) / 14.2233, "0")
    End If
End Sub

Private Sub Combo2_Click(Index As Integer)
'    Select Case Index
'        Case 0
'            If Combo2(0).ListIndex = 0 Then
'                Text1(2).Text = "1,00"
'            Else
'                Text1(2).Text = ""
'            End If
'        Case 1
'            If Combo2(1).ListIndex = 0 Then
'                Text1(2).Text = "0,70"
'            ElseIf Combo2(1).ListIndex = 1 Then
'                Text1(2).Text = "0,85"
'            ElseIf Combo2(1).ListIndex = 2 Then
'                Text1(2).Text = "1,00"
'            End If
''        Case 3 'Acero
''            Text1(4).Text = Acero.TensionAdm(frmModelo_RP.Text1(5).Text, Combo1(3).Text)
'    End Select
End Sub

Private Sub Command2_Click(Index As Integer) 'Seleccionar Placa
    Select Case Index
        Case 0
            If lngIndex <> 0 Then
                lngIndex = lngIndex - 1
            End If
        Case 1
            If lngIndex <> 18 Then
                lngIndex = lngIndex + 1
            End If
    End Select
    If lngIndex = 8 Then
        strPicture = strPathRP + "Tapa" + strSketch(lngIndex) + ".wmf"
    Else
        strPicture = strPathRP + "Tapa" + strSketch(lngIndex) + ".jpg"
    End If
    Image1.Picture = LoadPicture(strPicture)
    Frame2(0).Visible = True
    Label5(0).Caption = strSketch(lngIndex)
    Label5(1).Caption = Format(Placa.C, "0.00")
End Sub

Private Sub Command3_Click(Index As Integer)
    Dim sngP As Single ' Presion maxima admisible
    Dim sngC As Single ' Constante del tipo de Placa
    Dim sngk As Single ' Coeficiente de reducción de esfuerzo por efecto stays de tubos
    Dim sngDo As Single ' Diámetro exterior de la Placa o brida
    Dim sngEsN As Single ' Espesor Nominal de la Placa o Brida ciega
    Dim sngd As Single ' Diámetro interior de envolvente
    Dim lngT As Long ' Temperatura maxima admisible ºC
    Dim lngS As Long ' Tension admisible del material
    Dim snge As Single ' Eficiencia de Junta
    Dim sngts As Single ' Espesor de chapa de envolvente
    sngP = CSng(frmModelo_RP.Text1(4).Text)
    snge = CSng(Text1(2).Text)
    lngS = CLng(Text1(4).Text)
    sngDo = CSng(Text1(0).Text)
    If IsNumeric(Text3(0).Text) Then sngd = CSng(Text3(0).Text)
    If IsNumeric(Text3(1).Text) Then sngEsN = CSng(Text3(1).Text)
    If IsNumeric(Label5(1).Caption) Then sngC = CSng(Label5(1).Caption)
    If IsNumeric(Text3(3).Text) Then sngk = CSng(Text3(3).Text)
    If sngP <> 0 And sngd <> 0 And lngS <> 0 And snge <> 0 Then
        Text3(2).Text = Format(Placa.EspCalPla(sngP, sngC, sngk, sngd, lngS, snge), "0.00")
    Else
        MsgBox "Debe completar todos los datos para el cálculo", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    Label5(2).Caption = Format(Placa.Desar(sngDo), "0.00")
    Label5(3).Caption = Format(Placa.Pes(sngDo, sngEsN), "0")
End Sub

Private Sub Form_Load()
    Dim strUsu As String
    Dim strMod As String
    Dim rst As DAO.Recordset
    Me.Height = 7080
    Me.Width = 8025
    Me.Left = frmModelo.Left + 330
    Me.Top = frmModelo.Top + 330
    strUsu = frmModelo.Combo1(0).Text
    strMod = frmModelo.Combo1(1).Text
    sngP = CSng(frmModelo.Text1(0).Text)
    lngTC = CLng(frmModelo.Text1(1).Text)
    Label1(0).Caption = strUsu
    Label1(1).Caption = strMod
    Set Acero = New clsAcero
    Set rst = Acero.GetListASTM
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1.AddItem !Acero
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub Text1_LostFocus(Index As Integer)
    Select Case Index
        Case 2
            Text1(2) = Format(Text1(2), "0.00")
        Case Else
            Text1(Index) = Format(Text1(Index), "0.0")
    End Select
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    With Text1(Index)
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim strTipTap As String
    Dim rst As DAO.Recordset
    Set Placa = New clsPlaca
    Set rst = Placa.GetData(Label1(0).Caption, Label1(1).Caption)
    With rst
        If .EOF And .BOF Then
            FormClear
            strTipTap = "a"
        Else
            Text1(0).Text = !D0
            Text1(1).Text = !Cantidad
            Text1(2).Text = !EficJtaPla
            Text1(4).Text = !TenAdmPla
            For I = 0 To Combo1.ListCount - 1
                If Combo1.List(I) = !AceroPla Then
                    Combo1.ListIndex = I
                End If
            Next
            For I = 0 To Combo2(0).ListCount - 1
                If Combo2(0).List(I) = !TipoSoldad Then
                    Combo2(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(1).ListCount - 1
                If Combo2(1).List(I) = !Radiografia Then
                    Combo2(1).ListIndex = I
                End If
            Next
            If IsNumeric(!ListIdx) Then lngIndex = !ListIdx
            Frame2(0).Visible = True
            Text3(0).Text = Format(!d, "0.0")
            Text3(1).Text = Format(!EspNomPla, "0.00")
            Text3(2).Text = Format(!EspCalPla, "0.00")
            Label5(0).Caption = strSketch(lngIndex)
            Label5(1).Caption = Format(!C, "0.00")
            Text3(3).Text = Format(!k, "0.00")
            Label5(2).Caption = Format(!Desarrollo, "0.00")
            Label5(3).Caption = Format(!Peso, "0.00")
            If lngIndex = 8 Then
                strPicture = strPathRP + "Tapa" + strSketch(lngIndex) + ".wmf"
            Else
                strPicture = strPathRP + "Tapa" + strSketch(lngIndex) + ".jpg"
            End If
            Image1.Picture = LoadPicture(strPicture)
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub FormClear()
    lngIndex = 0
    Text1(2).Text = ""
    Text1(4).Text = ""
    Text2(0).Text = ""
    Text2(1).Text = ""
    Text2(2).Text = ""
    Text2(3).Text = ""
    Text2(4).Text = ""
    Label4(0).Caption = ""
    strPicture = strPathRP + "Tapa" + strSketch(lngIndex) + ".jpg"
    Image1.Picture = LoadPicture(strPicture)
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As ComctlLib.Button)
    Select Case Button.Index
        Case 1 'Save
            If Label1(0).Caption <> "" And Label1(1).Caption <> "" Then
                Placa.Usuario = Label1(0).Caption
                Placa.Modelo = Label1(1).Caption
                If IsNumeric(Text1(0).Text) Then Placa.D0 = CSng(Text1(0).Text)
                If IsNumeric(Text1(1).Text) Then Placa.Cantidad = CLng(Text1(1).Text)
                Placa.Soldadura = Combo2(0).Text
                Placa.Radiografia = Combo2(1).Text
                If IsNumeric(Text1(2).Text) Then Placa.Eficiencia = CSng(Text1(2).Text)
                If IsNumeric(Text1(4).Text) Then Placa.TenAdm = CSng(Text1(4).Text)
                Placa.Acero = Combo1.Text
                Placa.ListIdx = lngIndex
                If IsNumeric(Text3(0).Text) Then Placa.d = CSng(Text3(0).Text)
                If IsNumeric(Text3(1).Text) Then Placa.EspNom = CSng(Text3(1).Text)
                If IsNumeric(Text3(2).Text) Then Placa.Espesor = CSng(Text3(2).Text)
                If IsNumeric(Label5(1).Caption) Then Placa.FactorC = CSng(Label5(1).Caption)
                If IsNumeric(Text3(3).Text) Then Placa.FactorK = CSng(Text3(3).Text)
                If IsNumeric(Label5(2).Caption) Then Placa.Desarrollo = CSng(Label5(2).Caption)
                If IsNumeric(Label5(3).Caption) Then Placa.Peso = CSng(Label5(3).Caption)
                Placa.Save Label1(0).Caption, Label1(1).Caption
            End If
        Case 2 'Cancel
            FormFill
        Case 3 'Delete
            If Label1(0).Caption = "" Or Label1(1).Caption = "" Then
                MsgBox "Debe seleccionar la empresa a eliminar", vbInformation + vbOKOnly, "Falta de Información"
                Exit Sub
            Else
                If MsgBox("Está seguro de eliminar la Envolvente", vbExclamation + vbOKCancel, "Eliminación") = vbOK Then
                    Placa.Delete Label1(0).Caption, Label1(1).Caption
                End If
            End If
        Case 4 ' Cerrar
            Unload Me
        Case 5 ' Ayuda
    End Select
End Sub
