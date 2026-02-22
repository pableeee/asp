VERSION 5.00
Begin VB.Form frmEsfer 
   Caption         =   "Cabezales Semiesféricos"
   ClientHeight    =   6315
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7905
   Icon            =   "frmEsfer.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6315
   ScaleWidth      =   7905
   Begin VB.Frame Frame2 
      Caption         =   "Soldaduras y Eficiencia de Juntas"
      Height          =   2655
      Left            =   4080
      TabIndex        =   34
      Top             =   1440
      Width           =   3735
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   4
         ItemData        =   "frmEsfer.frx":0442
         Left            =   1680
         List            =   "frmEsfer.frx":044F
         Style           =   2  'Dropdown List
         TabIndex        =   41
         Top             =   2160
         Width           =   1935
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   3
         ItemData        =   "frmEsfer.frx":0464
         Left            =   1680
         List            =   "frmEsfer.frx":0474
         Style           =   2  'Dropdown List
         TabIndex        =   40
         Top             =   1800
         Width           =   1935
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   3
         Left            =   2400
         TabIndex        =   38
         Top             =   1080
         Width           =   1215
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   2
         ItemData        =   "frmEsfer.frx":04B4
         Left            =   1680
         List            =   "frmEsfer.frx":04D3
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   1440
         Width           =   1935
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         ItemData        =   "frmEsfer.frx":0534
         Left            =   1680
         List            =   "frmEsfer.frx":053E
         Style           =   2  'Dropdown List
         TabIndex        =   36
         Top             =   360
         Width           =   1935
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         ItemData        =   "frmEsfer.frx":055A
         Left            =   1680
         List            =   "frmEsfer.frx":0567
         Style           =   2  'Dropdown List
         TabIndex        =   35
         Top             =   720
         Width           =   1935
      End
      Begin VB.Label Label2 
         Caption         =   "Met. Sold. Circ.:"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   46
         Top             =   1800
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Rad. Sold Circ.:"
         Height          =   255
         Index           =   17
         Left            =   240
         TabIndex        =   45
         Top             =   2160
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo Sold. Circ.:"
         Height          =   255
         Index           =   16
         Left            =   240
         TabIndex        =   44
         Top             =   1440
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Sold. del Disco:"
         Height          =   255
         Index           =   9
         Left            =   240
         TabIndex        =   43
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Rad. del Disco:"
         Height          =   255
         Index           =   14
         Left            =   240
         TabIndex        =   42
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Eficiencia de Junta:"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   39
         Top             =   1080
         Width           =   1575
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Consideración del Material"
      Height          =   1335
      Index           =   3
      Left            =   120
      TabIndex        =   15
      Top             =   2760
      Width           =   3855
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Left            =   3240
         TabIndex        =   33
         Top             =   360
         Width           =   255
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   32
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   4
         Left            =   1800
         TabIndex        =   30
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Material:"
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   18
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Tensión Admisible:"
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   16
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Valores Calculados"
      Height          =   1575
      Index           =   2
      Left            =   120
      TabIndex        =   14
      Top             =   4200
      Width           =   7692
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   5
         Left            =   5520
         TabIndex        =   31
         Top             =   360
         Width           =   855
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Left            =   7200
         Picture         =   "frmEsfer.frx":057C
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   240
         Width           =   375
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Desarrollo (m²):"
         Height          =   255
         Index           =   10
         Left            =   360
         TabIndex        =   29
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Capacidad (m³):"
         Height          =   255
         Index           =   18
         Left            =   360
         TabIndex        =   28
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Peso (kg):"
         Height          =   255
         Index           =   19
         Left            =   3840
         TabIndex        =   27
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   12
         Left            =   5520
         TabIndex        =   26
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   5
         Left            =   2520
         TabIndex        =   25
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   2520
         TabIndex        =   24
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   2520
         TabIndex        =   20
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Espesor Mínimo Requerido:"
         Height          =   255
         Index           =   11
         Left            =   360
         TabIndex        =   19
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label2 
         Caption         =   "Espesor Nom.:"
         Height          =   255
         Index           =   8
         Left            =   3840
         TabIndex        =   17
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dimensiones"
      Height          =   1215
      Index           =   1
      Left            =   120
      TabIndex        =   9
      Top             =   1440
      Width           =   3852
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   2880
         TabIndex        =   2
         Top             =   480
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Longitud de Pollera:"
         Height          =   255
         Index           =   7
         Left            =   360
         TabIndex        =   23
         Top             =   480
         Width           =   1935
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos del Modelo"
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   8
      Top             =   120
      Width           =   7692
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   0
         Left            =   6600
         TabIndex        =   0
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   1
         Left            =   6600
         TabIndex        =   1
         Top             =   720
         Width           =   852
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Cantidad:"
         Height          =   255
         Index           =   6
         Left            =   5880
         TabIndex        =   22
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Diámetro:"
         Height          =   255
         Index           =   3
         Left            =   5880
         TabIndex        =   21
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   13
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   12
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1080
         TabIndex        =   11
         Top             =   720
         Width           =   4575
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1080
         TabIndex        =   10
         Top             =   360
         Width           =   4575
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   372
      Index           =   3
      Left            =   6000
      TabIndex        =   7
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   372
      Index           =   2
      Left            =   3960
      TabIndex        =   6
      Top             =   5880
      Width           =   1932
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   372
      Index           =   1
      Left            =   2040
      TabIndex        =   5
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   372
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   5880
      Width           =   1812
   End
End
Attribute VB_Name = "frmEsfer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Esfer As clsEsfer
Private Acero As clsAcero
Private lngTC As Long ' Temperatura en ºC
Private sngP As Single ' Presion maxima admisible

Private Sub Combo1_Click()
    Dim lngTF As Long
    lngTF = lngTC * 1.8 + 32
    Text1(4).Text = Format((Acero.TensionAdm(lngTF, Combo1.Text)) / 14.2233, "0")
End Sub

Private Sub Combo2_Click(Index As Integer)
    If Index = 0 Then
        Select Case Combo2(0).Text
            Case "A-TIPO 1"
                Combo2(1).Clear
                Combo2(1).AddItem "NO"
                Combo2(1).AddItem "SPOT"
                Combo2(1).AddItem "TOTAL"
            Case "DISCO ENTERO"
                Combo2(1).Clear
                Combo2(1).AddItem "N/A"
        End Select
    ElseIf Index = 2 Then
        Select Case Combo2(2).Text
            Case "B-TIPO 1"
                Combo2(3).Clear
                Combo2(3).AddItem "GMAW INT.-SAW EXT."
                Combo2(3).AddItem "GMAW INT.-SMAW EXT."
            Case "B-TIPO 2"
                Combo2(3).Clear
                Combo2(3).AddItem "GMAW EXT.-SAW EXT."
                Combo2(3).AddItem "GMAW EXT.-SMAW EXT."
            Case "B-TIPO 3"
                Combo2(3).Clear
                Combo2(3).AddItem "GMAW EXT.-SAW EXT."
                Combo2(3).AddItem "GMAW EXT.-SMAW EXT."
            Case "B-TIPO 4"
                Combo2(3).Clear
                Combo2(3).AddItem "SMAW INT.-SMAW EXT."
            Case "B-TIPO 5"
                Combo2(3).Clear
                Combo2(3).AddItem "SMAW EXT."
            Case "B-TIPO 6"
                Combo2(3).Clear
                Combo2(3).AddItem "SMAW EXT."
            Case "FORJADO"
                Combo2(3).Clear
                Combo2(3).AddItem "N/A"
        End Select
    End If
End Sub


Private Sub Command1_Click(Index As Integer)
    Select Case Index
        Case 0 'Save
            If Label1(0).Caption <> "" And Label1(1).Caption <> "" Then
                Esfer.Usuario = Label1(0).Caption
                Esfer.Modelo = Label1(1).Caption
                If IsNumeric(Text1(0).Text) Then Esfer.Diametro = CSng(Text1(0).Text)
                If IsNumeric(Text1(1).Text) Then Esfer.Cantidad = CLng(Text1(1).Text)
                If IsNumeric(Text1(2).Text) Then Esfer.Pollera = CSng(Text1(2).Text)
                Esfer.SolDisc = Combo2(0).Text
                Esfer.RadDisc = Combo2(1).Text
                If IsNumeric(Text1(3).Text) Then Esfer.Eficiencia = CSng(Text1(3).Text)
                Esfer.TipSef = Combo2(2).Text
                Esfer.MetSef = Combo2(3).Text
                Esfer.RadSef = Combo2(4).Text
                If IsNumeric(Text1(4).Text) Then Esfer.TensAdm = CLng(Text1(4).Text)
                If IsNumeric(Label1(2).Caption) Then Esfer.Espesor = CSng(Label1(2).Caption)
                If IsNumeric(Text1(5).Text) Then Esfer.EspNom = CSng(Text1(5).Text)
                Esfer.Acero = Combo1.Text
                Esfer.Desarrollo = CSng(Label1(3).Caption)
                Esfer.Capacidad = CSng(Label1(5).Caption)
                Esfer.Peso = CSng(Label1(12).Caption)
                Esfer.Save Label1(0).Caption, Label1(1).Caption
            End If
            FormFill
        Case 1 'Cancel
            FormFill
        Case 2 'Delete
            If Label1(0).Caption = "" Or Label1(1).Caption = "" Then
                MsgBox "Debe seleccionar la empresa a eliminar", vbInformation + vbOKOnly, "Falta de Información"
                Exit Sub
            Else
                If MsgBox("Está seguro de eliminar la Envolvente", vbExclamation + vbOKCancel, "Eliminación") = vbOK Then
                    Esfer.Delete Label1(0).Caption, Label1(1).Caption
                End If
            End If
        Case 3
            Unload Me
    End Select
End Sub

Private Sub Command2_Click() 'Calcular Espesores
    Dim sngDo As Single ' Diametro mayor exterior
    Dim sngPoll As Single ' Altura de la pollera del cabezal
    Dim lngS As Long ' Tension admisible del material
    Dim snge As Single ' Eficiencia de Junta
    Dim sngEsp As Single ' Espesor nominal
    If IsNumeric(Text1(0).Text) Then
        sngDo = CSng(Text1(0).Text)
    Else
        MsgBox "Debe ingresar correctamente el valor del Diámetro Exterior", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(2).Text) Then
        sngPoll = CSng(Text1(2).Text)
    Else
        MsgBox "Debe ingresar correctamente el valor de la Pollera", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(3).Text) Then
        snge = CSng(Text1(3).Text)
    Else
        MsgBox "Debe ingresar correctamente la Eficiencia de Junta", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(4).Text) Then
           lngS = CLng(Text1(4).Text)
    Else
        MsgBox "Debe ingresar correctamente la Tensión Admisible", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(5).Text) Then
           sngEsp = CSng(Text1(5).Text)
    Else
        MsgBox "Debe ingresar correctamente el Espesor Nominal", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    Label1(2).Caption = Format(Esfer.EspCalEsf(sngP, sngDo, lngS, snge), "0.00")
    Label1(3).Caption = Format(Esfer.Des(sngDo, sngPoll), "0.000")
    Label1(5).Caption = Format(Esfer.Cap(sngDo, sngPoll), "0.000")
    Label1(12).Caption = Format(Esfer.Pes(Esfer.Des(sngDo, sngPoll), sngEsp), "0")
End Sub

Private Sub Command3_Click()
    Dim lngTF As Long
    lngTF = lngTC * 1.8 + 32
    Text1(6).Text = Format((Acero.TensionAdm(lngTF, Combo1.Text)) / 14.2233, "0")
End Sub

Private Sub Form_Load()
    Dim strUsu As String
    Dim strMod As String
    Dim rst As DAO.Recordset
    Me.Height = 6825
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
    FormFill
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    With Text1(Index)
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim rst As DAO.Recordset
    Set Esfer = New clsEsfer
    Set rst = Esfer.GetData(Label1(0).Caption, Label1(1).Caption)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            Text1(0).Text = Format(!Diametro, "0.0")
            Text1(1).Text = Format(!Cantidad, "0")
            Text1(2).Text = Format(!Pollera, "0.0")
            For I = 0 To Combo2(0).ListCount - 1
                If Combo2(0).List(I) = !SolDisc Then
                    Combo2(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(1).ListCount - 1
                If Combo2(1).List(I) = !RadDisc Then
                    Combo2(1).ListIndex = I
                End If
            Next
            Text1(3).Text = Format(!EficJtaEsf, "0.00")
            For I = 0 To Combo2(2).ListCount - 1
                If Combo2(2).List(I) = !TipSef Then
                    Combo2(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(3).ListCount - 1
                If Combo2(3).List(I) = !MetSef Then
                    Combo2(3).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(4).ListCount - 1
                If Combo2(4).List(I) = !RadSef Then
                    Combo2(4).ListIndex = I
                End If
            Next
            Text1(4).Text = !TenAdmEsf
            Text1(5).Text = Format(!EspNomEsf, "0.00")
            Label1(2).Caption = Format(!EspCalEsf, "0.00")
            Label1(3).Caption = Format(!DesarEsf, "0.000")
            Label1(5).Caption = Format(!VolumEsf, "0.000")
            Label1(12).Caption = Format(!PesoEsf, "0")
            For I = 0 To Combo1.ListCount - 1
                If Combo1.List(I) = !Acero Then
                    Combo1.ListIndex = I
                End If
            Next
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub FormClear()
    Text1(0).Text = ""
    Text1(1).Text = ""
    Text1(2).Text = ""
    Text1(3).Text = ""
    Text1(4).Text = ""
    Text1(5).Text = ""
    Label1(2).Caption = ""
    Label1(3).Caption = ""
    Label1(5).Caption = ""
    Label1(12).Caption = ""
    
End Sub
