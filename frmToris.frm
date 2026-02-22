VERSION 5.00
Begin VB.Form frmToris 
   Caption         =   "Cabezales Torisféricos"
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7905
   Icon            =   "frmToris.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6345
   ScaleWidth      =   7905
   Begin VB.Frame Frame2 
      Caption         =   "Soldaduras y Eficiencia de Juntas"
      Height          =   2655
      Left            =   4080
      TabIndex        =   38
      Top             =   1440
      Width           =   3735
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   4
         ItemData        =   "frmToris.frx":0442
         Left            =   1680
         List            =   "frmToris.frx":044F
         Style           =   2  'Dropdown List
         TabIndex        =   50
         Top             =   2160
         Width           =   1935
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   3
         ItemData        =   "frmToris.frx":0464
         Left            =   1680
         List            =   "frmToris.frx":0477
         Style           =   2  'Dropdown List
         TabIndex        =   49
         Top             =   1800
         Width           =   1935
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   5
         Left            =   2640
         TabIndex        =   42
         Top             =   1080
         Width           =   975
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         ItemData        =   "frmToris.frx":04D6
         Left            =   1680
         List            =   "frmToris.frx":04E3
         Style           =   2  'Dropdown List
         TabIndex        =   41
         Top             =   720
         Width           =   1935
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         ItemData        =   "frmToris.frx":04F8
         Left            =   1680
         List            =   "frmToris.frx":0502
         Style           =   2  'Dropdown List
         TabIndex        =   40
         Top             =   360
         Width           =   1935
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   2
         ItemData        =   "frmToris.frx":051E
         Left            =   1680
         List            =   "frmToris.frx":0537
         Style           =   2  'Dropdown List
         TabIndex        =   39
         Top             =   1440
         Width           =   1935
      End
      Begin VB.Label Label2 
         Caption         =   "Rad. del Disco:"
         Height          =   255
         Index           =   14
         Left            =   240
         TabIndex        =   48
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Sold. del Disco:"
         Height          =   255
         Index           =   9
         Left            =   240
         TabIndex        =   47
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Eficiencia de Junta:"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   46
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo Sold. Circ.:"
         Height          =   255
         Index           =   16
         Left            =   240
         TabIndex        =   45
         Top             =   1440
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Rad. Sold Circ.:"
         Height          =   255
         Index           =   17
         Left            =   240
         TabIndex        =   44
         Top             =   2160
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Met. Sold. Circ.:"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   43
         Top             =   1800
         Width           =   1575
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Consideración del Material"
      Height          =   1215
      Index           =   3
      Left            =   120
      TabIndex        =   22
      Top             =   2880
      Width           =   3855
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Left            =   3360
         TabIndex        =   37
         Top             =   360
         Width           =   255
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   720
         Width           =   1935
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   6
         Left            =   1680
         TabIndex        =   6
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Material:"
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   25
         Top             =   720
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Tensión Admisible:"
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   23
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Valores Calculados"
      Height          =   1575
      Index           =   2
      Left            =   120
      TabIndex        =   21
      Top             =   4200
      Width           =   7692
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   7
         Left            =   5520
         TabIndex        =   8
         Top             =   360
         Width           =   855
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Left            =   7200
         Picture         =   "frmToris.frx":0582
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   960
         Width           =   375
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   12
         Left            =   5520
         TabIndex        =   36
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Peso (kg):"
         Height          =   255
         Index           =   19
         Left            =   3840
         TabIndex        =   35
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Capacidad (m³):"
         Height          =   255
         Index           =   18
         Left            =   1440
         TabIndex        =   34
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Desarrollo (m²):"
         Height          =   255
         Index           =   10
         Left            =   1440
         TabIndex        =   33
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   11
         Left            =   2520
         TabIndex        =   32
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   9
         Left            =   2520
         TabIndex        =   31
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
         TabIndex        =   27
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Espesor Mínimo Requerido (mm):"
         Height          =   255
         Index           =   11
         Left            =   120
         TabIndex        =   26
         Top             =   360
         Width           =   2535
      End
      Begin VB.Label Label2 
         Caption         =   "Espesor Nom.(mm):"
         Height          =   255
         Index           =   8
         Left            =   3840
         TabIndex        =   24
         Top             =   360
         Width           =   1575
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dimensiones"
      Height          =   1335
      Index           =   1
      Left            =   120
      TabIndex        =   15
      Top             =   1440
      Width           =   3852
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   8
         Left            =   2880
         TabIndex        =   3
         Top             =   360
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   4
         Left            =   2880
         TabIndex        =   5
         Top             =   720
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   3
         Left            =   1920
         TabIndex        =   4
         Top             =   720
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   1920
         TabIndex        =   2
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Pollera/Rad > Ext.:"
         Height          =   255
         Index           =   7
         Left            =   360
         TabIndex        =   30
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Radio Int >/<:"
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   20
         Top             =   720
         Width           =   1935
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos del Modelo"
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   14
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
         Left            =   5160
         TabIndex        =   29
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Diámetro:"
         Height          =   255
         Index           =   3
         Left            =   5160
         TabIndex        =   28
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   19
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   18
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1080
         TabIndex        =   17
         Top             =   720
         Width           =   3615
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1080
         TabIndex        =   16
         Top             =   360
         Width           =   3615
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   372
      Index           =   3
      Left            =   6000
      TabIndex        =   13
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   372
      Index           =   2
      Left            =   3960
      TabIndex        =   12
      Top             =   5880
      Width           =   1932
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   372
      Index           =   1
      Left            =   2040
      TabIndex        =   11
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   372
      Index           =   0
      Left            =   120
      TabIndex        =   10
      Top             =   5880
      Width           =   1812
   End
End
Attribute VB_Name = "frmToris"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Toris As clsToris
Private Acero As clsAcero
Private lngTC As Long ' Temperatura en ºC
Private sngP As Single ' Presion maxima admisible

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
                Combo2(3).AddItem "GMAW + SAW"
                Combo2(3).AddItem "GTAW + SMAW"
                Combo2(3).AddItem "SMAW (6010/7018)"
                Combo2(3).AddItem "SMAW"
                Combo2(3).AddItem "TIG"
                Combo2(3).AddItem "TIG CON BARRIDO DE ARGON"
            Case "B-TIPO 2"
                Combo2(3).Clear
                Combo2(3).AddItem "GMAW EXT.-SAW EXT."
                Combo2(3).AddItem "GMAW EXT.-SMAW EXT."
                Combo2(3).AddItem "SMAW (6010/7018)"
                Combo2(3).AddItem "SMAW"
                Combo2(3).AddItem "TIG"
                Combo2(3).AddItem "TIG CON BARRIDO DE ARGON"
            Case "B-TIPO 3"
                Combo2(3).Clear
                Combo2(3).AddItem "GMAW + SAW"
                Combo2(3).AddItem "GTAW + SMAW"
                Combo2(3).AddItem "SMAW (6010/7018)"
                Combo2(3).AddItem "SMAW"
                Combo2(3).AddItem "TIG"
                Combo2(3).AddItem "TIG CON BARRIDO DE ARGON"
            Case "B-TIPO 4"
                Combo2(3).Clear
                Combo2(3).AddItem "GMAW EXT.-SAW EXT."
                Combo2(3).AddItem "GMAW EXT.-SMAW EXT."
                Combo2(3).AddItem "GTAW EXT.-SMAW EXT."
                Combo2(3).AddItem "SMAW"
                Combo2(3).AddItem "TIG"
                Combo2(3).AddItem "TIG CON BARRIDO DE ARGON"
            Case "B-TIPO 5"
                Combo2(3).Clear
                Combo2(3).AddItem "SMAW"
                Combo2(3).AddItem "TIG"
                Combo2(3).AddItem "TIG CON BARRIDO DE ARGON"
            Case "B-TIPO 6"
                Combo2(3).Clear
                Combo2(3).AddItem "SMAW"
                Combo2(3).AddItem "TIG"
                Combo2(1).AddItem "TIG CON BARRIDO DE ARGON"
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
                Toris.Usuario = Label1(0).Caption
                Toris.Modelo = Label1(1).Caption
                If IsNumeric(Text1(0).Text) Then Toris.Diametro = CSng(Text1(0).Text)
                If IsNumeric(Text1(1).Text) Then Toris.Cantidad = CSng(Text1(1).Text)
                If IsNumeric(Text1(2).Text) Then Toris.Pollera = CSng(Text1(2).Text)
                If IsNumeric(Text1(8).Text) Then Toris.Lo = CSng(Text1(8).Text)
                If IsNumeric(Text1(3).Text) Then Toris.RadioMayor = CSng(Text1(3).Text)
                If IsNumeric(Text1(4).Text) Then Toris.RadioMenor = CSng(Text1(4).Text)
                Toris.SolDisc = Combo2(0).Text
                Toris.RadDisc = Combo2(1).Text
                If IsNumeric(Text1(5).Text) Then Toris.Eficiencia = CSng(Text1(5).Text)
                Toris.TipStr = Combo2(2).Text
                Toris.MetStr = Combo2(3).Text
                Toris.RadStr = Combo2(4).Text
                If IsNumeric(Text1(6).Text) Then Toris.TensAdm = CSng(Text1(6).Text)
                If IsNumeric(Label1(2).Caption) Then Toris.Espesor = CSng(Label1(2).Caption)
                If IsNumeric(Text1(7).Text) Then Toris.EspNom = CSng(Text1(7).Text)
                Toris.Acero = Combo1(1).Text
                Toris.Desarrollo = CSng(Label1(9).Caption)
                Toris.Capacidad = CSng(Label1(11).Caption)
                Toris.Peso = CSng(Label1(12).Caption)
                Toris.Save Label1(0).Caption, Label1(1).Caption
            End If
        Case 1 'Cancel
            FormFill
        Case 2 'Delete
            If Label1(0).Caption = "" Or Label1(1).Caption = "" Then
                MsgBox "Debe seleccionar la empresa a eliminar", vbInformation + vbOKOnly, "Falta de Información"
                Exit Sub
            Else
                If MsgBox("Está seguro de eliminar la Envolvente", vbExclamation + vbOKCancel, "Eliminación") = vbOK Then
                    Toris.Delete Label1(0).Caption, Label1(1).Caption
                End If
            End If
        Case 3
            Unload Me
    End Select
End Sub

Private Sub Command2_Click() 'Calcular Espesores
    Dim sngLo As Single ' Diametro mayor exterior
    Dim sngPol As Single ' Altura de la pollera del cabezal
    Dim sngL As Single 'Radio mayor interior
    Dim sngR As Single ' Radio menor interior
    Dim lngS As Long ' Tension admisible del material
    Dim snge As Single ' Eficiencia de Junta
    If IsNumeric(Text1(8).Text) Then
        sngLo = CSng(Text1(8).Text)
    Else
        MsgBox "Debe ingresar correctamente el valor del Diámetro Exterior", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(2).Text) Then
        sngPol = CSng(Text1(2).Text)
    Else
        MsgBox "Debe ingresar correctamente el valor de la Pollera", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(3).Text) Then
        sngL = CSng(Text1(3).Text)
    Else
        MsgBox "Debe ingresar correctamente el valor del Diámetro Mayor Interior", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(4).Text) Then
        sngR = CSng(Text1(4).Text)
    Else
        MsgBox "Debe ingresar correctamente el valor del Diámetro Menor Interior", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(5).Text) Then
        snge = CSng(Text1(5).Text)
    Else
        MsgBox "Debe ingresar correctamente la Eficiencia de Junta", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(6).Text) Then
           lngS = CLng(Text1(6).Text)
    Else
        MsgBox "Debe ingresar correctamente la Tensión Admisible", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    Label1(2).Caption = Format(Toris.EspCalTor(sngP, sngLo, sngL, sngR, lngS, snge), "0.00")
    Label1(9).Caption = Format(Toris.Des(CSng(Text1(0).Text), CSng(Text1(3).Text), CSng(Text1(4).Text), CSng(Text1(2).Text)), "0.000")
    Label1(11).Caption = Format(Toris.Cap(CSng(Text1(0).Text) - 2 * CSng(Text1(7).Text), CSng(Text1(3).Text), CSng(Text1(4).Text), CSng(Text1(2).Text)), "0.000")
    Label1(12).Caption = Format(Toris.Pes(Toris.Des(CSng(Text1(0).Text), CSng(Text1(3).Text), CSng(Text1(4).Text), CSng(Text1(2).Text)), CSng(Text1(7).Text)), "0")
End Sub

Private Sub Command3_Click()
    Dim lngTF As Long
    lngTF = lngTC * 1.8 + 32
    Text1(6).Text = Format((Acero.TensionAdm(lngTF, Combo1(1).Text)) / 14.2233, "0")
End Sub

Private Sub Form_Load()
    Dim strUsu As String
    Dim strMod As String
    Dim rst As DAO.Recordset
    Me.Height = 6855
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
                Combo1(1).AddItem !Acero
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
    Set Toris = New clsToris
    Set rst = Toris.GetData(Label1(0).Caption, Label1(1).Caption)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            Text1(0).Text = Format(!Diametro, "0.0")
            Text1(1).Text = Format(!Cantidad, "0.0")
            Text1(2).Text = Format(!Pollera, "0.0")
            Text1(8).Text = Format(!Lo, "0.0")
            Text1(3).Text = Format(!RadMay, "0.0")
            Text1(4).Text = Format(!RadMen, "0.0")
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
            Text1(5).Text = Format(!EficJtaTor, "0.00")
            For I = 0 To Combo2(2).ListCount - 1
                If Combo2(2).List(I) = !TipStr Then
                    Combo2(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(3).ListCount - 1
                If Combo2(3).List(I) = !MetStr Then
                    Combo2(3).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(4).ListCount - 1
                If Combo2(4).List(I) = !RadStr Then
                    Combo2(4).ListIndex = I
                End If
            Next
            Text1(6).Text = Format(!TenAdmTor, "0")
            Text1(7).Text = Format(!EspNomTor, "0.00")
            Label1(2).Caption = Format(!EspCalTor, "0.00")
            For I = 0 To Combo1(1).ListCount - 1
                If Combo1(1).List(I) = !AceroTor Then
                    Combo1(1).ListIndex = I
                End If
            Next
            Label1(9).Caption = Format(!Desarrollo, "0.000")
            Label1(11).Caption = Format(!Capacidad, "0.000")
            Label1(12).Caption = Format(!Peso, "0")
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
    Text1(6).Text = ""
    Text1(7).Text = ""
    Label1(2).Caption = ""
    Label1(9).Caption = ""
    Label1(11).Caption = ""
    Label1(12).Caption = ""
End Sub
