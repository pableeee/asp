VERSION 5.00
Begin VB.Form frmConico 
   Caption         =   "Cabezales Cónicos"
   ClientHeight    =   6330
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7905
   LinkTopic       =   "Form1"
   ScaleHeight     =   6330
   ScaleWidth      =   7905
   Begin VB.Frame Frame1 
      Caption         =   "Consideración del Material"
      Height          =   1335
      Index           =   3
      Left            =   120
      TabIndex        =   46
      Top             =   2760
      Width           =   3855
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   0
         Left            =   3240
         TabIndex        =   5
         ToolTipText     =   "Establecer Tensión Admisible"
         Top             =   360
         Width           =   255
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   4
         Left            =   2040
         TabIndex        =   6
         Top             =   360
         Width           =   1095
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   1440
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   720
         Width           =   2055
      End
      Begin VB.Label Label2 
         Caption         =   "Tensión Admisible:"
         Height          =   255
         Index           =   13
         Left            =   120
         TabIndex        =   48
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Material:"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   47
         Top             =   720
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Valores Calculados"
      Height          =   1575
      Index           =   2
      Left            =   120
      TabIndex        =   35
      Top             =   4200
      Width           =   7692
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   6
         Left            =   5520
         TabIndex        =   12
         Top             =   1080
         Width           =   855
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   1
         Left            =   6480
         TabIndex        =   45
         ToolTipText     =   "Seleccionar el Espesor Nominal"
         Top             =   1080
         Width           =   255
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Left            =   7200
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   960
         Width           =   375
      End
      Begin VB.Label Label2 
         Caption         =   "Espesor Nom.:"
         Height          =   255
         Index           =   8
         Left            =   3840
         TabIndex        =   44
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label2 
         Caption         =   "Espesor Mínimo Requerido:"
         Height          =   255
         Index           =   11
         Left            =   360
         TabIndex        =   43
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   2520
         TabIndex        =   42
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   2520
         TabIndex        =   41
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   5
         Left            =   2520
         TabIndex        =   40
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   12
         Left            =   5520
         TabIndex        =   39
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Peso (kg):"
         Height          =   255
         Index           =   19
         Left            =   3840
         TabIndex        =   38
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Capacidad (m³):"
         Height          =   255
         Index           =   18
         Left            =   360
         TabIndex        =   37
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Desarrollo (m²):"
         Height          =   255
         Index           =   10
         Left            =   360
         TabIndex        =   36
         Top             =   720
         Width           =   1095
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Soldaduras y Eficiencia de Juntas"
      Height          =   2655
      Left            =   4080
      TabIndex        =   28
      Top             =   1440
      Width           =   3735
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   3
         ItemData        =   "frmConico.frx":0000
         Left            =   1680
         List            =   "frmConico.frx":000D
         Style           =   2  'Dropdown List
         TabIndex        =   49
         Top             =   1800
         Width           =   1935
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   5
         Left            =   2760
         TabIndex        =   9
         Top             =   1080
         Width           =   855
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         ItemData        =   "frmConico.frx":0040
         Left            =   1680
         List            =   "frmConico.frx":004A
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   360
         Width           =   1935
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         ItemData        =   "frmConico.frx":0066
         Left            =   1680
         List            =   "frmConico.frx":0073
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   720
         Width           =   1935
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   2
         ItemData        =   "frmConico.frx":0088
         Left            =   1680
         List            =   "frmConico.frx":00A1
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   1440
         Width           =   1935
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   4
         ItemData        =   "frmConico.frx":00EC
         Left            =   1680
         List            =   "frmConico.frx":00F9
         Style           =   2  'Dropdown List
         TabIndex        =   11
         Top             =   2160
         Width           =   1935
      End
      Begin VB.Label Label2 
         Caption         =   "Rad. del Disco:"
         Height          =   255
         Index           =   14
         Left            =   240
         TabIndex        =   34
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Sold. del Disco:"
         Height          =   255
         Index           =   15
         Left            =   240
         TabIndex        =   33
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Eficiencia de Junta:"
         Height          =   255
         Index           =   20
         Left            =   240
         TabIndex        =   32
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo Sold. Circ.:"
         Height          =   255
         Index           =   21
         Left            =   240
         TabIndex        =   31
         Top             =   1440
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Rad. Sold Circ.:"
         Height          =   255
         Index           =   22
         Left            =   240
         TabIndex        =   30
         Top             =   2160
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Met. Sold. Circ.:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   29
         Top             =   1800
         Width           =   1575
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dimensiones"
      Height          =   1215
      Index           =   1
      Left            =   120
      TabIndex        =   19
      Top             =   1440
      Width           =   3852
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   7
         Left            =   2880
         TabIndex        =   50
         Top             =   720
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   1
         Left            =   1080
         TabIndex        =   1
         Top             =   360
         Width           =   852
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   3
         Left            =   1080
         TabIndex        =   3
         Top             =   720
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   2880
         TabIndex        =   2
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Alfa:"
         Height          =   255
         Index           =   3
         Left            =   2040
         TabIndex        =   51
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Diá. Mayor"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   27
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Altura:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   25
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Diá. Menor:"
         Height          =   255
         Index           =   2
         Left            =   2040
         TabIndex        =   24
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos del Modelo"
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   18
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
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Cantidad:"
         Height          =   255
         Index           =   6
         Left            =   5640
         TabIndex        =   26
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   23
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   22
         Top             =   360
         Width           =   975
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1080
         TabIndex        =   21
         Top             =   720
         Width           =   4215
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1080
         TabIndex        =   20
         Top             =   360
         Width           =   4215
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   372
      Index           =   3
      Left            =   6000
      TabIndex        =   17
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   372
      Index           =   2
      Left            =   3960
      TabIndex        =   16
      Top             =   5880
      Width           =   1932
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   372
      Index           =   1
      Left            =   2040
      TabIndex        =   15
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   372
      Index           =   0
      Left            =   120
      TabIndex        =   14
      Top             =   5880
      Width           =   1812
   End
End
Attribute VB_Name = "frmConico"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Conic As clsConic
Private Acero As clsAcero
Private lngTC As Long ' Temperatura en ºC
Private sngP As Single ' Presion maxima admisible

Private Sub Command1_Click(Index As Integer)
    Dim strMetScn
    Select Case Index
        Case 0 'Save
            If Label1(0).Caption <> "" And Label1(1).Caption <> "" Then
                Conic.Usuario = Label1(0).Caption
                Conic.Modelo = Label1(1).Caption
                If IsNumeric(Text1(0).Text) Then Conic.Cantidad = CLng(Text1(0).Text)
                If IsNumeric(Text1(1).Text) Then Conic.DiaMay = CSng(Text1(1).Text)
                If IsNumeric(Text1(2).Text) Then Conic.DiaMen = CSng(Text1(2).Text)
                If IsNumeric(Text1(3).Text) Then Conic.Altura = CSng(Text1(3).Text)
                If IsNumeric(Text1(7).Text) Then Conic.Alfa = CLng(Text1(7).Text)
                If IsNumeric(Text1(4).Text) Then Conic.TensAdm = CLng(Text1(4).Text)
                Conic.Acero = Combo1.Text
                Conic.SolDisc = Combo2(0).Text
                Conic.RadDisc = Combo2(1).Text
                If IsNumeric(Text1(5).Text) Then Conic.Eficiencia = CSng(Text1(5).Text)
                Conic.TipScn = Combo2(2).Text
                strMetScn = Combo2(3).Text
                Conic.MetScn = strMetScn
                Conic.RadScn = Combo2(4).Text
                If IsNumeric(Label1(2).Caption) Then Conic.Espesor = CSng(Label1(2).Caption)
                If IsNumeric(Text1(6).Text) Then Conic.EspNom = CSng(Text1(6).Text)
                Conic.DesarCon = CSng(Label1(3).Caption)
                Conic.CapacCon = CSng(Label1(5).Caption)
                Conic.PesoCon = CSng(Label1(12).Caption)
                Conic.Save Label1(0).Caption, Label1(1).Caption
            End If
        Case 1 'Cancel
            FormFill
        Case 2 'Delete
            If Label1(0).Caption = "" Or Label1(1).Caption = "" Then
                MsgBox "Debe seleccionar la empresa a eliminar", vbInformation + vbOKOnly, "Falta de Información"
                Exit Sub
            Else
                If MsgBox("Está seguro de eliminar la Envolvente", vbExclamation + vbOKCancel, "Eliminación") = vbOK Then
                    Conic.Delete Label1(0).Caption, Label1(1).Caption
                End If
            End If
        Case 3
            Unload Me
    End Select
End Sub

Private Sub Command2_Click() 'Calcular Espesores
    Dim sngEsp As Single
    Dim sngDmay As Single 'Radio mayor interior
    Dim sngDmen As Single
    Dim sngAlt As Single
    Dim sngCosa As Single ' Radio menor interior
    Dim lngAlfa As Long ' Angulo del cono
    Dim lngS As Long ' Tension admisible del material
    Dim snge As Single ' Eficiencia de Junta
    sngP = CSng(frmModelo.Text1(0).Text)
    sngDmay = CSng(Text1(1).Text)
    sngDmen = CSng(Text1(2).Text)
    sngAlt = CSng(Text1(3).Text)
    lngS = CLng(Text1(4).Text)
    snge = CSng(Text1(5).Text)
    sngEsp = CSng(Text1(6).Text)
    If sngAlt <> 0 Then
        sngCosa = 1 / (1 + ((sngDmay - sngDmen) / (2 * sngAlt)) ^ 2) ^ (1 / 2)
        lngAlfa = Atn((sngDmay - sngDmen) / (2 * sngAlt)) * 180 / Pi
    Else
        MsgBox "La Altura del Tronco Cónico no debe ser cero", vbCritical + vbOKOnly, "División por Cero"
    End If
    If IsNumeric(sngP) And IsNumeric(sngDmay) And IsNumeric(sngCosa) And IsNumeric(lngS) And IsNumeric(snge) Then
        Label1(2).Caption = Format(Conic.EspCalCon(sngP, sngDmay, sngCosa, lngS, snge), "0.00")
    Else
        MsgBox "Debe completar todos los datos para el cálculo", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    Text1(7).Text = lngAlfa
    Label1(3).Caption = Format(Conic.Des(sngDmay, sngDmen, sngAlt), "0.000")
    Label1(5).Caption = Format(Conic.Cap(sngDmay, sngDmen, sngAlt), "0.000")
    Label1(12).Caption = Format(Conic.Pes(Conic.Des(sngDmay, sngDmen, sngAlt), sngEsp), "0")
End Sub

Private Sub Command3_Click(Index As Integer)
    Dim sngDmay As Single
    Dim sngDmen As Single
    Dim sngAlt As Single
    Dim sngAlfa As Single
    Select Case Index
        Case 0
            Dim lngTF As Long
            lngTF = lngTC * 1.8 + 32
            Text1(4).Text = Format((Acero.TensionAdm(lngTF, Combo1.Text)) / 14.2233, "0")
        Case 1
            sngDmay = CSng(Text1(1).Text)
            sngDmen = CSng(Text1(2).Text)
            sngAlt = CSng(Text1(3).Text)
            sngAlfa = Atn((sngDmay - sngDmen) / (2 * sngAlt))
            Text1(4).Text = Format(sngAlfa * 180 / 3.141592, "0")
    End Select
End Sub

Private Sub Form_Load()
    Dim rst As DAO.Recordset
    Me.Left = frmModelo.Left + 330
    Me.Top = frmModelo.Top + 330
    Label1(0) = frmModelo.Combo1(0).Text
    Label1(1) = frmModelo.Combo1(1).Text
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

Private Sub Text1_LostFocus(Index As Integer)
    Select Case Index
        Case 0
            Text1(0).Text = Format(Text1(0).Text, "0")
        Case 1
            Text1(1).Text = Format(Text1(1).Text, "0.0")
        Case 2
            Text1(2).Text = Format(Text1(2).Text, "0.0")
        Case 3
            Text1(3).Text = Format(Text1(3).Text, "0.0")
        Case 4
            Text1(4).Text = Format(Text1(4).Text, "0")
        Case 5
            Text1(5).Text = Format(Text1(5).Text, "0.00")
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
    Dim rst As DAO.Recordset
    Set Conic = New clsConic
    Set rst = Conic.GetData(Label1(0).Caption, Label1(1).Caption)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            Text1(0).Text = Format(!Cantidad, "0")
            Text1(1).Text = Format(!DiaMay, "0.0")
            Text1(2).Text = Format(!DiaMen, "0.0")
            Text1(3).Text = Format(!Altura, "0.00")
            Text1(7).Text = Format(!AlfaCon, "0")
            Text1(4).Text = Format(!TenAdmCon, "0")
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
            Text1(5).Text = Format(!EficJtaCon, "0.00")
            For I = 0 To Combo2(2).ListCount - 1
                If Combo2(2).List(I) = !TipScon Then
                    Combo2(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(3).ListCount - 1
                If Combo2(3).List(I) = !MetScon Then
                    Combo2(3).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(4).ListCount - 1
                If Combo2(4).List(I) = !RadScon Then
                    Combo2(4).ListIndex = I
                End If
            Next
            Text1(6).Text = Format(!EspNomCon, "0.00")
            Label1(2).Caption = Format(!EspCalCon, "0.00")
            Label1(3).Caption = Format(!Desarrollo, "0.000")
            Label1(5).Caption = Format(!Capacidad, "0.000")
            Label1(12).Caption = Format(!Peso, "0")
            For I = 0 To Combo1.ListCount - 1
                If Combo1.List(I) = !AceroCon Then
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
    Text1(6).Text = ""
    Combo1.ListIndex = -1
    Combo2(0).ListIndex = -1
    Combo2(1).ListIndex = -1
    Combo2(2).ListIndex = -1
    Combo2(3).ListIndex = -1
    Combo2(4).ListIndex = -1
    Label1(2).Caption = ""
    Label1(3).Caption = ""
    Label1(5).Caption = ""
    Label1(12).Caption = ""
End Sub
