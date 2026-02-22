VERSION 5.00
Begin VB.Form frmEnvolv 
   Caption         =   "Envolventes"
   ClientHeight    =   6240
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7905
   Icon            =   "frmEnvolv.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6240
   ScaleWidth      =   7905
   Begin VB.Frame Frame3 
      Caption         =   "Valores Calculados"
      Height          =   1575
      Index           =   0
      Left            =   120
      TabIndex        =   40
      Top             =   4080
      Width           =   7695
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   3
         Left            =   5640
         TabIndex        =   42
         Top             =   360
         Width           =   855
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   0
         Left            =   6600
         Picture         =   "frmEnvolv.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   840
         Width           =   375
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Long. Desarrollo (mm):"
         Height          =   255
         Index           =   20
         Left            =   3960
         TabIndex        =   53
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Peso (kg):"
         Height          =   255
         Index           =   19
         Left            =   3960
         TabIndex        =   52
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Capacidad (m³):"
         Height          =   255
         Index           =   18
         Left            =   480
         TabIndex        =   51
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Desarrollo (m²):"
         Height          =   255
         Index           =   10
         Left            =   480
         TabIndex        =   50
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   12
         Left            =   5640
         TabIndex        =   49
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   11
         Left            =   2400
         TabIndex        =   48
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   10
         Left            =   5640
         TabIndex        =   47
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   9
         Left            =   2400
         TabIndex        =   46
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFC0&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   2400
         TabIndex        =   45
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Espesor Mín. Req.[mm]:"
         Height          =   255
         Index           =   11
         Left            =   480
         TabIndex        =   44
         Top             =   360
         Width           =   1815
      End
      Begin VB.Label Label2 
         Caption         =   "Espesor Nom.[mm]:"
         Height          =   255
         Index           =   8
         Left            =   3960
         TabIndex        =   43
         Top             =   360
         Width           =   1695
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Material"
      Height          =   2535
      Index           =   1
      Left            =   4080
      TabIndex        =   24
      Top             =   1440
      Width           =   3735
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   1560
         TabIndex        =   38
         Text            =   "Combo1"
         Top             =   1560
         Width           =   1815
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   1
         Left            =   3120
         TabIndex        =   34
         ToolTipText     =   "Tensión Admisible"
         Top             =   840
         Width           =   255
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   8
         Left            =   1560
         TabIndex        =   33
         Top             =   1920
         Width           =   1455
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   7
         Left            =   1560
         TabIndex        =   26
         Top             =   1200
         Width           =   1455
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   315
         Index           =   6
         Left            =   1560
         TabIndex        =   25
         Top             =   840
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Rg [MPa]:"
         Height          =   315
         Index           =   21
         Left            =   360
         TabIndex        =   35
         Top             =   1200
         Width           =   1335
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Para cálculo s/Norma IRAM 2526"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   30
         Top             =   360
         Width           =   3495
      End
      Begin VB.Label Label2 
         Caption         =   "F:"
         Height          =   315
         Index           =   7
         Left            =   360
         TabIndex        =   29
         Top             =   1920
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Denominación:"
         Height          =   315
         Index           =   6
         Left            =   360
         TabIndex        =   28
         Top             =   1560
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Re [MPa]:"
         Height          =   315
         Index           =   3
         Left            =   360
         TabIndex        =   27
         Top             =   840
         Width           =   1335
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Material"
      Height          =   2535
      Index           =   0
      Left            =   4080
      TabIndex        =   20
      Top             =   1440
      Width           =   3735
      Begin VB.ComboBox Combo3 
         Height          =   315
         Left            =   1800
         Style           =   2  'Dropdown List
         TabIndex        =   39
         Top             =   1680
         Width           =   1815
      End
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   255
         Index           =   0
         Left            =   3360
         TabIndex        =   32
         ToolTipText     =   "Tensión Admisible"
         Top             =   1320
         Width           =   255
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   4
         Left            =   1800
         TabIndex        =   21
         Top             =   1320
         Width           =   1455
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Para cálculo s/ASME VIII-Div.1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   14
         Left            =   120
         TabIndex        =   31
         Top             =   600
         Width           =   3495
      End
      Begin VB.Label Label2 
         Caption         =   "Tensión Admisible:"
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   23
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Denominación:"
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   22
         Top             =   1680
         Width           =   1335
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   375
      Index           =   3
      Left            =   6000
      TabIndex        =   19
      Top             =   5760
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   3960
      TabIndex        =   18
      Top             =   5760
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2040
      TabIndex        =   17
      Top             =   5760
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   16
      Top             =   5760
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Caption         =   "Dimensiones"
      Height          =   2535
      Index           =   1
      Left            =   120
      TabIndex        =   3
      Top             =   1440
      Width           =   3852
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   2
         ItemData        =   "frmEnvolv.frx":074C
         Left            =   2040
         List            =   "frmEnvolv.frx":0759
         Style           =   2  'Dropdown List
         TabIndex        =   37
         Top             =   1800
         Width           =   1695
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         ItemData        =   "frmEnvolv.frx":076E
         Left            =   1320
         List            =   "frmEnvolv.frx":0775
         TabIndex        =   15
         Text            =   "Combo2"
         Top             =   1440
         Width           =   2415
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         ItemData        =   "frmEnvolv.frx":077C
         Left            =   1320
         List            =   "frmEnvolv.frx":078F
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   1080
         Width           =   2415
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   2880
         TabIndex        =   10
         Top             =   720
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   1
         Left            =   2880
         TabIndex        =   1
         Top             =   360
         Width           =   852
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   0
         Left            =   1080
         TabIndex        =   0
         Top             =   360
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Metodo Sold.:"
         Height          =   255
         Index           =   15
         Left            =   240
         TabIndex        =   36
         Top             =   1440
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Radiografiado:"
         Height          =   255
         Index           =   17
         Left            =   240
         TabIndex        =   13
         Top             =   1800
         Width           =   1815
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo de Sold.:"
         Height          =   255
         Index           =   16
         Left            =   240
         TabIndex        =   12
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label Label2 
         Caption         =   "Eficiencia de Junta:"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   11
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label2 
         Caption         =   "Longitud.:"
         Height          =   255
         Index           =   5
         Left            =   2040
         TabIndex        =   9
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label2 
         Caption         =   "Diám.Ext.:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos del Modelo"
      Height          =   1215
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   7692
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   1
         Left            =   600
         TabIndex        =   7
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   0
         Left            =   600
         TabIndex        =   6
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1800
         TabIndex        =   5
         Top             =   720
         Width           =   5175
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1800
         TabIndex        =   4
         Top             =   360
         Width           =   5175
      End
   End
End
Attribute VB_Name = "frmEnvolv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Envol As clsEnvol
Private Acero As clsAcero
Private strCod As String
Private sngP As Single ' Presion maxima admisible
Private lngTC As Long ' Temperatura en ºC
Private mintCurFrame As Long

Private Sub Combo2_Click(Index As Integer)
    If Index = 0 Then
        Select Case Combo2(0).Text
            Case "A-TIPO 1"
                Combo2(1).Clear
                Combo2(1).AddItem "GMAW + SAW"
                Combo2(1).AddItem "GTAW + SAW"
                Combo2(1).AddItem "SMAW (6010/7015)"
                Combo2(1).AddItem "SMAW (6010/7018)"
                Combo2(1).AddItem "SMAW"
                Combo2(1).AddItem "TIG"
                Combo2(1).AddItem "TIG CON BARRIDO DE ARGON"
            Case "A-TIPO 2"
                Combo2(1).Clear
                Combo2(1).AddItem "GMAW + SAW"
                Combo2(1).AddItem "GTAW + SAW"
                Combo2(1).AddItem "SMAW (6010/7015)"
                Combo2(1).AddItem "SMAW (6010/7018)"
                Combo2(1).AddItem "SMAW"
                Combo2(1).AddItem "TIG"
                Combo2(1).AddItem "TIG CON BARRIDO DE ARGON"
            Case "A-TIPO 4"
                Combo2(1).Clear
                Combo2(1).AddItem "GMAW + SAW"
                Combo2(1).AddItem "GTAW + SAW"
                Combo2(1).AddItem "SMAW (6010/7015)"
                Combo2(1).AddItem "SMAW (6010/7018)"
                Combo2(1).AddItem "SMAW"
                Combo2(1).AddItem "TIG"
                Combo2(1).AddItem "TIG CON BARRIDO DE ARGON"
            Case "SIN COSTURA"
                Combo2(1).Clear
                Combo2(1).AddItem "N/A"
        End Select
    End If
End Sub

Private Sub Command1_Click(Index As Integer)
    Select Case Index
        Case 0 'Save
            If Label1(0).Caption <> "" And Label1(1).Caption <> "" Then
                Envol.Usuario = Label1(0).Caption
                Envol.Modelo = Label1(1).Caption
                If IsNumeric(Text1(0).Text) Then Envol.Diametro = CSng(Text1(0).Text)
                If IsNumeric(Text1(1).Text) Then Envol.Longitud = CSng(Text1(1).Text)
                Envol.TipSev = Combo2(0).Text
                Envol.MetSev = Combo2(1).Text
                Envol.RadSev = Combo2(2).Text
                If IsNumeric(Text1(2).Text) Then Envol.Eficiencia = CSng(Text1(2).Text)
                If IsNumeric(Label1(2).Caption) Then Envol.Espesor = CSng(Label1(2).Caption)
                If IsNumeric(Text1(3).Text) Then Envol.EspNom = CSng(Text1(3).Text)
                If strCod = "ASME VIII-DIV.1" Then
                    Envol.Acero = Combo3.Text
                    If IsNumeric(Text1(4).Text) Then Envol.TensAdm = CLng(Text1(4).Text)
                ElseIf strCod = "IRAM 2526/97" Then
                    Envol.Acero = Combo1.Text
                    If IsNumeric(Text1(6).Text) Then Envol.Re = CLng(Text1(6).Text)
                    If IsNumeric(Text1(7).Text) Then Envol.Rg = CLng(Text1(7).Text)
                    If IsNumeric(Text1(8).Text) Then Envol.f = CSng(Text1(8).Text)
                End If
                Envol.Desarrollo = CSng(Label1(9).Caption)
                Envol.LongDesar = CSng(Label1(10).Caption)
                Envol.Capacidad = CSng(Label1(11).Caption)
                Envol.Peso = CLng(Label1(12).Caption)
                Envol.Save Label1(0).Caption, Label1(1).Caption, strCod
            End If
        Case 1 'Cancel
            FormFill
        Case 2 'Delete
            If Label1(0).Caption = "" Or Label1(1).Caption = "" Then
                MsgBox "Debe seleccionar la empresa a eliminar", vbInformation + vbOKOnly, "Falta de Información"
                Exit Sub
            Else
                If MsgBox("Está seguro de eliminar la Envolvente", vbExclamation + vbOKCancel, "Eliminación") = vbOK Then
                    Envol.Delete Label1(0).Caption, Label1(1).Caption
                End If
            End If
        Case 3
            Unload Me
    End Select
End Sub

Private Sub Command2_Click(Index As Integer) 'Calcular Espesores
    Dim sngDo As Single ' Diametro mayor exterior
    Dim sngRo As Single ' Radio mayor exterior
    Dim sngL As Single ' Longitud
    Dim lngS As Long ' Tension admisible del material
    Dim snge As Single ' Eficiencia de Junta
    Dim sngEsp As Single ' Espesor nominal
    Dim lngRe As Single ' Tensión de Fluencia
    Dim lngRg As Single ' Resistencia a la traccion
    Dim sngf As Single
    If IsNumeric(Text1(0).Text) Then
        sngDo = CSng(Text1(0).Text)
        sngRo = sngDo / 2
    Else
        MsgBox "Debe ingresar correctamente el valor del Diámetro Exterior", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(1).Text) Then
        sngL = CSng(Text1(1).Text)
    Else
        MsgBox "Debe ingresar correctamente el valor de la Longitud de Envolvente", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If IsNumeric(Text1(3).Text) Then
           sngEsp = CSng(Text1(3).Text)
    Else
        MsgBox "Debe ingresar correctamente el Espesor Nominal", vbInformation + vbOKOnly, "Faltan Datos"
        Exit Sub
    End If
    If strCod = "ASME VIII-DIV.1" Then
        If IsNumeric(Text1(2).Text) Then
            snge = CSng(Text1(2).Text)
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
        Label1(2).Caption = Format(Envol.EspASME(sngP, sngRo, lngS, snge), "0.00")
    ElseIf strCod = "IRAM 2526/97" Then
        If IsNumeric(Text1(6).Text) Then
            lngRe = CLng(Text1(6).Text)
        Else
            MsgBox "Debe ingresar correctamente la Tensión de Fluencia", vbInformation + vbOKOnly, "Faltan Datos"
            Exit Sub
        End If
        If IsNumeric(Text1(7).Text) Then
            lngRg = CLng(Text1(7).Text)
        Else
            MsgBox "Debe ingresar correctamente la Resistencia a la Tracción", vbInformation + vbOKOnly, "Faltan Datos"
            Exit Sub
        End If
        If IsNumeric(Text1(8).Text) Then
               sngf = CLng(Text1(8).Text)
        End If
        Label1(2).Caption = Format(Envol.EspIRAM(sngP, sngDo, lngRe, lngRg), "0.00")
    End If
    Label1(9).Caption = Format(Envol.Des(sngDo, sngL), "0.000")
    Label1(10).Caption = Format(Envol.LonDes(sngDo), "0.0")
    Label1(11).Caption = Format(Envol.Cap(sngDo, sngL, sngEsp), "0.000")
    Label1(12).Caption = Format(Envol.Pes(sngEsp, Envol.Des(sngDo, sngL)), "0")
End Sub

Private Sub Command3_Click(Index As Integer)
    Dim lngRe As Single
    Dim lngRg As Single
    Dim sngf As Single
    Dim lngTF As Long
    Dim strAce As String
    Select Case Index
        Case 0 ' ASME VIII
            strAce = Combo3.Text
            lngTF = lngTC * 1.8 + 32
            Text1(4).Text = Format((Acero.TensionAdm(lngTF, strAce)) / 14.2233, "0")
        Case 1 ' IRAM 2526
            lngRe = Acero.Re(Combo1.Text) * 10.1936
            lngRg = Acero.Rg(Combo1.Text) * 10.1936
            sngf = 0.65 * lngRg / lngRe
            Text1(6).Text = Format(lngRe, "0")
            Text1(7).Text = Format(lngRg, "0")
            Text1(8).Text = Format(sngf, "0.00")
    End Select
End Sub

Private Sub Form_Load()
    Dim strUsu As String
    Dim strMod As String
    Dim rst As DAO.Recordset
    Me.Height = 6750
    Me.Width = 8025
    Me.Left = frmModelo.Left + 330
    Me.Top = frmModelo.Top + 330
    strUsu = frmModelo.Combo1(0).Text
    strMod = frmModelo.Combo1(1).Text
    strCod = frmModelo.Combo1(5).Text
    sngP = CSng(frmModelo.Text1(0).Text)
    lngTC = CLng(frmModelo.Text1(1).Text)
    Me.Caption = "Cálculo de Envolvente s/" & strCod
    Label1(0).Caption = strUsu
    Label1(1).Caption = strMod
    Set Acero = New clsAcero
    If strCod = "ASME VIII-DIV.1" Then
        Frame2(0).Visible = True
        Frame2(1).Visible = False
        Text1(2).Visible = True
        Combo2(0).Visible = True
        Combo2(1).Visible = True
        Combo2(2).Visible = True
        Label2(4).Visible = True
        Label2(15).Visible = True
        Label2(16).Visible = True
        Label2(17).Visible = True
        Set rst = Acero.GetListASTM
        With rst
            If .EOF And .BOF Then
            Else
                Do Until .EOF
                    Combo3.AddItem !Acero
                    .MoveNext
                Loop
            End If
        End With
    ElseIf strCod = "IRAM 2526/97" Then
        Frame2(0).Visible = False
        Frame2(1).Visible = True
        Text1(2).Visible = False
        Combo2(0).Visible = False
        Combo2(1).Visible = False
        Combo2(2).Visible = False
        Label2(4).Visible = False
        Label2(15).Visible = False
        Label2(16).Visible = False
        Label2(17).Visible = False
        Set rst = Acero.GetListIRAM
        With rst
            If .EOF And .BOF Then
            Else
                Do Until .EOF
                    Combo1.AddItem !Acero
                    .MoveNext
                Loop
            End If
        End With
    End If
    rst.Close
    Set rst = Nothing
    mintCurFrame = 1
    FormFill
End Sub

Private Sub Text1_LostFocus(Index As Integer)
    Select Case Index
        Case 2
            Text1(2).Text = Format(Text1(2).Text, "0.00")
        Case 3
            Text1(3).Text = Format(Text1(3).Text, "0.00")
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
    Dim rst As DAO.Recordset
    Set Envol = New clsEnvol
    Set rst = Envol.GetData(Label1(0).Caption, Label1(1).Caption)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            Text1(0) = Format(!DiamEnvol, "0.0")
            Text1(1) = Format(!LongEnvol, "0.0")
            For I = 0 To Combo2(0).ListCount - 1
                If Combo2(0).List(I) = !TipSev Then
                    Combo2(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(1).ListCount - 1
                If Combo2(1).List(I) = !MetSev Then
                    Combo2(1).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(2).ListCount - 1
                If Combo2(2).List(I) = !RadSev Then
                    Combo2(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo3.ListCount - 1
                If Combo3.List(I) = !AceroEnv Then
                    Combo3.ListIndex = I
                End If
            Next
            Text1(3).Text = Format(!EspNomEnv, "0.00")
            Label1(2).Caption = Format(!EspCalEnv, "0.00")
            Label1(9).Caption = Format(!DesarEnv, "0.000")
            Label1(10).Caption = Format(!LongDes, "0.0")
            Label1(11).Caption = Format(!VolumEnv, "0.000")
            Label1(12).Caption = Format(!PesoEnv, "0")
            If strCod = "ASME VIII-DIV.1" Then
                For I = 0 To Combo2(0).ListCount - 1
                    If Combo2(0).List(I) = !TipSev Then
                        Combo2(0).ListIndex = I
                    End If
                Next
                For I = 0 To Combo2(1).ListCount - 1
                    If Combo2(1).List(I) = !MetSev Then
                        Combo2(1).ListIndex = I
                    End If
                Next
                For I = 0 To Combo2(2).ListCount - 1
                    If Combo2(2).List(I) = !RadSev Then
                        Combo2(2).ListIndex = I
                    End If
                Next
                For I = 0 To Combo3.ListCount - 1
                    If Combo3.List(I) = !AceroEnv Then
                        Combo3.ListIndex = I
                    End If
                Next
                Text1(2) = Format(!EficJtaEnv, "0.00")
                Text1(4).Text = !TenAdmEnv
            ElseIf strCod = "IRAM 2526/97" Then
                For I = 0 To Combo1.ListCount - 1
                    If Combo1.List(I) = !AceroEnv Then
                        Combo1.ListIndex = I
                    End If
                Next
                Text1(6).Text = Format(!Re, "0")
                Text1(7).Text = Format(!Rg, "0")
                Text1(8).Text = Format(!f, "0.00")
            End If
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
    Text1(6).Text = ""
    Text1(7).Text = ""
    Text1(8).Text = ""
    Label1(2).Caption = ""
    Label1(9).Caption = ""
    Label1(10).Caption = ""
    Label1(11).Caption = ""
    Label1(12).Caption = ""
    Combo1.ListIndex = -1
    Combo2(0).ListIndex = -1
    Combo2(1).ListIndex = -1
    Combo2(2).ListIndex = -1
    Combo3.ListIndex = -1
End Sub

