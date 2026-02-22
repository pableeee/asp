VERSION 5.00
Begin VB.Form frmTapa 
   Caption         =   "Tapas Planas Circulares"
   ClientHeight    =   6570
   ClientLeft      =   45
   ClientTop       =   315
   ClientWidth     =   7905
   Icon            =   "frmTapa.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6570
   ScaleWidth      =   7905
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   3
      Left            =   6000
      TabIndex        =   64
      Top             =   6120
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   4080
      TabIndex        =   63
      Top             =   6120
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2040
      TabIndex        =   62
      Top             =   6120
      Width           =   1935
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   61
      Top             =   6120
      Width           =   1815
   End
   Begin VB.Frame Frame2 
      Caption         =   "Cálculo del Espesor de la Tapa"
      Height          =   1575
      Index           =   1
      Left            =   120
      TabIndex        =   40
      Top             =   4440
      Visible         =   0   'False
      Width           =   7695
      Begin VB.CommandButton Command3 
         Height          =   495
         Index           =   1
         Left            =   7200
         Picture         =   "frmTapa.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   59
         Top             =   840
         Width           =   375
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   960
         TabIndex        =   45
         Top             =   240
         Width           =   1215
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   960
         TabIndex        =   44
         Top             =   960
         Width           =   1215
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   960
         TabIndex        =   43
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   3720
         TabIndex        =   42
         Top             =   600
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   4
         Left            =   3720
         TabIndex        =   41
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Peso[Kg]:"
         Height          =   255
         Index           =   7
         Left            =   5040
         TabIndex        =   58
         Top             =   960
         Width           =   1215
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Desarrollo[m²]:"
         Height          =   255
         Index           =   5
         Left            =   5040
         TabIndex        =   57
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   6120
         TabIndex        =   56
         Top             =   960
         Width           =   855
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   6120
         TabIndex        =   55
         Top             =   600
         Width           =   855
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Factor [C]:"
         Height          =   255
         Index           =   4
         Left            =   5040
         TabIndex        =   54
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   6120
         TabIndex        =   53
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "d[mm]:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   52
         Top             =   240
         Width           =   735
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "W[Kg]:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   51
         Top             =   600
         Width           =   735
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "hG[mm]:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   50
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   3720
         TabIndex        =   49
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Esp. Nom.[ts]:"
         Height          =   255
         Index           =   6
         Left            =   2520
         TabIndex        =   48
         Top             =   600
         Width           =   1095
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Tapa:"
         Height          =   255
         Index           =   8
         Left            =   2520
         TabIndex        =   47
         Top             =   240
         Width           =   1215
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Esp. Calc.[t] :"
         Height          =   255
         Index           =   1
         Left            =   2520
         TabIndex        =   46
         Top             =   960
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Cálculo del Espesor de la Tapa"
      Height          =   1575
      Index           =   0
      Left            =   120
      TabIndex        =   24
      Top             =   4440
      Width           =   7695
      Begin VB.CommandButton Command3 
         Height          =   495
         Index           =   0
         Left            =   7200
         Picture         =   "frmTapa.frx":074C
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
      Begin VB.Label Label6 
         Caption         =   "Si la Tapa tiene refuerzos, tomar d = al mayor diámetro que se pueda inscribir entre refuerzos"
         Height          =   855
         Left            =   240
         TabIndex        =   60
         Top             =   600
         Width           =   1935
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   6240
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
         Left            =   6240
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
         Left            =   6240
         TabIndex        =   36
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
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
         Left            =   5160
         TabIndex        =   27
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Desarrollo[m²]:"
         Height          =   255
         Index           =   10
         Left            =   5160
         TabIndex        =   26
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Peso[Kg]:"
         Height          =   255
         Index           =   9
         Left            =   5160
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
         Index           =   2
         ItemData        =   "frmTapa.frx":0A56
         Left            =   1800
         List            =   "frmTapa.frx":0A63
         Style           =   2  'Dropdown List
         TabIndex        =   66
         Top             =   1320
         Width           =   1695
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         ItemData        =   "frmTapa.frx":0A78
         Left            =   1800
         List            =   "frmTapa.frx":0A88
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   960
         Width           =   1695
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         ItemData        =   "frmTapa.frx":0ACD
         Left            =   1800
         List            =   "frmTapa.frx":0AE3
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   600
         Width           =   1695
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   2640
         TabIndex        =   18
         Top             =   240
         Width           =   855
      End
      Begin VB.Label Label2 
         Caption         =   "Metodo de Sodadura:"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   67
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label Label2 
         Caption         =   "Radiografiado"
         Height          =   255
         Index           =   6
         Left            =   120
         TabIndex        =   23
         Top             =   1320
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Tipo de Sodadura:"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   22
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label Label2 
         Caption         =   "Efic. de Junta"
         Height          =   255
         Index           =   4
         Left            =   600
         TabIndex        =   21
         Top             =   240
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
         Width           =   3255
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
      Begin VB.CommandButton Command4 
         Caption         =   "..."
         Height          =   255
         Left            =   3240
         TabIndex        =   65
         Top             =   240
         Width           =   255
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   1920
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   600
         Width           =   1575
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   4
         Left            =   1920
         TabIndex        =   6
         Top             =   240
         Width           =   1215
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
Attribute VB_Name = "frmTapa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private strSketch(18) As String
Private strPicture As String
Private Acero As clsAcero
Private Envol As clsEnvol
Private Tapa As clsTapa
Private lngIndex As Long
Private lngTC As Long ' Temperatura en ºC
Private sngP As Single ' Presion maxima admisible

Private Sub Command1_Click(Index As Integer)
    Select Case Index
        Case 0 'Save
            If Label1(0).Caption <> "" And Label1(1).Caption <> "" Then
                Tapa.Usuario = Label1(0).Caption
                Tapa.Modelo = Label1(1).Caption
                If IsNumeric(Text1(0).Text) Then Tapa.D0 = CSng(Text1(0).Text)
                If IsNumeric(Text1(1).Text) Then Tapa.Cantidad = CLng(Text1(1).Text)
                Tapa.TipStap = Combo2(0).Text
                Tapa.MetStap = Combo2(1).Text
                Tapa.RadStap = Combo2(2).Text
                If IsNumeric(Text1(2).Text) Then Tapa.Eficiencia = CSng(Text1(2).Text)
                If IsNumeric(Text1(4).Text) Then Tapa.TensAdm = CSng(Text1(4).Text)
                Tapa.AceroTap = Combo1.Text
                Tapa.ListIdx = lngIndex
                If lngIndex = 10 Or lngIndex = 11 Then
                    If IsNumeric(Text2(0).Text) Then Tapa.d = CSng(Text2(0).Text)
                    If IsNumeric(Text2(1).Text) Then Tapa.W = CLng(Text2(1).Text)
                    If IsNumeric(Text2(2).Text) Then Tapa.hG = CSng(Text2(2).Text)
                    If IsNumeric(Text2(3).Text) Then Tapa.EspNom = CSng(Text2(3).Text)
                    If IsNumeric(Text2(4).Text) Then Tapa.Espesor = CSng(Text2(4).Text)
                    If IsNumeric(Label4(1).Caption) Then Tapa.FactorC = CSng(Label4(1).Caption)
                    If IsNumeric(Label4(2).Caption) Then Tapa.DesarTap = CSng(Label4(2).Caption)
                    If IsNumeric(Label4(3).Caption) Then Tapa.PesoTap = CSng(Label4(2).Caption)
                Else
                    If IsNumeric(Text3(0).Text) Then Tapa.d = CSng(Text3(0).Text)
                    If IsNumeric(Text3(1).Text) Then Tapa.EspNom = CSng(Text3(1).Text)
                    If IsNumeric(Text3(2).Text) Then Tapa.Espesor = CSng(Text3(2).Text)
                    If IsNumeric(Label5(1).Caption) Then Tapa.FactorC = CSng(Label5(1).Caption)
                    If IsNumeric(Label5(2).Caption) Then Tapa.DesarTap = CSng(Label5(2).Caption)
                    If IsNumeric(Label5(3).Caption) Then Tapa.PesoTap = CSng(Label5(3).Caption)
                End If
                Tapa.Save Label1(0).Caption, Label1(1).Caption
            End If
        Case 1 'Cancel
            FormFill
        Case 2 'Delete
            If Label1(0).Caption = "" Or Label1(1).Caption = "" Then
                MsgBox "Debe seleccionar la empresa a eliminar", vbInformation + vbOKOnly, "Falta de Información"
                Exit Sub
            Else
                If MsgBox("Está seguro de eliminar la Tapa", vbExclamation + vbOKCancel, "Eliminación") = vbOK Then
                    Tapa.Delete Label1(0).Caption, Label1(1).Caption
                End If
            End If
        Case 3
            Unload Me
    End Select
End Sub

Private Sub Command2_Click(Index As Integer) 'Seleccionar tapa
    Dim sngts As Single
    Dim sngtr As Single
    Dim rst As DAO.Recordset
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
    strPicture = strPath + "Imagenes/Tapas-" + strSketch(lngIndex) + ".wmf"
    Image1.Picture = LoadPicture(strPicture)
    Select Case lngIndex
        Case 0
        
        Case 1
        
        Case 2
        
        Case 3
        
        Case 4
        
        Case 5
        
        Case 6
            Frame2(0).Visible = True
            Frame2(1).Visible = False
            Set Envol = New clsEnvol
            Set rst = Envol.GetData(Label1(0).Caption, Label1(1).Caption)
            With rst
                If .EOF And .BOF Then
                Else
                    sngts = !EspNomEnv
                    sngtr = !EspCalEnv
                End If
            End With
            Label5(0).Caption = strSketch(lngIndex)
            Label5(1).Caption = Format(Tapa.C(strSketch(lngIndex), True, sngts, sngtr), "0.00")
        Case 7
        Case 8
        
        Case 9
        
        Case 10
            Frame2(0).Visible = False
            Frame2(1).Visible = True
            Label4(0).Caption = strSketch(lngIndex)
            Label4(1).Caption = Format(Tapa.C(strSketch(lngIndex), True), "0.00")
        Case 11
            Frame2(0).Visible = False
            Frame2(1).Visible = True
            Label4(0).Caption = strSketch(lngIndex)
            Label4(1).Caption = Format(Tapa.C(strSketch(lngIndex), True), "0.00")
        Case 12
        
        Case 13
        
        Case 14
        
        Case 15
        
        Case 16
        
        Case 17
        
        Case 18
        
    End Select
End Sub

Private Sub Command3_Click(Index As Integer)
    Dim sngP As Single ' Presion maxima admisible
    Dim sngC As Single ' Constante del tipo de tapa
    Dim sngDo As Single ' Diámetro exterior de la tapa o brida
    Dim sngEsN As Single ' Espesor Nominal de la Tapa o Brida ciega
    Dim sngd As Single ' Diámetro interior de envolvente
    Dim lngT As Long ' Temperatura maxima admisible ºC
    Dim lngS As Long ' Tension admisible del material
    Dim snge As Single ' Eficiencia de Junta
    Dim sngts As Single ' Espesor de chapa de envolvente
    Dim lngW As Long ' Carga de los bulones
    Dim snghG As Single ' Brazo de momento flector desde circulo de bulones a centro de junta
    sngP = CSng(frmModelo.Text1(0).Text)
    snge = CSng(Text1(2).Text)
    lngS = CLng(Text1(4).Text)
    sngDo = CSng(Text1(0).Text)
    Select Case Index
        Case 0
            If IsNumeric(Text3(0).Text) Then sngd = CSng(Text3(0).Text)
            If IsNumeric(Text3(1).Text) Then sngEsN = CSng(Text3(1).Text)
            If IsNumeric(Label5(1).Caption) Then sngC = CSng(Label5(1).Caption)
            If sngP <> 0 And sngd <> 0 And lngS <> 0 And snge <> 0 Then
                Text3(2).Text = Format(Tapa.EspCalTap(sngP, sngC, sngd, lngS, snge, 0, 0), "0.00")
            Else
                MsgBox "Debe completar todos los datos para el cálculo", vbInformation + vbOKOnly, "Faltan Datos"
                Exit Sub
            End If
            Label5(2).Caption = Format(Tapa.Desar(sngDo), "0.00")
            Label5(3).Caption = Format(Tapa.Pes(sngDo, sngEsN), "0")
        Case 1
            If IsNumeric(Text2(0).Text) Then sngd = CSng(Text2(0).Text)
            If IsNumeric(Text2(1).Text) Then lngW = CLng(Text2(1).Text)
            If IsNumeric(Text2(2).Text) Then snghG = CSng(Text2(2).Text)
            If IsNumeric(Text2(3).Text) Then sngEsN = CSng(Text2(3).Text)
            If IsNumeric(Label4(0).Caption) Then sngC = CSng(Label4(0).Caption)
            If sngP <> 0 And sngd <> 0 And lngS <> 0 And snge <> 0 And lngW <> 0 And snghG <> 0 Then
                Text2(4).Text = Format(Tapa.EspCalTap(sngP, sngC, sngd, lngS, snge, lngW, snghG), "0.00")
            Else
                MsgBox "Debe completar todos los datos para el cálculo", vbInformation + vbOKOnly, "Faltan Datos"
                Exit Sub
            End If
            Label4(2).Caption = Format(Tapa.Desar(sngDo), "0.00")
            Label4(3).Caption = Format(Tapa.Pes(sngDo, sngEsN), "0")
    End Select
End Sub

Private Sub Command4_Click()
    Dim lngTF As Long
    lngTF = lngTC * 1.8 + 32
    Text1(4).Text = Format((Acero.TensionAdm(lngTF, Combo1.Text)) / 14.2233, "0")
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
    strSketch(0) = "a"
    strSketch(1) = "b-1"
    strSketch(2) = "b-2"
    strSketch(3) = "c"
    strSketch(4) = "d"
    strSketch(5) = "e"
    strSketch(6) = "f"
    strSketch(7) = "g"
    strSketch(8) = "h"
    strSketch(9) = "i"
    strSketch(10) = "j"
    strSketch(11) = "k"
    strSketch(12) = "m"
    strSketch(13) = "n"
    strSketch(14) = "o"
    strSketch(15) = "p"
    strSketch(16) = "q"
    strSketch(17) = "r"
    strSketch(18) = "s"
    FormFill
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
    Set Tapa = New clsTapa
    Set rst = Tapa.GetData(Label1(0).Caption, Label1(1).Caption)
    With rst
        If .EOF And .BOF Then
            FormClear
            strTipTap = "a"
        Else
            With rst
                Text1(0).Text = !D0
                Text1(1).Text = !Cantidad
                Text1(2).Text = !EficJtaTap
                Text1(4).Text = !TenAdmTap
                For I = 0 To Combo1.ListCount - 1
                    If Combo1.List(I) = !AceroTap Then
                        Combo1.ListIndex = I
                    End If
                Next
                For I = 0 To Combo2(0).ListCount - 1
                    If Combo2(0).List(I) = !TipStap Then
                        Combo2(0).ListIndex = I
                    End If
                Next
                For I = 0 To Combo2(1).ListCount - 1
                    If Combo2(1).List(I) = !MetStap Then
                        Combo2(1).ListIndex = I
                    End If
                Next
                For I = 0 To Combo2(2).ListCount - 1
                    If Combo2(2).List(I) = !RadStap Then
                        Combo2(2).ListIndex = I
                    End If
                Next
                If IsNumeric(!ListIdx) Then lngIndex = !ListIdx
                If lngIndex = 10 Or lngIndex = 11 Then
                    Frame2(0).Visible = False
                    Frame2(1).Visible = True
                    Text2(0).Text = Format(!d, "0.0")
                    Text2(1).Text = Format(!W, "0")
                    Text2(2).Text = Format(!hG, "0.0")
                    Text2(3).Text = Format(!EspNomTap, "0.00")
                    Text2(4).Text = Format(!EspCalTap, "0.00")
                    Label4(0).Caption = strSketch(lngIndex)
                    Label4(1).Caption = Format(!C, "0.00")
                    Label4(2).Caption = Format(!Desarrollo, "0.00")
                    Label4(3).Caption = Format(!Peso, "0.00")
                Else
                    Frame2(0).Visible = True
                    Frame2(1).Visible = False
                    Text3(0).Text = Format(!d, "0.0")
                    Text3(1).Text = Format(!EspNomTap, "0.00")
                    Text3(2).Text = Format(!EspCalTap, "0.00")
                    Label5(0).Caption = strSketch(lngIndex)
                    Label5(1).Caption = Format(!C, "0.00")
                    Label5(2).Caption = Format(!DesarTap, "0.00")
                    Label5(3).Caption = Format(!PesoTap, "0.00")
                End If
            End With
            strPicture = strPath + "Imagenes/Tapas-" + strSketch(lngIndex) + ".wmf"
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
    strPicture = strPath + "Imagenes/Tapas-" + strSketch(lngIndex) + ".wmf"
    Image1.Picture = LoadPicture(strPicture)
End Sub

