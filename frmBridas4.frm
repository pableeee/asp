VERSION 5.00
Begin VB.Form frmBridas4 
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   300
   ClientWidth     =   7905
   Icon            =   "frmBridas4.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6345
   ScaleWidth      =   7905
   Visible         =   0   'False
   Begin VB.Frame Frame1 
      Caption         =   "Espesor de Brida"
      Height          =   3975
      Index           =   8
      Left            =   3960
      TabIndex        =   32
      Tag             =   "131"
      Top             =   1800
      Width           =   3855
      Begin VB.CommandButton Command7 
         Caption         =   "Calcular Tensiones"
         Height          =   375
         Left            =   840
         TabIndex        =   58
         Tag             =   "140"
         Top             =   3480
         Width           =   2655
      End
      Begin VB.TextBox Text3 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   2640
         TabIndex        =   44
         Tag             =   "139"
         Top             =   1560
         Width           =   855
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   10
         Left            =   2640
         TabIndex        =   57
         Tag             =   "137"
         Top             =   1200
         Width           =   855
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   9
         Left            =   2640
         TabIndex        =   56
         Tag             =   "135"
         Top             =   840
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Adoptado (inch):"
         Height          =   255
         Index           =   56
         Left            =   240
         TabIndex        =   55
         Tag             =   "138"
         Top             =   1560
         Width           =   1815
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Min Requerido (inch):"
         Height          =   255
         Index           =   55
         Left            =   240
         TabIndex        =   54
         Tag             =   "136"
         Top             =   1200
         Width           =   2175
      End
      Begin VB.Label lblEtiqueta 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sf:"
         Height          =   195
         Index           =   13
         Left            =   2160
         TabIndex        =   53
         Tag             =   "155"
         Top             =   3000
         Width           =   195
      End
      Begin VB.Label lblEtiqueta 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sf:"
         Height          =   195
         Index           =   12
         Left            =   2160
         TabIndex        =   52
         Tag             =   "151"
         Top             =   2640
         Width           =   195
      End
      Begin VB.Label lblEtiqueta 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sf:"
         Height          =   195
         Index           =   2
         Left            =   2160
         TabIndex        =   51
         Tag             =   "147"
         Top             =   2280
         Width           =   195
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   8
         Left            =   2520
         TabIndex        =   50
         Tag             =   "156"
         Top             =   3000
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   7
         Left            =   2520
         TabIndex        =   49
         Tag             =   "152"
         Top             =   2640
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   6
         Left            =   2520
         TabIndex        =   48
         Tag             =   "148"
         Top             =   2280
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "1.5 Sf:"
         Height          =   255
         Index           =   51
         Left            =   1920
         TabIndex        =   46
         Tag             =   "143"
         Top             =   1920
         Width           =   495
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   5
         Left            =   2520
         TabIndex        =   45
         Tag             =   "144"
         Top             =   1920
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Tolerancia por Corrosión (inch):"
         Height          =   255
         Index           =   50
         Left            =   240
         TabIndex        =   43
         Tag             =   "134"
         Top             =   840
         Width           =   2415
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   840
         TabIndex        =   42
         Tag             =   "154"
         Top             =   3000
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   840
         TabIndex        =   41
         Tag             =   "150"
         Top             =   2640
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   840
         TabIndex        =   40
         Tag             =   "146"
         Top             =   2280
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   840
         TabIndex        =   39
         Tag             =   "142"
         Top             =   1920
         Width           =   975
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   2640
         TabIndex        =   38
         Tag             =   "133"
         Top             =   480
         Width           =   855
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "ST2:"
         Height          =   255
         Index           =   48
         Left            =   480
         TabIndex        =   37
         Tag             =   "153"
         Top             =   3000
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "ST:"
         Height          =   255
         Index           =   47
         Left            =   480
         TabIndex        =   36
         Tag             =   "149"
         Top             =   2640
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "SR:"
         Height          =   255
         Index           =   46
         Left            =   480
         TabIndex        =   35
         Tag             =   "145"
         Top             =   2280
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "SH:"
         Height          =   255
         Index           =   45
         Left            =   480
         TabIndex        =   34
         Tag             =   "141"
         Top             =   1920
         Width           =   375
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Mín. Cálculo (inch):"
         Height          =   255
         Index           =   49
         Left            =   240
         TabIndex        =   33
         Tag             =   "132"
         Top             =   480
         Width           =   2055
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cálculo de Momentos"
      Height          =   3975
      Index           =   7
      Left            =   120
      TabIndex        =   11
      Tag             =   "110"
      Top             =   1800
      Width           =   3735
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hG (inch):"
         Height          =   255
         Index           =   44
         Left            =   2040
         TabIndex        =   31
         Tag             =   "127"
         Top             =   2160
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "W (lb):"
         Height          =   255
         Index           =   43
         Left            =   120
         TabIndex        =   30
         Tag             =   "125"
         Top             =   2160
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Mo-Ajuste de Junta (inch-lb):"
         Height          =   255
         Index           =   42
         Left            =   120
         TabIndex        =   29
         Tag             =   "129"
         Top             =   2520
         Width           =   2415
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "Mo-Condic. Operat. (inch-lb):"
         Height          =   255
         Index           =   41
         Left            =   120
         TabIndex        =   28
         Tag             =   "123"
         Top             =   1560
         Width           =   2655
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hT (inch):"
         Height          =   255
         Index           =   40
         Left            =   2040
         TabIndex        =   27
         Tag             =   "121"
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hG (inch):"
         Height          =   255
         Index           =   39
         Left            =   2040
         TabIndex        =   26
         Tag             =   "117"
         Top             =   840
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "hD (inch):"
         Height          =   255
         Index           =   38
         Left            =   2040
         TabIndex        =   25
         Tag             =   "113"
         Top             =   480
         Width           =   735
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "HT (lb):"
         Height          =   255
         Index           =   33
         Left            =   120
         TabIndex        =   24
         Tag             =   "119"
         Top             =   1200
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "HG (lb):"
         Height          =   255
         Index           =   32
         Left            =   120
         TabIndex        =   23
         Tag             =   "115"
         Top             =   840
         Width           =   615
      End
      Begin VB.Label lblEtiqueta 
         BackStyle       =   0  'Transparent
         Caption         =   "HD (lb):"
         Height          =   255
         Index           =   31
         Left            =   120
         TabIndex        =   22
         Tag             =   "111"
         Top             =   480
         Width           =   615
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   9
         Left            =   2280
         TabIndex        =   21
         Tag             =   "130"
         Top             =   2520
         Width           =   1215
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   8
         Left            =   2760
         TabIndex        =   20
         Tag             =   "128"
         Top             =   2160
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   7
         Left            =   840
         TabIndex        =   19
         Tag             =   "126"
         Top             =   2160
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   6
         Left            =   2280
         TabIndex        =   18
         Tag             =   "124"
         Top             =   1560
         Width           =   1215
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   5
         Left            =   2760
         TabIndex        =   17
         Tag             =   "122"
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   840
         TabIndex        =   16
         Tag             =   "120"
         Top             =   1200
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   2760
         TabIndex        =   15
         Tag             =   "118"
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   840
         TabIndex        =   14
         Tag             =   "116"
         Top             =   840
         Width           =   1095
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   2760
         TabIndex        =   13
         Tag             =   "114"
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   840
         TabIndex        =   12
         Tag             =   "112"
         Top             =   480
         Width           =   1095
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
         TabIndex        =   60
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
         TabIndex        =   59
         Tag             =   "11"
         Top             =   1080
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Función:"
         Height          =   255
         Index           =   1
         Left            =   600
         TabIndex        =   47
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
         TabIndex        =   10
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
         TabIndex        =   9
         Tag             =   "6"
         Top             =   360
         Width           =   4335
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Plano y Posición:"
         Height          =   252
         Index           =   54
         Left            =   840
         TabIndex        =   8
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
         TabIndex        =   7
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
         TabIndex        =   6
         Tag             =   "5"
         Top             =   360
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diámetro:"
         Height          =   252
         Index           =   58
         Left            =   840
         TabIndex        =   5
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
         TabIndex        =   4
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
      Caption         =   "Guardar"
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
Attribute VB_Name = "frmBridas4"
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
Private P As Single ' Presion maxima admisible
Private lngTC As Long ' Temperatura en ºC
Private strTipo As String
Private Wm1 As Long
Private W As Long
Private A As Single
Private B As Single
Private C As Single
Private G As Single
Private go As Single
Private g1 As Single
Private h As Single
Private cf As Single
Private hD As Single
Private hT As Single
Private hG As Single
Private HDo As Long
Private HTo As Long
Private HGo As Long
Private Mo1 As Long
Private Mo2 As Long
Private mo As Long
Private Sf As Long
Private Sn As Long
Private SH As Long
Private SR As Long
Private ST As Long
Private tmin As Single
Private tc As Single

Private Sub Command1_Click(Index As Integer)
    Dim strUsu As String
    Dim strMod As String
    Dim lngBri As Long
    Select Case Index
        Case 0
            Unload Me
        Case 1 ' Grabar
            strUsu = Label1(0).Caption
            strMod = Label1(1).Caption
            lngBri = CLng(Label1(3).Caption)
            Brida.BridaNro = CLng(Label1(3).Caption)
            Brida.TipoBrida = strTipo
            Brida.Sketch = frmBridas1.Label1(2).Caption
            Brida.Funcion = Label1(2).Caption
            If IsNumeric(frmModelo.Text1(0).Text) Then Brida.P = CSng(frmModelo.Text1(0).Text)
            If IsNumeric(frmModelo.Text1(1).Text) Then Brida.Temp = CLng(frmModelo.Text1(1).Text)
            Brida.A = frmBridas1.Text1(0).Text
            Brida.B = frmBridas1.Text1(1).Text
            Brida.C = frmBridas1.Text1(2).Text
            Brida.G = frmBridas1.Text1(3).Text
            Brida.go = frmBridas1.Text1(4).Text
            Brida.g1 = frmBridas1.Text1(5).Text
            Brida.h = frmBridas1.Text1(6).Text
            Brida.cf = frmBridas1.Text1(7).Text
            Brida.MaterBrida = frmBridas2.Combo1(0).Text
            Brida.Sfa = frmBridas2.Text2(0).Text
            Brida.Sfd = frmBridas2.Text2(1).Text
            Brida.MaterCuello = frmBridas2.Combo1(1).Text
            Brida.Sna = frmBridas2.Text2(2).Text
            Brida.Snd = frmBridas2.Text2(3).Text
            Brida.MaterBulon = frmBridas2.Combo1(2).Text
            Brida.Sba = frmBridas2.Text2(4).Text
            Brida.Sbd = frmBridas2.Text2(5).Text
            Brida.MaterJta = frmBridas2.Combo2(0).Text
            Brida.ClaseJta = frmBridas2.Combo2(1).Text
            ' Brida.FacingSketch = frmBridas2.Combo2(1).Text
            Brida.m = frmBridas2.Label3(0).Caption
            Brida.yo = frmBridas2.Label3(1).Caption
            'Brida.Columna = frmBridas2.Label3(0).Caption
            Brida.N = frmBridas2.Text5.Text
            Brida.bo = frmBridas2.Label3(2).Caption
            If IsNumeric(frmBridas3.Label4(0).Caption) Then Brida.Wm1 = CLng(frmBridas3.Label4(0).Caption)
            If IsNumeric(frmBridas3.Label4(1).Caption) Then Brida.Wm2 = CLng(frmBridas3.Label4(1).Caption)
            If IsNumeric(frmBridas3.Label4(4).Caption) Then Brida.W = CLng(frmBridas3.Label4(4).Caption)
            If IsNumeric(frmBridas3.Label4(2).Caption) Then Brida.Am1 = CSng(frmBridas3.Label4(2).Caption)
            If IsNumeric(frmBridas3.Label4(3).Caption) Then Brida.Am2 = CSng(frmBridas3.Label4(3).Caption)
            Brida.NormaBulon = frmBridas3.Combo3(0).Text & ""
            Brida.Medida = frmBridas3.Combo3(1).Text & ""
            If IsNumeric(frmBridas3.Label5(1).Caption) Then Brida.Abu = CSng(frmBridas3.Label5(1).Caption)
            If IsNumeric(frmBridas3.Combo3(2).Text) Then Brida.Nb = CLng(frmBridas3.Combo3(2).Text)
            If IsNumeric(Label6(0).Caption) Then Brida.HDo = CLng(Label6(0).Caption)
            If IsNumeric(Label6(1).Caption) Then Brida.hD = CSng(Label6(1).Caption)
            If IsNumeric(Label6(2).Caption) Then Brida.HGo = CLng(Label6(2).Caption)
            If IsNumeric(Label6(3).Caption) Then Brida.hG = CSng(Label6(3).Caption)
            If IsNumeric(Label6(4).Caption) Then Brida.HTo = CLng(Label6(4).Caption)
            If IsNumeric(Label6(5).Caption) Then Brida.hT = CSng(Label6(5).Caption)
            If IsNumeric(Label6(6).Caption) Then Brida.Mo1 = CLng(Label6(6).Caption)
            If IsNumeric(Label6(9).Caption) Then Brida.Mo2 = CLng(Label6(9).Caption)
            If IsNumeric(Text3.Text) Then Brida.tnom = CSng(Text3.Text)
            If IsNumeric(Label7(0).Caption) Then Brida.tmin = CSng(Label7(0).Caption)
            If IsNumeric(Label7(10).Caption) Then Brida.tc = CSng(Label7(10).Caption)
            If IsNumeric(Label7(3).Caption) Then Brida.ST = CLng(Label7(3).Caption)
            
            
            
            Brida.Save strUsu, strMod, lngBri
        Case 2
            Unload Me
            Unload frmBridas3
            Unload frmBridas2
            Unload frmBridas1
    End Select
End Sub

Private Sub Command7_Click()
    Dim tc As Single
    tc = CSng(Text3.Text)
    If tc > 0 Then
        ST = Brida.STº(strTipo, A, B, go, g1, h, mo, tc, SR, SH)
        Label7(1).Caption = SH
        Label7(2).Caption = SR
        Label7(3).Caption = ST
    Else
    
    End If
    
End Sub

Private Sub Form_Load()
    Dim strUsu As String
    Dim strMod As String
    Dim strFun As String
    Dim lngBri As String
    Dim rst As DAO.Recordset
    Me.Height = 6855
    Me.Width = 8025
    Me.Left = frmBridas3.Left
    Me.Top = frmBridas3.Top
    strUsu = frmModelo.Combo1(0).Text
    strMod = frmModelo.Combo1(1).Text
    strFun = frmBridas1.Text4.Text
    lngBri = frmBridas1.Label1(3).Caption
    strTipo = frmBridas1.Label1(4).Caption
    Label1(0).Caption = strUsu
    Label1(1).Caption = strMod
    Label1(2).Caption = strFun
    Label1(3).Caption = lngBri
    Set Brida = New clsBrida
    Wm1 = CLng(frmBridas3.Label4(0).Caption)
    P = CSng(frmModelo.Text1(0).Text) * 14.2233
    A = CSng(frmBridas1.Text1(0).Text)
    B = CSng(frmBridas1.Text1(1).Text)
    C = CSng(frmBridas1.Text1(2).Text)
    G = CSng(frmBridas1.Text1(3).Text)
    go = CSng(frmBridas1.Text1(4).Text)
    g1 = CSng(frmBridas1.Text1(5).Text)
    W = CLng(frmBridas3.Label4(4).Caption)
    Mo1 = Brida.Mo1º(strTipo, Wm1, P, G, B, C, go, g1, hD, hT, hG, HDo, HTo, HGo, A)
    Mo1 = Abs(Mo1)
    Label6(6).Caption = Format(Mo1, "0.0")
    Label6(0).Caption = Format(HDo, "0")
    Label6(1).Caption = Format(hD, "0.000")
    Label6(2).Caption = Format(HGo, "0")
    Label6(3).Caption = Format(hG, "0.000")
    Label6(4).Caption = Format(HTo, "0")
    Label6(5).Caption = Format(hT, "0.000")
    Mo2 = Brida.Mo2º(W, G, C)
    Mo2 = Abs(Mo2)
    Label6(9).Caption = Format(Mo2, "0.0")
    Label6(7).Caption = Format(W, "0")
    Label6(8).Caption = Format(hG, "0.000")
    ' Tensiones
    FormFill lngBri
End Sub
'
Private Sub Form_Unload(Cancel As Integer)
    Set Brida = Nothing
End Sub
'
Private Sub FormFill(ByVal lngBri As Long)
    Dim I As Integer
    If Label1(0).Caption <> "" And Label1(1).Caption <> "" Then
        Dim rst As DAO.Recordset
        Set rst = Brida.GetData(Label1(0).Caption, Label1(1).Caption, lngBri)
        With rst
            If .EOF And .BOF Then
                FormClear
            Else
                If Mo1 >= Mo2 Then
                    mo = Mo1
                    Sf = CLng(frmBridas2.Text2(1).Text)
                    Sn = CLng(frmBridas2.Text2(3).Text)
                Else
                    mo = Mo2
                    Sf = CLng(frmBridas2.Text2(0).Text)
                    Sn = CLng(frmBridas2.Text2(2).Text)
                End If
                h = CSng(frmBridas1.Text1(6).Text)
                tmin = Brida.tminº(strTipo, A, B, go, g1, h, mo, Sf)
                Label7(0).Caption = Format(tmin, "0.000")
                cf = frmBridas1.Text1(7).Text
                Label7(9).Caption = Format(cf, "0.000")
                Label7(10).Caption = Format(tmin + cf, "0.000")
                Text3.Text = !tc
                Label7(1).Caption = !SH
                Label7(2).Caption = !SR
                Label7(3).Caption = !ST
            End If
        End With
    End If
    rst.Close
    Set rst = Nothing
End Sub
'
Private Sub FormClear()
'
'
End Sub
