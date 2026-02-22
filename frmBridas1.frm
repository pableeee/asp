VERSION 5.00
Begin VB.Form frmBridas1 
   ClientHeight    =   6345
   ClientLeft      =   45
   ClientTop       =   300
   ClientWidth     =   7905
   Icon            =   "frmBridas1.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6345
   ScaleWidth      =   7905
   Visible         =   0   'False
   Begin VB.Frame Frame1 
      Caption         =   "Dimensiones de la Brida"
      Height          =   3975
      Index           =   2
      Left            =   3960
      TabIndex        =   14
      Tag             =   "22"
      Top             =   1800
      Width           =   3855
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   7
         Left            =   3120
         TabIndex        =   45
         Tag             =   "46"
         Top             =   2880
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   6
         Left            =   3120
         TabIndex        =   44
         Tag             =   "43"
         Top             =   2520
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   5
         Left            =   3120
         TabIndex        =   43
         Tag             =   "40"
         Top             =   2160
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   4
         Left            =   3120
         TabIndex        =   42
         Tag             =   "37"
         Top             =   1800
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   3
         Left            =   3120
         TabIndex        =   41
         Tag             =   "34"
         Top             =   1440
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   2
         Left            =   3120
         TabIndex        =   40
         Tag             =   "31"
         Top             =   1080
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   1
         Left            =   3120
         TabIndex        =   39
         Tag             =   "28"
         Top             =   720
         Width           =   615
      End
      Begin VB.CommandButton Command6 
         Caption         =   "inch"
         Height          =   255
         Index           =   0
         Left            =   3120
         TabIndex        =   38
         Tag             =   "25"
         Top             =   360
         Width           =   615
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   0
         Left            =   2280
         TabIndex        =   6
         Tag             =   "24"
         Top             =   360
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   1
         Left            =   2280
         TabIndex        =   7
         Tag             =   "27"
         Top             =   720
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   2280
         TabIndex        =   8
         Tag             =   "30"
         Top             =   1080
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   3
         Left            =   2280
         TabIndex        =   9
         Tag             =   "33"
         Top             =   1440
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   4
         Left            =   2280
         TabIndex        =   10
         Tag             =   "36"
         Top             =   1800
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   5
         Left            =   2280
         TabIndex        =   11
         Tag             =   "39"
         Top             =   2160
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   7
         Left            =   2280
         TabIndex        =   13
         Tag             =   "45"
         Top             =   2880
         Width           =   732
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   6
         Left            =   2280
         TabIndex        =   12
         Tag             =   "42"
         Top             =   2520
         Width           =   732
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor de Corrosión cf:"
         Height          =   255
         Index           =   60
         Left            =   240
         TabIndex        =   35
         Tag             =   "44"
         Top             =   2880
         Width           =   2415
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Longitud del Cuello h:"
         Height          =   255
         Index           =   25
         Left            =   240
         TabIndex        =   34
         Tag             =   "41"
         Top             =   2520
         Width           =   2055
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Mayor Cuello g1:"
         Height          =   255
         Index           =   24
         Left            =   240
         TabIndex        =   33
         Tag             =   "38"
         Top             =   2160
         Width           =   2295
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Espesor Menor Cuello go:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   32
         Tag             =   "35"
         Top             =   1800
         Width           =   2295
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diám.Reacción Junta G:"
         Height          =   255
         Index           =   22
         Left            =   240
         TabIndex        =   31
         Tag             =   "32"
         Top             =   1440
         Width           =   2175
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diámetro Bulones C:"
         Height          =   255
         Index           =   21
         Left            =   240
         TabIndex        =   30
         Tag             =   "29"
         Top             =   1080
         Width           =   2055
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Dimetro Interior B o B':"
         Height          =   255
         Index           =   20
         Left            =   240
         TabIndex        =   29
         Tag             =   "26"
         Top             =   720
         Width           =   2295
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diámetro Exterior A:"
         Height          =   255
         Index           =   19
         Left            =   240
         TabIndex        =   28
         Tag             =   "23"
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tipo de Brida"
      Height          =   3975
      Index           =   1
      Left            =   120
      TabIndex        =   18
      Tag             =   "12"
      Top             =   1800
      Width           =   3735
      Begin VB.OptionButton Option1 
         Caption         =   "Reversa"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   1
         Tag             =   "14"
         Top             =   600
         Width           =   2175
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Normal"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   0
         Tag             =   "13"
         Top             =   240
         Width           =   2175
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   1
         Left            =   2880
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas1.frx":0442
         Style           =   1  'Graphical
         TabIndex        =   3
         Tag             =   "17"
         Top             =   1440
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   3
         Left            =   2880
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas1.frx":0884
         Style           =   1  'Graphical
         TabIndex        =   5
         Tag             =   "19"
         Top             =   2640
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   2
         Left            =   2880
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas1.frx":0CC6
         Style           =   1  'Graphical
         TabIndex        =   4
         Tag             =   "18"
         Top             =   2040
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   0
         Left            =   2880
         MaskColor       =   &H8000000F&
         Picture         =   "frmBridas1.frx":1108
         Style           =   1  'Graphical
         TabIndex        =   2
         Tag             =   "16"
         Top             =   840
         Width           =   495
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   4
         Left            =   1200
         TabIndex        =   47
         Tag             =   "21"
         Top             =   3240
         Width           =   1455
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   1200
         TabIndex        =   27
         Tag             =   "21"
         Top             =   2880
         Width           =   1455
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "App.2 Fig.: "
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   26
         Tag             =   "20"
         Top             =   2880
         Width           =   1215
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1815
         Left            =   240
         Stretch         =   -1  'True
         Tag             =   "15"
         Top             =   960
         Width           =   2055
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Identificación de la Brida"
      Height          =   1575
      Index           =   0
      Left            =   120
      TabIndex        =   17
      Tag             =   "4"
      Top             =   120
      Width           =   7695
      Begin VB.TextBox Text4 
         Height          =   285
         Left            =   1680
         TabIndex        =   36
         Tag             =   "10"
         Top             =   1080
         Width           =   4335
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   6240
         TabIndex        =   46
         Tag             =   "11"
         Top             =   1080
         Width           =   495
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Función:"
         Height          =   255
         Index           =   1
         Left            =   600
         TabIndex        =   37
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
         TabIndex        =   25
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
         TabIndex        =   24
         Tag             =   "6"
         Top             =   360
         Width           =   4335
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Plano y Posición:"
         Height          =   252
         Index           =   54
         Left            =   840
         TabIndex        =   23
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
         TabIndex        =   22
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
         TabIndex        =   21
         Tag             =   "5"
         Top             =   360
         Width           =   975
      End
      Begin VB.Label lblEtiqueta 
         Caption         =   "Diámetro:"
         Height          =   252
         Index           =   58
         Left            =   840
         TabIndex        =   20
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
         TabIndex        =   19
         Tag             =   "7"
         Top             =   720
         Width           =   615
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Siguiente"
      Height          =   372
      Index           =   2
      Left            =   6000
      TabIndex        =   16
      Tag             =   "3"
      Top             =   5880
      Width           =   1812
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   372
      Index           =   1
      Left            =   4080
      TabIndex        =   15
      Tag             =   "2"
      Top             =   5880
      Width           =   1812
   End
End
Attribute VB_Name = "frmBridas1"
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
Private strTipo As String
Private lngIndex As Double
Private sngP As Single ' Presion maxima admisible
Private lngTC As Long ' Temperatura en ºC

Private Sub Command1_Click(Index As Integer)
    Select Case Index
        Case 1
            Unload Me
        Case 2
            frmBridas2.Show vbModal
    End Select
End Sub

Private Sub Command2_Click(Index As Integer)
    If Option1(0).Value Then
        Select Case Index
            Case 0
                lngIndex = 0
            Case 1
                If lngIndex <> 0 Then
                    lngIndex = lngIndex - 1
                End If
            Case 2
                If lngIndex < 19 Then
                    lngIndex = lngIndex + 1
                End If
            Case 3
                lngIndex = 19
        End Select
    Else
        Select Case Index
            Case 0
                lngIndex = 20
            Case 1
                If lngIndex = 21 Then
                    lngIndex = lngIndex - 1
                End If
            Case 2
                If lngIndex = 20 Then
                    lngIndex = lngIndex + 1
                End If
            Case 3
                lngIndex = 21
        End Select
    End If
    Brida.TipoBrida = strSketch(lngIndex)
    strPicture = strPath + "Imagenes\Brida" + strSketch(lngIndex) + ".jpg"
    Image1.Picture = LoadPicture(strPicture)
    Label1(2).Caption = strSketch(lngIndex)
    strTipo = Brida.LOIº(Label1(2).Caption)
    If Option1(0).Value = True Then
        strTipo = strTipo & " NORMAL"
    Else
        strTipo = strTipo & " REVERSA"
    End If
    Label1(4).Caption = strTipo
    Text1(0).SetFocus
End Sub

Private Sub Form_Load()
    Dim strUsu As String
    Dim strMod As String
    Dim lngBri As String
    Dim rst As DAO.Recordset
    Me.Height = 6855
    Me.Width = 8025
    Me.Left = frmModelo.Left + 330
    Me.Top = frmModelo.Top + 330
    strUsu = frmModelo.Combo1(0).Text
    strMod = frmModelo.Combo1(1).Text
    lngBri = Val(Right(frmModelo.List1.Text, 1))
    Label1(0).Caption = strUsu
    Label1(1).Caption = strMod
    Label1(3).Caption = lngBri
    strSketch(0) = "1"
    strSketch(1) = "1a"
    strSketch(2) = "2"
    strSketch(3) = "2a"
    strSketch(4) = "3"
    strSketch(5) = "3a"
    strSketch(6) = "4"
    strSketch(7) = "4a"
    strSketch(8) = "5"
    strSketch(9) = "6"
    strSketch(10) = "6a"
    strSketch(11) = "6b"
    strSketch(12) = "7"
    strSketch(13) = "8"
    strSketch(14) = "8a"
    strSketch(15) = "9"
    strSketch(16) = "9a"
    strSketch(17) = "10"
    strSketch(18) = "10a"
    strSketch(19) = "11"
    strSketch(20) = "Rev-Int"
    strSketch(21) = "Rev-Loos"
    Set Brida = New clsBrida
    FormFill lngBri
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set Brida = Nothing
End Sub

Private Sub Option1_Click(Index As Integer)
    Select Case Index
        Case 0
            Brida.TipoBrida = strSketch(0)
            strPicture = strPath & "Imagenes\Brida" + strSketch(0) + ".jpg"
        Case 1
            Brida.TipoBrida = strSketch(20)
            strPicture = strPath + "Imagenes\Brida" + strSketch(20) + ".jpg"
    End Select
    Image1.Picture = LoadPicture(strPicture)
    Label1(2).Caption = strSketch(lngIndex)
End Sub

Private Sub Text1_GotFocus(Index As Integer)
'    SendKeys "{End}+{Home}"
End Sub

Private Sub FormFill(ByVal lngBri As Long)
    Dim I As Integer
    If Label1(0).Caption <> "" And Label1(1).Caption <> "" Then
        Dim rst As DAO.Recordset
        Set rst = Brida.GetData(Label1(0).Caption, Label1(1).Caption, lngBri)
        With rst
            If .EOF And .BOF Then
                FormClear
            Else
                If IsNull(!TipoBrida) Then
                
                Else
                    If Mid(!TipoBrida, Len(!TipoBrida), 1) = "L" Then
                        Option1(0).Value = True
                        For I = 0 To 19
                            If strSketch(I) = !Sketch Then
                                strPicture = strPath + "\Imagenes\Brida" + !Sketch + ".jpg"
                                Image1.Picture = LoadPicture(strPicture)
                            End If
                        Next
                    Else
                        Option1(1).Value = True
                        For I = 20 To 21
                            If strSketch(I) = !Sketch Then
                                strPicture = strPath + "Imagenes\Brida" + !Sketch + ".jpg"
                                Image1.Picture = LoadPicture(strPicture)
                            End If
                        Next
                    End If
                End If
                Text4.Text = !Funcion & ""
                Label1(2).Caption = !Sketch & ""
                Label1(4).Caption = !TipoBrida
                Text1(0).Text = Format(!A, "0.000")
                Text1(1).Text = Format(!B, "0.000")
                Text1(2).Text = Format(!C, "0.000")
                Text1(3).Text = Format(!G, "0.000")
                Text1(4).Text = Format(!go, "0.000")
                Text1(5).Text = Format(!g1, "0.000")
                Text1(6).Text = Format(!h, "0.000")
                Text1(7).Text = Format(!cf, "0.000")
            End If
        End With
    End If
    rst.Close
    Set rst = Nothing
End Sub

Private Sub FormClear()


End Sub
