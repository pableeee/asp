VERSION 5.00
Begin VB.Form frmModelo 
   Caption         =   "Modelos"
   ClientHeight    =   6240
   ClientLeft      =   1065
   ClientTop       =   1350
   ClientWidth     =   7905
   Icon            =   "frmModelo.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6240
   ScaleWidth      =   7905
   Begin VB.Frame Frame3 
      Caption         =   "Apoyos y Material "
      Height          =   1695
      Left            =   3960
      TabIndex        =   46
      Top             =   3960
      Width           =   3855
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   8
         ItemData        =   "frmModelo.frx":0442
         Left            =   1320
         List            =   "frmModelo.frx":0444
         Sorted          =   -1  'True
         TabIndex        =   48
         Top             =   720
         Width           =   2415
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   7
         ItemData        =   "frmModelo.frx":0446
         Left            =   840
         List            =   "frmModelo.frx":0448
         Sorted          =   -1  'True
         TabIndex        =   47
         Top             =   360
         Width           =   2895
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Material:"
         Height          =   315
         Index           =   9
         Left            =   240
         TabIndex        =   52
         Top             =   1080
         Width           =   735
      End
      Begin VB.Label Label2 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   3
         Left            =   840
         TabIndex        =   51
         Top             =   1080
         Width           =   2895
      End
      Begin VB.Label Label1 
         Caption         =   "Dimensiones:"
         Height          =   315
         Index           =   11
         Left            =   240
         TabIndex        =   50
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   4
         Left            =   240
         TabIndex        =   49
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   375
      Index           =   3
      Left            =   6000
      TabIndex        =   20
      Top             =   5760
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   4080
      TabIndex        =   19
      Top             =   5760
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2160
      TabIndex        =   18
      Top             =   5760
      Width           =   1815
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   17
      Top             =   5760
      Width           =   1935
   End
   Begin VB.Frame Frame1 
      Caption         =   "Otras Características"
      Height          =   1695
      Index           =   5
      Left            =   120
      TabIndex        =   33
      Top             =   3960
      Width           =   3735
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   2
         Left            =   2640
         TabIndex        =   9
         Top             =   480
         Width           =   975
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   3
         Left            =   3240
         Picture         =   "frmModelo.frx":044A
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   960
         Width           =   375
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Nominal"
         Height          =   255
         Index           =   1
         Left            =   2640
         TabIndex        =   45
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Calculada"
         Height          =   255
         Index           =   0
         Left            =   1560
         TabIndex        =   44
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   1560
         TabIndex        =   39
         Top             =   1200
         Width           =   975
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   1560
         TabIndex        =   38
         Top             =   840
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Peso (kg):"
         Height          =   255
         Index           =   14
         Left            =   240
         TabIndex        =   37
         Top             =   1200
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Capacidad (m³):"
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   36
         Top             =   480
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   1560
         TabIndex        =   35
         Top             =   480
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Desarrollo (m²):"
         Height          =   255
         Index           =   12
         Left            =   240
         TabIndex        =   34
         Top             =   840
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Configuración del Modelo"
      Height          =   2055
      Index           =   2
      Left            =   3960
      TabIndex        =   29
      Top             =   1800
      Width           =   3852
      Begin VB.Frame Frame2 
         Caption         =   "Disposición"
         Height          =   975
         Left            =   2160
         TabIndex        =   43
         Top             =   240
         Width           =   1575
         Begin VB.OptionButton Option1 
            Caption         =   "Horizontal"
            Height          =   255
            Index           =   0
            Left            =   240
            TabIndex        =   12
            Top             =   240
            Value           =   -1  'True
            Width           =   1095
         End
         Begin VB.OptionButton Option1 
            Caption         =   "Vertical"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   13
            Top             =   600
            Width           =   1215
         End
      End
      Begin VB.CommandButton Command2 
         Height          =   495
         Index           =   2
         Left            =   3360
         Picture         =   "frmModelo.frx":0754
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   1320
         Width           =   375
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         ItemData        =   "frmModelo.frx":0A5E
         Left            =   120
         List            =   "frmModelo.frx":0A7A
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   240
         Width           =   1935
      End
      Begin VB.ListBox List1 
         Height          =   1230
         ItemData        =   "frmModelo.frx":0B01
         Left            =   120
         List            =   "frmModelo.frx":0B03
         Sorted          =   -1  'True
         TabIndex        =   11
         Top             =   600
         Width           =   1935
      End
      Begin VB.CommandButton Command2 
         Caption         =   "<"
         Height          =   255
         Index           =   0
         Left            =   2160
         TabIndex        =   14
         Top             =   1560
         Width           =   495
      End
      Begin VB.CommandButton Command2 
         Caption         =   ">"
         Height          =   255
         Index           =   1
         Left            =   2760
         TabIndex        =   15
         Top             =   1560
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos para el Cálculo del Modelo"
      Height          =   2055
      Index           =   1
      Left            =   120
      TabIndex        =   25
      Top             =   1800
      Width           =   3732
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   1
         Left            =   1800
         TabIndex        =   6
         Top             =   720
         Width           =   975
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   288
         Index           =   0
         Left            =   1800
         TabIndex        =   5
         Top             =   360
         Width           =   975
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   5
         ItemData        =   "frmModelo.frx":0B05
         Left            =   1800
         List            =   "frmModelo.frx":0B07
         Sorted          =   -1  'True
         TabIndex        =   7
         Top             =   1080
         Width           =   1815
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   6
         ItemData        =   "frmModelo.frx":0B09
         Left            =   1800
         List            =   "frmModelo.frx":0B13
         Sorted          =   -1  'True
         TabIndex        =   8
         Top             =   1440
         Width           =   1815
      End
      Begin VB.CommandButton Command3 
         Caption         =   "ºC"
         Height          =   255
         Index           =   1
         Left            =   2880
         TabIndex        =   32
         Top             =   720
         Width           =   735
      End
      Begin VB.CommandButton Command3 
         Height          =   255
         Index           =   0
         Left            =   2880
         TabIndex        =   31
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Norma de Aplicación:"
         Height          =   255
         Index           =   7
         Left            =   120
         TabIndex        =   42
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Servicio:"
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   41
         Top             =   1440
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Temp. Máx. Consid.:"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   27
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label1 
         Caption         =   "Presión Máx. Adm.:"
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   26
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos Generales del Modelo"
      Height          =   1575
      Index           =   0
      Left            =   120
      TabIndex        =   22
      Top             =   120
      Width           =   7692
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "frmModelo.frx":0B28
         Left            =   5625
         List            =   "frmModelo.frx":0B2A
         Sorted          =   -1  'True
         TabIndex        =   3
         Top             =   720
         Width           =   1815
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   4
         ItemData        =   "frmModelo.frx":0B2C
         Left            =   5640
         List            =   "frmModelo.frx":0B2E
         Sorted          =   -1  'True
         TabIndex        =   4
         Top             =   1080
         Width           =   1815
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmModelo.frx":0B30
         Left            =   960
         List            =   "frmModelo.frx":0B32
         Sorted          =   -1  'True
         TabIndex        =   0
         Top             =   360
         Width           =   6495
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmModelo.frx":0B34
         Left            =   1560
         List            =   "frmModelo.frx":0B36
         Sorted          =   -1  'True
         TabIndex        =   2
         Top             =   1080
         Width           =   3135
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmModelo.frx":0B38
         Left            =   960
         List            =   "frmModelo.frx":0B3A
         TabIndex        =   1
         Top             =   720
         Width           =   3735
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo:"
         Height          =   315
         Index           =   6
         Left            =   4800
         TabIndex        =   40
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Fabricante:"
         Height          =   315
         Index           =   8
         Left            =   4800
         TabIndex        =   30
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Fluido Contenido:"
         Height          =   315
         Index           =   5
         Left            =   240
         TabIndex        =   28
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo:"
         Height          =   315
         Index           =   0
         Left            =   240
         TabIndex        =   24
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario:"
         Height          =   315
         Index           =   1
         Left            =   240
         TabIndex        =   23
         Top             =   360
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmModelo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim blnChange As Boolean
Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Fluido As clsFluido
Private Envol As clsEnvol
Private Toris As clsToris
Private Elipt As clsElipt
Private Conic As clsConic
Private Esfer As clsEsfer
Private Tapa As clsTapa
Private Brida As clsBrida

Private Sub Combo1_Change(Index As Integer)
    Select Case Index
        Case 1
            FormClear
        Case 2
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" Then
                FormFill
            End If
    End Select
End Sub

Private Sub Combo1_Click(Index As Integer)
    Dim rstMod As DAO.Recordset
    Dim rstID As DAO.Recordset
    Select Case Index
        Case 0 ' Selecciona el
            ModLoad
        Case 1 ' Selecciona el Modelo
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" Then
                FormFill
            End If
        Case 5
            If Combo1(5).Text = "IRAM 2526/97" Then
                Label1(2).Caption = "Presión de P.H.:"
                Label1(2).ForeColor = RGB(255, 0, 0)
                Command3(0).Caption = "MPa"
            ElseIf Combo1(5).Text = "ASME VIII-DIV.1" Then
                Label1(2).Caption = "Presión Máx. Adm.:"
                Label1(2).ForeColor = RGB(0, 255, 0)
                Command3(0).Caption = "Kg/cm2"
            Else
            
            End If
        
    End Select
    blnChange = False
End Sub

Private Sub Command1_Click(Index As Integer)
    Dim strConfig As String
    Dim strMod As String
    Dim I As Integer
    On Error GoTo ErrHandle
    Select Case Index
        Case 0 ' Save
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" Then
                Modelo.Usuario = Combo1(0).Text & ""
                strMod = Combo1(1).Text & ""
                Modelo.Modelo = strMod
                Modelo.Fluido = Combo1(2).Text & ""
                Modelo.Fabricante = Combo1(3).Text & ""
                Modelo.Modd = Combo1(4).Text & ""
                If IsNumeric(Text1(0).Text) Then Modelo.PresionMaxAdm = CSng(Text1(0).Text)
                If IsNumeric(Text1(1).Text) Then Modelo.TempMaxAdm = CLng(Text1(1).Text)
                Modelo.Codigo = Combo1(5).Text & ""
                Modelo.Servicio = Combo1(6).Text & ""
                If IsNumeric(Text1(2).Text) Then Modelo.CapacNom = CSng(Text1(2).Text)
                For I = 0 To List1.ListCount - 1
                    List1.ListIndex = I
                    strConfig = strConfig + Mid(List1.Text, 1, 1)
                Next
                Modelo.Config = strConfig & ""
                If Option1(0).Value Then
                    Modelo.Dispos = "HORIZONTAL"
                Else
                    Modelo.Dispos = "VERTICAL"
                End If
                If IsNumeric(Label2(0).Caption) Then Modelo.Capacidad = CSng(Label2(0).Caption)
                If IsNumeric(Label2(1).Caption) Then Modelo.Desarrollo = CSng(Label2(1).Caption)
                If IsNumeric(Label2(2).Caption) Then Modelo.Peso = CSng(Label2(2).Caption)
                Modelo.Material = Label2(3).Caption
                Modelo.TipoAp = Combo1(7).Text
                Modelo.DimAp = Combo1(8).Text
                Modelo.Save Combo1(0).Text, Combo1(1).Text
                ModLoad
                For I = 0 To Combo1(1).ListCount - 1
                    If Combo1(1).List(I) = strMod Then
                        Combo1(1).ListIndex = I
                        I = Combo1(1).ListCount
                    End If
                Next
                FormFill
                blnChange = False
            Else
                MsgBox ", Usuario y Modelo deben estar definidos", vbInformation + vbOKOnly, "Identificación del Modelo"
            End If
        Case 1 ' Cancel
            FormFill
        Case 2 ' Delete
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" Then
                Modelo.Delete Combo1(0).Text, Combo1(1).Text
            End If
        Case 3 ' Unload
            If blnChange = True Then
                If MsgBox("Desea guardar el modelo antes de cerrar? ", vbInformation + vbOKCancel, "Guardar Modelo") = vbOK Then
                End If
            End If
            Unload Me
    End Select
    Exit Sub
ErrHandle:
    If Err.Number = 91 Then
        MsgBox "Debe seleccionar un registro", vbInformation + vbOKOnly
    Else
        Resume Next
    End If
End Sub

Private Sub Command2_Click(Index As Integer)
    Dim X As Integer
    Dim I As Integer
    Dim lngNro As Integer
    Dim str1 As String
    Dim str2 As String
    Select Case Index
        Case 0 'Agregar componente
            If Combo2.Text <> "" Then
                For I = 0 To List1.ListCount - 1
                    lngNro = 0
                    List1.ListIndex = I
                    If Mid(List1.Text, 1, 1) = Mid(Combo2.Text, 1, 1) Then
                        lngNro = 0
                        lngNro = Val(Right(List1.Text, 1))
                        lngNro = lngNro + 1
                    End If
                Next
                If lngNro = 0 Then
                    List1.AddItem Combo2.Text
                Else
                    List1.AddItem Combo2.Text & str(lngNro)
                End If
            Else
                MsgBox "Debe seleccionar un componente", vbInformation + vbOKOnly, ProgTitle
            End If
        Case 1 'Quitar componente
            Do While X < List1.ListCount
                If List1.Selected(X) Then
                    If MsgBox("Está seguro de quitar el componente", vbQuestion + vbYesNo, ProgTitle) = vbYes Then
                        Select Case Mid(List1.Text, 1, 1)
                            Case "1" ' Eliminar Envolvente
                                Set Envol = New clsEnvol
                                Envol.Delete Combo1(0).Text, Combo1(1).Text
                            Case "2"
                                Set Toris = New clsToris
                                Toris.Delete Combo1(0).Text, Combo1(1).Text
                            Case "3"
                                Set Elipt = New clsElipt
                                Elipt.Delete Combo1(0).Text, Combo1(1).Text
                            Case "4"
                                Set Conic = New clsConic
                                Conic.Delete Combo1(0).Text, Combo1(1).Text
                            Case "5"
                                Set Esfer = New clsEsfer
                                Esfer.Delete Combo1(0).Text, Combo1(1).Text
                            Case "6"
                                Set Tapa = New clsTapa
                                Tapa.Delete Combo1(0).Text, Combo1(1).Text
                            Case "7"
                                Set Brida = New clsBrida
                                Brida.Delete Combo1(0).Text, Combo1(1).Text
                        End Select
                        List1.RemoveItem X
                    End If
                Else
                    X = X + 1
                End If
            Loop

        Case 2 'Calcular el componente selecionado
            If blnChange = True Then
                MsgBox "Debe Guardar el Modelo antes de pasar al Cálculo", vbInformation + vbOKOnly, "Guardar Modelo"
                Exit Sub
            End If
            If Text1(0).Text <> "" And Text1(1).Text <> "" Then
                If Mid(List1.Text, 1, 1) <> "" Then
                    Select Case Mid(List1.Text, 1, 1)
                        Case "1"
                            frmEnvolv.Show vbModal
                        Case "2"
                            frmToris.Show vbModal
                        Case "3"
                            frmEliptico.Show vbModal
                        Case "4"
                            frmConico.Show vbModal
                        Case "5"
                            frmEsfer.Show vbModal
                        Case "6"
                            frmTapa.Show vbModal
                        Case "7"
                            ' frmBridas1.Show vbModal
                        Case 8
                            'frmPlaca.Show vbModal
                    End Select
                Else
                    MsgBox "Debe seleccionar un componente " & vbCrLf & "para realizar el cálculo", vbInformation + vbOKOnly, ProgTitle
                End If
            Else
                MsgBox "Debe ingresar los datos de Presión y Tempetatura", vbInformation + vbOKOnly, "Faltan Datos"
                Exit Sub
            End If
        Case 3 ' Calcular Capacidad, Desarrollo y Peso
            Dim strConf As String
            Dim strCod As String
            Dim sngDesEnv As Single
            Dim sngVolEnv As Single
            Dim sngPesEnv As Single
            Dim strMater As String
            Dim lngCan As Long
            Dim sngDesTor As Single
            Dim sngVolTor As Single
            Dim sngPesTor As Single
            Dim sngDesElp As Single
            Dim sngVolElp As Single
            Dim sngPesElp As Single
            Dim sngDesEsf As Single
            Dim sngVolEsf As Single
            Dim sngPesEsf As Single
            Dim sngDesTap As Single
            Dim sngVolTap As Single
            Dim sngPesTap As Single
            Dim sngDesCon As Single
            Dim sngVolCon As Single
            Dim sngPesCon As Single
            Dim rst As DAO.Recordset
            If Combo1(0).Text <> "" And Combo1(0).Text <> "" And Combo1(0).Text <> "" Then
                Set rst = Modelo.GetData(Combo1(0).Text, Combo1(1).Text)
                strConf = rst!Config
                strCod = rst!Codigo
            Else
                MsgBox "Debe seleccionar un modelo", vbOKOnly + vbInformation, "Modelo no seleccionado"
                Exit Sub
            End If
            If strCod = "ASME VIII-DIV.1" Then
                Set Envol = New clsEnvol
                Set rst = Envol.GetData(Combo1(0).Text, Combo1(1).Text)
                With rst
                    sngDesEnv = rst!DesarEnv
                    sngVolEnv = rst!VolumEnv
                    sngPesEnv = rst!PesoEnv
                    strMater = rst!AceroEnv
                End With
                Select Case strConf
                    Case 12 ' Cabezales Torisfericos
                        Set Toris = New clsToris
                        Set rst = Toris.GetData(Combo1(0).Text, Combo1(1).Text)
                        With rst
                            lngCan = rst!Cantidad
                            sngDesTor = rst!Desarrollo
                            sngVolTor = rst!Capacidad
                            sngPesTor = rst!Peso
                            strMater = strMater & "/" & rst!AceroTor
                        End With
                        Label2(0).Caption = Format(sngVolEnv + sngVolTor * lngCan, "0.000")
                        Label2(1).Caption = Format(sngDesEnv + sngDesTor * lngCan, "0.000")
                        Label2(2).Caption = Format(sngPesEnv + sngPesTor * lngCan, "0")
                        Label2(3).Caption = strMater
                    Case 124 ' Cabezales Torisferico/Toriconico
                        Set Toris = New clsToris
                        Set rst = Toris.GetData(Combo1(0).Text, Combo1(1).Text)
                        With rst
                            sngDesTor = rst!Desarrollo
                            sngVolTor = rst!Capacidad
                            sngPesTor = rst!Peso
                            strMater = strMater & "/" & rst!AceroTor
                        End With
                        Set Conic = New clsConic
                        Set rst = Conic.GetData(Combo1(0).Text, Combo1(1).Text)
                        With rst
                            sngDesCon = rst!Desarrollo
                            sngVolCon = rst!Capacidad
                            sngPesCon = rst!Peso
                            strMater = strMater & "/" & rst!AceroCon
                        End With
                        Label2(0).Caption = Format(sngVolEnv + sngVolTor + sngVolCon, "0.000")
                        Label2(1).Caption = Format(sngDesEnv + sngDesTor + sngDesCon, "0.000")
                        Label2(2).Caption = Format(sngPesEnv + sngPesTor + sngPesCon, "0")
                        Label2(3).Caption = strMater
                    Case 13 ' Cabezales Semielipticos
                        Set Elipt = New clsElipt
                        Set rst = Elipt.GetData(Combo1(0).Text, Combo1(1).Text)
                        With rst
                            lngCan = rst!Cantidad
                            sngDesElp = rst!Desarrollo
                            sngVolElp = rst!Capacidad
                            sngPesElp = rst!Peso
                            strMater = strMater & "/" & rst!AceroElp
                        End With
                        Label2(0).Caption = Format(sngVolEnv + sngVolElp * lngCan, "0.000")
                        Label2(1).Caption = Format(sngDesEnv + sngDesElp * lngCan, "0.000")
                        Label2(2).Caption = Format(sngPesEnv + sngPesElp * lngCan, "0")
                        Label2(3).Caption = strMater
                    Case 134 ' Cabezales Semieliptico/Toriconico
                        Set Elipt = New clsElipt
                        Set rst = Elipt.GetData(Combo1(0).Text, Combo1(1).Text)
                        With rst
                            lngCan = rst!Cantidad
                            sngDesElp = rst!Desarrollo
                            sngVolElp = rst!Capacidad
                            sngPesElp = rst!Peso
                            strMater = strMater & "/" & rst!AceroElp
                        End With
                        Set Conic = New clsConic
                        Set rst = Conic.GetData(Combo1(0).Text, Combo1(1).Text)
                        With rst
                            sngDesCon = rst!Desarrollo
                            sngVolCon = rst!Capacidad
                            sngPesCon = rst!Peso
                            strMater = strMater & "/" & rst!AceroCon
                        End With
                        Label2(0).Caption = Format(sngVolEnv + sngVolElp + sngVolCon, "0.000")
                        Label2(1).Caption = Format(sngDesEnv + sngDesElp + sngDesCon, "0.000")
                        Label2(2).Caption = Format(sngPesEnv + sngPesElp + sngPesCon, "0")
                        Label2(3).Caption = strMater
                    Case 1367 ' Cabezal Semieliptico, Brida y tapa ciega
                        Set Elipt = New clsElipt
                        Set rst = Elipt.GetData(Combo1(0).Text, Combo1(1).Text)
                        With rst
                            lngCan = rst!Cantidad
                            sngDesElp = rst!Desarrollo
                            sngVolElp = rst!Capacidad
                            sngPesElp = rst!Peso
                            strMater = strMater & "/" & rst!AceroElp
                        End With
                        Label2(0).Caption = Format(sngVolEnv + sngVolElp * lngCan, "0.000")
                        Label2(1).Caption = Format(sngDesEnv + sngDesElp * lngCan, "0.000")
                        Label2(2).Caption = Format(sngPesEnv + sngPesElp * lngCan, "0")
                        Label2(3).Caption = strMater
                    Case 15 ' Cabezales Semiesfericos
                        Set Esfer = New clsEsfer
                        Set rst = Esfer.GetData(Combo1(0).Text, Combo1(1).Text)
                        With rst
                            lngCan = rst!Cantidad
                            sngDesEsf = rst!DesarEsf
                            sngVolEsf = rst!VolumEsf
                            sngPesEsf = rst!PesoEsf
                            strMater = strMater & "/" & rst!Acero
                        End With
                        Label2(0).Caption = Format(sngVolEnv + sngVolEsf * lngCan, "0.000")
                        Label2(1).Caption = Format(sngDesEnv + sngDesEsf * lngCan, "0.000")
                        Label2(2).Caption = Format(sngPesEnv + sngPesEsf * lngCan, "0")
                        Label2(3).Caption = strMater
                    Case 16 ' Tapas Planas
                        Set Tapa = New clsTapa
                        Set rst = Tapa.GetData(Combo1(0).Text, Combo1(1).Text)
                        With rst
                            lngCan = rst!Cantidad
                            sngDesTap = rst!DesarTap
                            sngPesTap = rst!PesoTap
                            strMater = strMater & "/" & rst!AceroTap
                        End With
                        Label2(0).Caption = Format(sngVolEnv, "0.000")
                        Label2(1).Caption = Format(sngDesEnv + sngDesTap * lngCan, "0.000")
                        Label2(2).Caption = Format(sngPesEnv + sngPesTap * lngCan, "0")
                        Label2(3).Caption = strMater
                End Select
            ElseIf strCod = "IRAM 2526/97" Then
                Set Envol = New clsEnvol
                Set rst = Envol.GetData(Combo1(0).Text, Combo1(1).Text)
                With rst
                    sngDesEnv = rst!DesarEnv
                    sngVolEnv = rst!VolumEnv
                    sngPesEnv = rst!PesoEnv
                End With
                Label2(0).Caption = Format(sngVolEnv, "0.000")
                Label2(1).Caption = Format(sngDesEnv, "0.000")
                Label2(2).Caption = Format(sngPesEnv, "0")
            End If
    End Select
End Sub

Private Sub Command3_Click(Index As Integer)
    ' Ojo deben usarse las funciones del programa de
    ' unidades en desarrollo
    Select Case Index
        Case 0
            If Command3(0).Caption = "kg/cm²" Then
                ' Deben usarse las funciones de unidades
                Text1(4).Text = Format(CSng(Text1(4).Text) * 14.2233, "0")
                Command3(0).Caption = "psi"
            ElseIf Command3(0).Caption = "psi" Then
                ' Deben usarse las funciones de unidades
                Text1(4).Text = Format(CSng(Text1(4).Text) / 14.2233, "0.0")
                Command3(0).Caption = "kg/cm²"
            End If
        Case 1
            If Command3(1).Caption = "ºC" Then
                ' Deben usarse las funciones de unidades
                Text1(5).Text = Format(CLng(Text1(5).Text) * 9 / 5 + 32, "0")
                Command3(1).Caption = "ºF"
            ElseIf Command3(1).Caption = "ºF" Then
                ' Deben usarse las funciones de unidades
                Text1(5).Text = Format((CLng(Text1(5).Text) - 32) * 5 / 9, "0")
                Command3(1).Caption = "ºC"
            End If
    End Select
End Sub

Private Sub Form_Load()
    Me.Height = 6750
    Me.Width = 8025
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = 1000
    Dim rst As DAO.Recordset
    blnChange = False
    Set Empresa = New clsEmpresa
    Set rst = Empresa.GetList
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(0).AddItem !Empresa
                .MoveNext
            Loop
        End If
    End With
    Set Fluido = New clsFluido
    Set rst = Fluido.GetList
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(2).AddItem !Nombre
                .MoveNext
            Loop
        End If
    End With
    Set Modelo = New clsModelo
    Set rst = Modelo.GetListFab
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(3).AddItem !Fabricante
                .MoveNext
            Loop
        End If
    End With
    Set rst = Modelo.GetListMod
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(4).AddItem !Modd
                .MoveNext
            Loop
        End If
    End With
    Set rst = Modelo.GetListVersion
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(5).AddItem !Codigo
                .MoveNext
            Loop
        End If
    End With

    Set rst = Nothing
End Sub


Private Sub Text1_GotFocus(Index As Integer)
    With Text1(Index)
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub FormClear()
    Text1(0).Text = ""
    Text1(1).Text = ""
    Text1(2).Text = ""
    Combo1(3).ListIndex = -1
    Combo1(5).ListIndex = -1
    Combo1(6).ListIndex = -1
    List1.Clear
    Option1(0).Value = True
    Label2(0).Caption = ""
    Label2(1).Caption = ""
    Label2(2).Caption = ""
    Label2(3).Caption = ""
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim J As Integer
    Dim rst As DAO.Recordset
    Set Modelo = New clsModelo
    Set rst = Modelo.GetData(Combo1(0).Text, Combo1(1).Text)
    FormClear
    With rst
        If Not .EOF And Not .BOF Then
            For I = 0 To Combo1(2).ListCount - 1
                If Combo1(2).List(I) = !Fluido Then
                    Combo1(2).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(3).ListCount - 1
                If Combo1(3).List(I) = !Fabricante Then
                    Combo1(3).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(4).ListCount - 1
                If Combo1(4).List(I) = !Modd Then
                    Combo1(4).ListIndex = I
                End If
            Next
            If !PresionMaxAdm <> 0 Then Text1(0).Text = Format(!PresionMaxAdm, "0.0") Else Text1(4).Text = ""
            If !TempMaxAdm <> 0 Then Text1(1).Text = !TempMaxAdm Else Text1(1).Text = ""
            For I = 0 To Combo1(5).ListCount - 1
                If Combo1(5).List(I) = !Codigo Then
                    Combo1(5).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(6).ListCount - 1
                If Combo1(6).List(I) = !Servicio Then
                    Combo1(6).ListIndex = I
                End If
            Next
            If !Capacidad <> 0 Then Label2(0).Caption = Format(!Capacidad, "0.000") Else Label2(0).Caption = ""
            If !Desarrollo <> 0 Then Label2(1).Caption = Format(!Desarrollo, "0.000") Else Label2(1).Caption = ""
            If !Peso <> 0 Then Label2(2).Caption = Format(!Peso, "0") Else Label2(2).Caption = ""
            Label2(3).Caption = !Material & ""
            If !CapacNom <> 0 Then Text1(2).Text = Format(!CapacNom, "0.000") Else Text1(2).Text = ""
            If !Dispos = "HORIZONTAL" Then
                Option1(0) = True
            ElseIf !Dispos = "VERTICAL" Then
                Option1(1) = True
            End If
            For I = 0 To Len(!Config) - 1
                For J = 0 To Combo2.ListCount - 1
                    If Mid(Combo2.List(J), 1, 1) = Mid(!Config, I + 1, 1) Then
                        List1.AddItem Combo2.List(J)
                    End If
                Next J
            Next I
            For I = 0 To Combo1(7).ListCount - 1
                If Combo1(7).List(I) = !TipoAp Then
                    Combo1(7).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(8).ListCount - 1
                If Combo1(8).List(I) = !DimAp Then
                    Combo1(8).ListIndex = I
                End If
            Next
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub ModLoad()
    Dim rst As DAO.Recordset
    'FormClear
    Set Modelo = New clsModelo
    Set rst = Modelo.GetList(Combo1(0).Text)
    With rst
        If .EOF And .BOF Then
        Else
            Combo1(1).Clear
            Do Until .EOF
                Combo1(1).AddItem !Modelo
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub



