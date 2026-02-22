VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form frmMedDur 
   Caption         =   "Medición de Dureza"
   ClientHeight    =   5745
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10275
   Icon            =   "MedDur.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5745
   ScaleWidth      =   10275
   Begin VB.Frame Frame2 
      Caption         =   "Selección de Material"
      Height          =   1335
      Index           =   1
      Left            =   5520
      TabIndex        =   56
      Top             =   1800
      Width           =   4695
      Begin VB.Label Label1 
         Caption         =   "Nº Serie:"
         Height          =   255
         Index           =   7
         Left            =   240
         TabIndex        =   58
         Top             =   720
         Width           =   975
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   6
         Left            =   240
         TabIndex        =   57
         Top             =   360
         Width           =   735
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Actas"
      Height          =   1575
      Left            =   7200
      TabIndex        =   42
      Top             =   120
      Width           =   3015
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   5
         ItemData        =   "MedDur.frx":0442
         Left            =   1200
         List            =   "MedDur.frx":0444
         Sorted          =   -1  'True
         TabIndex        =   54
         Top             =   720
         Width           =   1575
      End
      Begin MSComCtl2.DTPicker DTPicker1 
         Height          =   315
         Left            =   1200
         TabIndex        =   49
         Top             =   1080
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         Format          =   98762753
         CurrentDate     =   38822
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   4
         ItemData        =   "MedDur.frx":0446
         Left            =   1200
         List            =   "MedDur.frx":0448
         Sorted          =   -1  'True
         TabIndex        =   43
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label1 
         Caption         =   "Nro.Acta Ver.:"
         Height          =   255
         Index           =   24
         Left            =   120
         TabIndex        =   55
         Top             =   720
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Fecha:"
         Height          =   315
         Index           =   21
         Left            =   120
         TabIndex        =   50
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Esquema:"
         Height          =   255
         Index           =   12
         Left            =   120
         TabIndex        =   44
         Top             =   360
         Width           =   855
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Equipo de Medición de Dureza"
      Height          =   1335
      Index           =   0
      Left            =   120
      TabIndex        =   31
      Top             =   1800
      Width           =   5295
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   1
         Left            =   960
         TabIndex        =   4
         Top             =   720
         Width           =   1335
      End
      Begin VB.ComboBox Combo2 
         Height          =   315
         Index           =   0
         Left            =   960
         TabIndex        =   3
         Top             =   360
         Width           =   3735
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   14
         Left            =   240
         TabIndex        =   41
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Nº Serie:"
         Height          =   255
         Index           =   13
         Left            =   240
         TabIndex        =   40
         Top             =   720
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos Generales del Modelo"
      Height          =   1575
      Index           =   4
      Left            =   120
      TabIndex        =   27
      Top             =   120
      Width           =   6975
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   255
         Index           =   0
         Left            =   6480
         TabIndex        =   53
         ToolTipText     =   "Nueva Acta de Medición"
         Top             =   1080
         Width           =   255
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "MedDur.frx":044A
         Left            =   4800
         List            =   "MedDur.frx":044C
         Sorted          =   -1  'True
         TabIndex        =   51
         Top             =   1080
         Width           =   1575
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "MedDur.frx":044E
         Left            =   960
         List            =   "MedDur.frx":0450
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   2
         Top             =   1080
         Width           =   2175
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "MedDur.frx":0452
         Left            =   960
         List            =   "MedDur.frx":0454
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   360
         Width           =   5775
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "MedDur.frx":0456
         Left            =   960
         List            =   "MedDur.frx":0458
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   720
         Width           =   5775
      End
      Begin VB.Label Label1 
         Caption         =   "Nro.Acta:"
         Height          =   255
         Index           =   17
         Left            =   3840
         TabIndex        =   52
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label Label1 
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   23
         Left            =   240
         TabIndex        =   30
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   22
         Left            =   240
         TabIndex        =   29
         Top             =   720
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Nº Int.:"
         Height          =   255
         Index           =   18
         Left            =   240
         TabIndex        =   28
         Top             =   1080
         Width           =   1575
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   3
      Left            =   7800
      TabIndex        =   20
      Top             =   5280
      Width           =   2415
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   5160
      TabIndex        =   19
      Top             =   5280
      Width           =   2535
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2520
      TabIndex        =   18
      Top             =   5280
      Width           =   2535
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   17
      Top             =   5280
      Width           =   2295
   End
   Begin VB.Frame Frame1 
      Height          =   1935
      Index           =   1
      Left            =   120
      TabIndex        =   26
      Top             =   3240
      Width           =   5295
      Begin VB.CommandButton Command3 
         Caption         =   "Cargar"
         Height          =   495
         Index           =   0
         Left            =   3360
         TabIndex        =   60
         Top             =   1320
         Width           =   1815
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   21
         Left            =   2400
         TabIndex        =   48
         Top             =   1200
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   20
         Left            =   2400
         TabIndex        =   47
         Top             =   840
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   19
         Left            =   2400
         TabIndex        =   16
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   18
         Left            =   840
         TabIndex        =   15
         Top             =   1200
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   17
         Left            =   840
         TabIndex        =   14
         Top             =   840
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   16
         Left            =   840
         TabIndex        =   13
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label3 
         Caption         =   "7"
         Height          =   255
         Index           =   6
         Left            =   1680
         TabIndex        =   39
         Top             =   1200
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "6"
         Height          =   255
         Index           =   5
         Left            =   1680
         TabIndex        =   36
         Top             =   840
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "5"
         Height          =   255
         Index           =   4
         Left            =   1680
         TabIndex        =   35
         Top             =   480
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "3"
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   34
         Top             =   1080
         Width           =   375
      End
      Begin VB.Label Label3 
         Caption         =   "2"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   33
         Top             =   720
         Width           =   495
      End
      Begin VB.Label Label3 
         Caption         =   "1"
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   32
         Top             =   360
         Width           =   495
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Medición de Envolvente (E)"
      Height          =   1935
      Index           =   0
      Left            =   5520
      TabIndex        =   21
      Top             =   3240
      Width           =   4695
      Begin VB.CommandButton Command3 
         Caption         =   "Cargar"
         Height          =   495
         Index           =   1
         Left            =   2760
         TabIndex        =   59
         Top             =   1320
         Width           =   1815
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   4
         Left            =   1920
         TabIndex        =   9
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   5
         Left            =   1920
         TabIndex        =   10
         Top             =   840
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   6
         Left            =   1920
         TabIndex        =   11
         Top             =   1200
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   7
         Left            =   1920
         TabIndex        =   12
         Top             =   1560
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   3
         Left            =   600
         TabIndex        =   8
         Top             =   1560
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   2
         Left            =   600
         TabIndex        =   7
         Top             =   1200
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   1
         Left            =   600
         TabIndex        =   6
         Top             =   840
         Width           =   735
      End
      Begin VB.TextBox Text1 
         Alignment       =   1  'Right Justify
         Height          =   285
         Index           =   0
         Left            =   600
         TabIndex        =   5
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "E24:"
         Height          =   255
         Index           =   16
         Left            =   1560
         TabIndex        =   46
         Top             =   1560
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E14:"
         Height          =   255
         Index           =   15
         Left            =   240
         TabIndex        =   45
         Top             =   1560
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E23:"
         Height          =   255
         Index           =   5
         Left            =   1560
         TabIndex        =   38
         Top             =   1200
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E22:"
         Height          =   255
         Index           =   4
         Left            =   1560
         TabIndex        =   37
         Top             =   840
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E21:"
         Height          =   255
         Index           =   3
         Left            =   1560
         TabIndex        =   25
         Top             =   480
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E13:"
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   24
         Top             =   1200
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E12:"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   23
         Top             =   840
         Width           =   375
      End
      Begin VB.Label Label1 
         Caption         =   "E11:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   22
         Top             =   480
         Width           =   375
      End
   End
End
Attribute VB_Name = "frmMedDur"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim strConfig As String
Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private MedDur As clsMedDur

Private Sub Combo1_Change(Index As Integer)
    If Index = 3 Then
        FormFill
    End If
End Sub

Private Sub Combo1_Click(Index As Integer)
    Dim strNro As String
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Con la seleccion del Usuario se buscan los modelos
            Combo1(1).Clear
            Combo1(2).Clear
            Combo1(3).Clear
            FormClear
            Set Modelo = New clsModelo
            Set rst = Modelo.GetList(Combo1(0).Text)
            With rst
                If .EOF And .BOF Then
                Else
                    Do Until .EOF
                        Combo1(1).AddItem !Modelo
                        .MoveNext
                    Loop
                End If
            End With
            rst.Close
            Set rst = Nothing
        Case 1 ' Con la seleccion del Modelo se buscan los ID
            Combo1(2).Clear
            Combo1(3).Clear
            FormClear
            Set rst = Modelo.GetData(Combo1(0).Text, Combo1(1).Text)
            strConfig = rst!Config
            Select Case strConfig
                Case "12"
                    Frame1(1).Caption = "Medición Cabezales Torisféricos (C)"
                    Label3(0).Caption = "C11:"
                    Label3(1).Caption = "C12:"
                    Label3(2).Caption = "C13:"
                    Label3(4).Caption = "C21:"
                    Label3(5).Caption = "C22:"
                    Label3(6).Caption = "C23:"
                Case "13"
                    Frame1(1).Caption = "Medición Cabezales Semielípticos (C)"
                    Label3(0).Caption = "C11:"
                    Label3(1).Caption = "C12:"
                    Label3(2).Caption = "C13:"
                    Label3(4).Caption = "C21:"
                    Label3(5).Caption = "C22:"
                    Label3(6).Caption = "C23:"
                Case "14"
                    Frame1(1).Caption = "Medición Cabezales Semiesféricos (C)"
                    Label3(0).Caption = "C11:"
                    Label3(1).Caption = "C12:"
                    Label3(2).Caption = "C13:"
                    Label3(4).Caption = "C21:"
                    Label3(5).Caption = "C22:"
                    Label3(6).Caption = "C23:"
                Case "15"
                    Frame1(1).Caption = "Medición Cabezales Semiesféricos (C)"
                    Label3(0).Caption = "C11:"
                    Label3(1).Caption = "C12:"
                    Label3(2).Caption = "C13:"
                    Label3(4).Caption = "C21:"
                    Label3(5).Caption = "C22:"
                    Label3(6).Caption = "C23:"
            End Select
            Set Aparato = New clsAparato
            Set rst = Aparato.GetListID(Combo1(0).Text, Combo1(1).Text)
            With rst
                If .EOF And .BOF Then
                Else
                    Do Until .EOF
                        Combo1(2).AddItem !IDInterno
                        .MoveNext
                    Loop
                End If
            End With
            rst.Close
            Set rst = Nothing
        Case 2 ' Con la selecion del Nº interno se busca la config y las etiquetas _
                y las fechas de los distintos ensayos
            Combo1(3).Clear
            FormClear
            Set MedDur = New clsMedDur
            Set rst = MedDur.GetList(Combo1(0).Text, Combo1(1).Text, Combo1(2).Text)
            With rst
                If .EOF And .BOF Then
                Else
                    Do Until .EOF
                        Combo1(3).AddItem !NroActa
                        .MoveNext
                    Loop
                End If
            End With
            rst.Close
            Set rst = Nothing
        Case 3 ' Selecciona el ensayo
            FormFill
        Case 5
            strNro = Combo1(5).Text
            If Not rst.EOF And Not rst.BOF Then
                DTPicker1.Value = rst!Fecha
            Else
                MsgBox "No está establecida la fecha de Acta de Verificación", vbInformation + vbOKOnly, "Falta Acta de Verificación"
            End If
    End Select
End Sub

Private Sub Command1_Click(Index As Integer)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Dim wdApp As Object
    Dim sngMin As Single
    sngMin = 100
    On Error GoTo ErrHandle
    Select Case Index
        Case 0 ' Grabar
            If Combo1(3).Text <> "" Then
                MedDur.Usuario = Combo1(0).Text & ""
                MedDur.Modelo = Combo1(1).Text & ""
                MedDur.ID = Combo1(2).Text & ""
                MedDur.NroActa = Combo1(3).Text & ""
                MedDur.Fecha = DTPicker1.Value
                MedDur.Esquema = Combo1(4).Text & ""
                MedDur.EqMedModr = Combo2(0).Text & ""
                MedDur.EqMedNro = Combo2(1).Text & ""
                If IsNumeric(Text1(0).Text) Then
                    MedDur.E11 = CSng(Text1(0).Text)
                End If
                If IsNumeric(Text1(1).Text) Then
                    MedDur.E12 = CSng(Text1(1).Text)
                End If
                If IsNumeric(Text1(2).Text) Then
                    MedDur.E13 = CSng(Text1(2).Text)
                End If
                If IsNumeric(Text1(3).Text) Then
                    MedDur.E14 = CSng(Text1(3).Text)
                End If
                If IsNumeric(Text1(4).Text) Then
                    MedDur.E21 = CSng(Text1(4).Text)
                End If
                If IsNumeric(Text1(5).Text) Then
                    MedDur.E22 = CSng(Text1(5).Text)
                End If
                If IsNumeric(Text1(6).Text) Then
                    MedDur.E23 = CSng(Text1(6).Text)
                End If
                If IsNumeric(Text1(7).Text) Then
                    MedDur.E24 = CSng(Text1(7).Text)
                End If
                Select Case strConfig
                    Case "12"
                        If IsNumeric(Text1(16).Text) Then MedDur.C11 = CSng(Text1(16).Text)
                        If IsNumeric(Text1(17).Text) Then MedDur.C12 = CSng(Text1(17).Text)
                        If IsNumeric(Text1(18).Text) Then MedDur.C13 = CSng(Text1(18).Text)
                        If IsNumeric(Text1(19).Text) Then MedDur.C21 = CSng(Text1(19).Text)
                        If IsNumeric(Text1(20).Text) Then MedDur.C22 = CSng(Text1(20).Text)
                        If IsNumeric(Text1(21).Text) Then MedDur.C23 = CSng(Text1(21).Text)
                    Case "13"
                        If IsNumeric(Text1(16).Text) Then MedDur.C11 = CSng(Text1(16).Text)
                        If IsNumeric(Text1(17).Text) Then MedDur.C12 = CSng(Text1(17).Text)
                        If IsNumeric(Text1(18).Text) Then MedDur.C13 = CSng(Text1(18).Text)
                        If IsNumeric(Text1(19).Text) Then MedDur.C21 = CSng(Text1(19).Text)
                        If IsNumeric(Text1(20).Text) Then MedDur.C22 = CSng(Text1(20).Text)
                        If IsNumeric(Text1(21).Text) Then MedDur.C23 = CSng(Text1(21).Text)
                    Case "14"
                        If IsNumeric(Text1(16).Text) Then MedDur.C11 = CSng(Text1(16).Text)
                        If IsNumeric(Text1(17).Text) Then MedDur.C12 = CSng(Text1(17).Text)
                        If IsNumeric(Text1(18).Text) Then MedDur.C13 = CSng(Text1(18).Text)
                        If IsNumeric(Text1(19).Text) Then MedDur.C21 = CSng(Text1(19).Text)
                        If IsNumeric(Text1(20).Text) Then MedDur.C22 = CSng(Text1(20).Text)
                        If IsNumeric(Text1(21).Text) Then MedDur.C23 = CSng(Text1(21).Text)
                    Case "15"
                        If IsNumeric(Text1(16).Text) Then MedDur.C11 = CSng(Text1(16).Text)
                        If IsNumeric(Text1(17).Text) Then MedDur.C12 = CSng(Text1(17).Text)
                        If IsNumeric(Text1(18).Text) Then MedDur.C13 = CSng(Text1(18).Text)
                        If IsNumeric(Text1(19).Text) Then MedDur.C21 = CSng(Text1(19).Text)
                        If IsNumeric(Text1(20).Text) Then MedDur.C22 = CSng(Text1(20).Text)
                        If IsNumeric(Text1(21).Text) Then MedDur.C23 = CSng(Text1(21).Text)
                End Select
                MedDur.Save Combo1(3).Text
            End If
        Case 1 ' Cancelar
            FormFill
        Case 2 ' Eliminar
            If Combo1(3).Text <> "" Then
                MedDur.Delete Combo1(3).Text
            End If
    Case 3 ' Unload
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
    Dim rst As Recordset
    Select Case Index
        Case 0
            Combo1(3).Text = MedDur.GetNext & "/" & Mid(CStr(Year(Date)), 3, 2)
    End Select
End Sub

Private Sub Command3_Click(Index As Integer)
    Dim I As Integer
    Dim lngDur As Long
    Select Case Index
        Case 0
            For I = 16 To 21
                Randomize   ' Inicializa el generador de números aleatorios.
                lngDur = Int((10 * Rnd) + 109)   ' Genera valores aleatorios entre 109 y 119.
                Text1(I).Text = lngDur
            Next
        Case 1 ' Con la seleccion del Modelo se buscan los ID
            For I = 0 To 2
                Randomize   ' Inicializa el generador de números aleatorios.
                lngDur = Int((10 * Rnd) + 109)   ' Genera valores aleatorios entre 109 y 119.
                Text1(I).Text = lngDur
            Next
    End Select
End Sub

Private Sub Form_Load()
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = (frmInicio.ScaleHeight - Me.Height) / 2
    Dim rst As DAO.Recordset
    Set Empresa = New clsEmpresa
    Set Modelo = New clsModelo
    Set MedDur = New clsMedDur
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

    rst.Close
    Set rst = Nothing
    FillCombos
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
    Text1(16).Text = ""
    Text1(17).Text = ""
    Text1(18).Text = ""
    Text1(19).Text = ""
    Text1(20).Text = ""
    Text1(21).Text = ""
    Combo1(4).ListIndex = -1
    Combo1(5).ListIndex = -1
    Combo2(0).ListIndex = -1
    Combo2(1).ListIndex = -1
    DTPicker1.Value = Date
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim rst As DAO.Recordset
    Set MedDur = New clsMedDur
    Set rst = MedDur.GetData(Combo1(3).Text)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            If IsDate(!Fecha) Then DTPicker1.Value = !Fecha Else DTPicker1.Value = Date
            For I = 0 To Combo1(4).ListCount - 1
                If Combo1(4).List(I) = !Esquema Then
                    Combo1(4).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(5).ListCount - 1
                If Combo1(5).List(I) = !NroAcVer Then
                    Combo1(5).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(0).ListCount - 1
                If Combo2(0).List(I) = !EqMedModr Then
                    Combo2(0).ListIndex = I
                End If
            Next
            For I = 0 To Combo2(1).ListCount - 1
                If Combo2(1).List(I) = !EqMedNro Then
                    Combo2(1).ListIndex = I
                End If
            Next
            If !E11 <> 0 Then Text1(0).Text = Format(!E11, "0.00") Else Text1(0).Text = ""
            If !E12 <> 0 Then Text1(1).Text = Format(!E12, "0.00") Else Text1(1).Text = ""
            If !E13 <> 0 Then Text1(2).Text = Format(!E13, "0.00") Else Text1(2).Text = ""
            If !E14 <> 0 Then Text1(3).Text = Format(!E14, "0.00") Else Text1(3).Text = ""
            If !E21 <> 0 Then Text1(4).Text = Format(!E21, "0.00") Else Text1(4).Text = ""
            If !E22 <> 0 Then Text1(5).Text = Format(!E22, "0.00") Else Text1(5).Text = ""
            If !E23 <> 0 Then Text1(6).Text = Format(!E23, "0.00") Else Text1(6).Text = ""
            If !E24 <> 0 Then Text1(7).Text = Format(!E24, "0.00") Else Text1(7).Text = ""
            Select Case strConfig
                Case "12", "13", "14", "15"
                    If !C11 <> 0 Then Text1(16).Text = Format(!C11, "0.00") Else Text1(16).Text = ""
                    If !C12 <> 0 Then Text1(17).Text = Format(!C12, "0.00") Else Text1(17).Text = ""
                    If !C13 <> 0 Then Text1(18).Text = Format(!C13, "0.00") Else Text1(18).Text = ""
                    If !C14 <> 0 Then Text1(19).Text = Format(!C14, "0.00") Else Text1(19).Text = ""
                    If !C21 <> 0 Then Text1(20).Text = Format(!C21, "0.00") Else Text1(20).Text = ""
                    If !C22 <> 0 Then Text1(21).Text = Format(!C22, "0.00") Else Text1(21).Text = ""
            End Select
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub Text1_GotFocus(Index As Integer)
    With Text1(Index)
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Private Sub FillCombos()
    Dim rst As DAO.Recordset
    Set rst = MedDur.GetListEqu
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(0).AddItem !EqMedModr & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = MedDur.GetListNo
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo2(1).AddItem !EqMedNro & ""
                .MoveNext
            Loop
        End If
    End With
    Set rst = MedDur.GetListEsq
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(4).AddItem !Esquema & ""
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub
