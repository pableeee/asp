VERSION 5.00
Begin VB.Form frmValSegMod 
   Caption         =   "Modelos de Válvulas de Seguridad"
   ClientHeight    =   5745
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8475
   Icon            =   "frmValSegMod.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5745
   ScaleWidth      =   8475
   Begin VB.Frame Frame2 
      Caption         =   "Materiales"
      Height          =   3135
      Index           =   1
      Left            =   120
      TabIndex        =   12
      Top             =   2040
      Width           =   4095
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   3
         ItemData        =   "frmValSegMod.frx":0442
         Left            =   960
         List            =   "frmValSegMod.frx":0458
         TabIndex        =   22
         Top             =   960
         Width           =   2895
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   5
         ItemData        =   "frmValSegMod.frx":04B7
         Left            =   960
         List            =   "frmValSegMod.frx":04C1
         TabIndex        =   21
         Top             =   1680
         Width           =   2895
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   4
         ItemData        =   "frmValSegMod.frx":04EB
         Left            =   960
         List            =   "frmValSegMod.frx":0501
         TabIndex        =   20
         Top             =   1320
         Width           =   2895
      End
      Begin VB.Label Label1 
         Caption         =   "Internos:"
         Height          =   255
         Index           =   5
         Left            =   240
         TabIndex        =   19
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Resorte:"
         Height          =   255
         Index           =   4
         Left            =   240
         TabIndex        =   18
         Top             =   1680
         Width           =   1215
      End
      Begin VB.Label Label1 
         Caption         =   "Cuerpo:"
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   17
         Top             =   960
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Servicio"
      Height          =   3135
      Index           =   0
      Left            =   4320
      TabIndex        =   11
      Top             =   2040
      Width           =   4095
      Begin VB.TextBox Text1 
         Height          =   315
         Index           =   1
         Left            =   1440
         TabIndex        =   16
         Top             =   1440
         Width           =   2415
      End
      Begin VB.TextBox Text1 
         Height          =   315
         Index           =   0
         Left            =   1440
         TabIndex        =   15
         Top             =   1080
         Width           =   2415
      End
      Begin VB.Label Label1 
         Caption         =   "Temperaturas:"
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   14
         Top             =   1440
         Width           =   1815
      End
      Begin VB.Label Label1 
         Caption         =   "Presiones:"
         Height          =   255
         Index           =   1
         Left            =   360
         TabIndex        =   13
         Top             =   1080
         Width           =   1815
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos Generales del Modelo"
      Height          =   1815
      Index           =   4
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   8295
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   2
         ItemData        =   "frmValSegMod.frx":0560
         Left            =   3240
         List            =   "frmValSegMod.frx":0562
         Sorted          =   -1  'True
         TabIndex        =   2
         Top             =   1200
         Width           =   2655
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
         ItemData        =   "frmValSegMod.frx":0564
         Left            =   3240
         List            =   "frmValSegMod.frx":0566
         Sorted          =   -1  'True
         TabIndex        =   0
         Top             =   480
         Width           =   3855
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   1
         ItemData        =   "frmValSegMod.frx":0568
         Left            =   3240
         List            =   "frmValSegMod.frx":056A
         TabIndex        =   1
         Top             =   840
         Width           =   3855
      End
      Begin VB.Label Label1 
         Caption         =   "Marca:"
         Height          =   255
         Index           =   23
         Left            =   2400
         TabIndex        =   10
         Top             =   480
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   22
         Left            =   2400
         TabIndex        =   9
         Top             =   840
         Width           =   735
      End
      Begin VB.Label Label1 
         Caption         =   "Tipo:"
         Height          =   255
         Index           =   18
         Left            =   2400
         TabIndex        =   8
         Top             =   1200
         Width           =   855
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cerrar"
      Height          =   375
      Index           =   3
      Left            =   6360
      TabIndex        =   6
      Top             =   5280
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Eliminar"
      Height          =   375
      Index           =   2
      Left            =   4200
      TabIndex        =   5
      Top             =   5280
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   375
      Index           =   1
      Left            =   2040
      TabIndex        =   4
      Top             =   5280
      Width           =   2055
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Guardar"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   5280
      Width           =   1815
   End
End
Attribute VB_Name = "frmValSegMod"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim strCod As String
Dim strConfig As String
Private ValSeg As clsValSeg

Private Sub Combo1_Change(Index As Integer)
    If Index = 3 Then
        FormFill
    End If
End Sub

Private Sub Combo1_Click(Index As Integer)
    Dim rst As DAO.Recordset
    Select Case Index
        Case 0 ' Con la seleccion de la Marca se buscan los modelos
            Combo1(1).Clear
            Combo1(2).Clear
            FormClear
            Set rst = ValSeg.GetListMod(Combo1(0).Text)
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
        Case 1 ' Con la seleccion del Modelo se buscan los tipos
            Combo1(2).Clear
            FormClear
            Set rst = ValSeg.GetListTip(Combo1(0).Text, Combo1(1).Text)
            Debug.Print rst.RecordCount
            With rst
                If .EOF And .BOF Then
                Else
                    Do Until .EOF
                        Combo1(2).AddItem !Tipo
                        .MoveNext
                    Loop
                End If
            End With
            rst.Close
            Set rst = Nothing
        Case 2
            FormFill
    End Select
End Sub

Private Sub Command1_Click(Index As Integer)
    Dim I As Integer
    Dim rst As DAO.Recordset
    Dim wdApp As Object
    Dim sngMin As Single
    sngMin = 100
    Select Case Index
        Case 0 ' Grabar
            If Combo1(0).Text <> "" And Combo1(1).Text <> "" And Combo1(2).Text <> "" Then
                ValSeg.Marca = Combo1(0).Text & ""
                ValSeg.Modelo = Combo1(1).Text & ""
                ValSeg.Tipo = Combo1(2).Text & ""
                ValSeg.MatCpo = Combo1(3).Text & ""
                ValSeg.MatInt = Combo1(4).Text & ""
                ValSeg.MatRes = Combo1(5).Text & ""
                ValSeg.RanPre = Text1(0).Text & ""
                ValSeg.RanTmp = Text1(1).Text & ""
                ValSeg.Save Combo1(0).Text, Combo1(1).Text, Combo1(2).Text
'                ModLoad
'                For I = 0 To Combo1(1).ListCount - 1
'                    If Combo1(1).List(I) = strMod Then
'                        Combo1(1).ListIndex = I
'                        I = Combo1(1).ListCount
'                    End If
'                Next
'                FormFill
'                blnChange = False
'
            End If
        Case 3
            Unload Me
    End Select
End Sub

Private Sub Form_Load()
    Me.Height = 6255
    Me.Width = 8595
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = (frmInicio.ScaleHeight - Me.Height) / 2
    Dim rst As DAO.Recordset
    Set ValSeg = New clsValSeg
    Set rst = ValSeg.GetList
    With rst
        If .EOF And .BOF Then
        Else
            Do Until .EOF
                Combo1(0).AddItem !Marca
                .MoveNext
            Loop
        End If
    End With
    rst.Close
    Set rst = Nothing
    FillCombos
End Sub

Private Sub FormClear()
End Sub

Private Sub FormFill()
    Dim I As Integer
    Dim rst As DAO.Recordset
    Set rst = ValSeg.GetData(Combo1(0).Text, Combo1(1).Text, Combo1(2).Text)
    With rst
        If .EOF And .BOF Then
            FormClear
        Else
            For I = 0 To Combo1(3).ListCount - 1
                If Combo1(3).List(I) = !MatCpo Then
                    Combo1(3).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(4).ListCount - 1
                If Combo1(4).List(I) = !MatInt Then
                    Combo1(4).ListIndex = I
                End If
            Next
            For I = 0 To Combo1(5).ListCount - 1
                If Combo1(5).List(I) = !MatRes Then
                    Combo1(5).ListIndex = I
                End If
            Next
            Text1(0).Text = !RanPre
            Text1(1).Text = !RanTmp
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
'    Dim rst As DAO.Recordset
'    Set rst = MedEsp.GetListEqu
'    With rst
'        If .EOF And .BOF Then
'        Else
'            Do Until .EOF
'                Combo2(0).AddItem !EqMedModr & ""
'                .MoveNext
'            Loop
'        End If
'    End With
'    Set rst = MedEsp.GetListNoM
'    With rst
'        If .EOF And .BOF Then
'        Else
'            Do Until .EOF
'                Combo2(1).AddItem !EqMedNro & ""
'                .MoveNext
'            Loop
'        End If
'    End With
'    Set rst = MedEsp.GetListEsq
'    With rst
'        If .EOF And .BOF Then
'        Else
'            Do Until .EOF
'                Combo1(4).AddItem !Esquema & ""
'                .MoveNext
'            Loop
'        End If
'    End With
'    rst.Close
'    Set rst = Nothing
End Sub
