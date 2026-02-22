VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmInicio 
   BackColor       =   &H00808000&
   Caption         =   "Auditoría de Recipientes a Presión sin Fuego"
   ClientHeight    =   10710
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   10710
   ScaleWidth      =   15240
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   15240
      _ExtentX        =   26882
      _ExtentY        =   741
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   8
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
         EndProperty
      EndProperty
   End
   Begin VB.Image Image2 
      Height          =   7200
      Left            =   6840
      Picture         =   "frmInicio.frx":0000
      Top             =   4800
      Width           =   9600
   End
   Begin VB.Image Image1 
      Height          =   4095
      Left            =   120
      Picture         =   "frmInicio.frx":15D93
      Stretch         =   -1  'True
      Top             =   600
      Width           =   6600
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808000&
      Caption         =   "A PRESION"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   855
      Index           =   2
      Left            =   7920
      TabIndex        =   3
      Top             =   3840
      Width           =   3975
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808000&
      Caption         =   "DE RECIPIENTES"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   855
      Index           =   1
      Left            =   7800
      TabIndex        =   2
      Top             =   2760
      Width           =   5775
   End
   Begin VB.Label Label1 
      BackColor       =   &H00808000&
      Caption         =   "AUDITORIA"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   27.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   855
      Index           =   0
      Left            =   7800
      TabIndex        =   1
      Top             =   1680
      Width           =   3975
   End
   Begin VB.Menu mnuArch 
      Caption         =   "Archivo"
      Begin VB.Menu mnuArc 
         Caption         =   "Agregar Usuarios ..."
         Index           =   0
      End
      Begin VB.Menu mnuArc 
         Caption         =   "Actualizar Tabla Usuarios ..."
         Index           =   1
      End
      Begin VB.Menu mnuArc 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu mnuArc 
         Caption         =   "Configurar Impresora ..."
         Index           =   3
      End
      Begin VB.Menu mnuArc 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu mnuArc 
         Caption         =   "Salir"
         Index           =   5
      End
   End
   Begin VB.Menu mnuDocu 
      Caption         =   "Documentación"
      Begin VB.Menu mnuDoc 
         Caption         =   "Acta de Medición de Espesores ..."
         Index           =   0
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Acta de Prueba Hidráulica ..."
         Index           =   1
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Acta de Prueba Neumática ..."
         Index           =   2
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Acta de Inspección y Control"
         Index           =   3
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Caratula Colegio de Ingenieros ..."
         Index           =   5
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Contrato Colegio de Ingenieros ..."
         Index           =   6
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Declaración Jurada Colegio de Ingenieros ..."
         Index           =   7
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Planilla Anexa Colegio de Ingenieros ..."
         Index           =   8
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "-"
         Index           =   9
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Memoria de Cálculo de Recipientes ..."
         Index           =   10
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Memoria de Descarga de Válvula de Seguridad ..."
         Index           =   11
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Memoria de Cálculo de Brida ..."
         Index           =   12
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "-"
         Index           =   13
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Acta de Verificación SPA ..."
         Index           =   14
      End
      Begin VB.Menu mnuDoc 
         Caption         =   "Declaración Jurada SPA ..."
         Index           =   15
      End
   End
   Begin VB.Menu mnuRecip 
      Caption         =   "Aparatos sin Fuego"
      Begin VB.Menu mnuRec 
         Caption         =   "Cálculo de Modelos ..."
         Index           =   0
      End
      Begin VB.Menu mnuRec 
         Caption         =   "Cálculo de Bridas"
         Index           =   1
      End
      Begin VB.Menu mnuRec 
         Caption         =   "-"
         Index           =   2
      End
      Begin VB.Menu mnuRec 
         Caption         =   "Carga de Aparatos ..."
         Index           =   3
      End
   End
   Begin VB.Menu mnuCal 
      Caption         =   "Calderas"
      Index           =   1
      Begin VB.Menu mnuCald 
         Caption         =   "Modelos ..."
         Index           =   0
      End
      Begin VB.Menu mnuCald 
         Caption         =   "Unidades ..."
         Index           =   2
      End
   End
   Begin VB.Menu mnuEnsay 
      Caption         =   "Auditoría"
      Begin VB.Menu mnuEns 
         Caption         =   "Actas de Verificación ..."
         Index           =   0
      End
      Begin VB.Menu mnuEns 
         Caption         =   "-"
         Index           =   1
      End
      Begin VB.Menu mnuEns 
         Caption         =   "Medición de Espesores ..."
         Index           =   2
      End
      Begin VB.Menu mnuEns 
         Caption         =   "Pruebas Hidráulicas ..."
         Index           =   3
      End
      Begin VB.Menu mnuEns 
         Caption         =   "Pruebas Neumáticas ..."
         Index           =   4
      End
      Begin VB.Menu mnuEns 
         Caption         =   "Calibración Válvulas de Seguridad ..."
         Index           =   5
      End
      Begin VB.Menu mnuEns 
         Caption         =   "Inspección Visual ..."
         Index           =   6
      End
      Begin VB.Menu mnuEns 
         Caption         =   "-"
         Index           =   7
      End
      Begin VB.Menu mnuEns 
         Caption         =   "Control Radiográfico de Soldaduras ..."
         Index           =   8
      End
      Begin VB.Menu mnuEns 
         Caption         =   "Control Ultrasónico de Soldaduras ..."
         Index           =   9
      End
   End
   Begin VB.Menu mnuVal 
      Caption         =   "Elementos de Seguridad"
      Begin VB.Menu mnuVS 
         Caption         =   "Modelos de Válvulas ..."
         Index           =   0
      End
      Begin VB.Menu mnuVS 
         Caption         =   "Modelos de Discos de Ruptura ..."
         Index           =   1
      End
   End
End
Attribute VB_Name = "frmInicio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Usuario As clsUsuario

Private Sub mnuArc_Click(Index As Integer)
    Select Case Index
        Case 0
            If MsgBox("Agrega un nuevo Usuario a la tabla correspondiente?", vbQuestion + vbOKCancel, "ABM de Usuarios") = vbOK Then
            Dim RetVal
            RetVal = Shell("C:\Documents and Settings\Administrador\Software\Empresas Contactos\GestionComercial.exe", 1)    '
            End If
        Case 1
            If MsgBox("Actualiza la tabla Usuarios de la base de datos Gestión Comercial", vbQuestion + vbOKCancel, "Actualización de Usuarios") = vbOK Then
                Set Usuario = New clsUsuario
                Usuario.Import
            End If
        Case 3
        
        Case 5
            End
    End Select
End Sub

Private Sub mnuCald_Click(Index As Integer)
    Select Case Index
        Case 0
            frmModCaldera.Show vbModal
        Case 1
        
    End Select
    
End Sub

Private Sub mnuDoc_Click(Index As Integer)
    Select Case Index
        Case 0 ' Acta de Medición de Espesores
            frmActaME.Show vbModal
        Case 1 ' Acta de PH
            frmActaPH.Show vbModal
        Case 2 ' Acta de PN
            frmActaPN.Show vbModal
        Case 3 ' Acta de Calibración de V.S.
            
        Case 5 ' Caratula Colegio de Ing.
        
        Case 6 ' Contrato
        
        Case 7 ' Declarcion Jurada Colegio de Ingenieros
            frmDecJurCI.Show vbModal
        Case 8 ' Anexa Colegio
        
        Case 10 ' Memoria de Cálculo
            frmImpMC.Show vbModal
        Case 11 ' Memoria descarga de VS
            frmImpDesVS.Show vbModal
        Case 12
        
        Case 14 ' Acta de Verificación SPA
            frmImpActaVer.Show vbModal
        Case 15 ' Declaracion Jurada SPA
            frmDecJurSPA.Show vbModal
    End Select
End Sub

Private Sub mnuEns_Click(Index As Integer)
    Select Case Index
        Case 0 ' Inspecciones
            frmActaVer.Show vbModal
        Case 2 ' Medición de Espesores
            frmMedEsp.Show vbModal
        Case 3 ' Pruebas Hidráulicas
            frmPruebaH.Show vbModal
        Case 4 ' Pruebas Neumáticas
            frmPruebaN.Show vbModal
        Case 5 ' Valvulas de Seguridad
            frmValSegCal.Show vbModal
        Case 6 ' Inspección Visual
            frmInspec.Show vbModal
        Case 8 ' Radiografiado de soldaduras
            frmSoldad.Show vbModal
        Case 9 ' Ultronido de soldaduras
            ' frmUltrason.Show vbModal
    End Select
End Sub

Private Sub mnuRec_Click(Index As Integer)
    Select Case Index
        Case 0 ' Calculo de modelos
            frmModelo.Show vbModal
        Case 1 '
            frmBridas.Show vbModal
        Case 3 ' Carga de Aparatos
    End Select
End Sub

Private Sub mnuVS_Click(Index As Integer)
    Select Case Index
        Case 0
            frmValSegMod.Show vbModal
        Case 1
        
        Case 3
            frmValSegDes.Show vbModal
        Case 4
        
        Case 5
        
    End Select
End Sub
