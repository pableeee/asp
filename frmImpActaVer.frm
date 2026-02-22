VERSION 5.00
Begin VB.Form frmImpActaVer 
   Caption         =   "Impresión de Actas de Verificación"
   ClientHeight    =   5985
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8760
   Icon            =   "frmImpActaVer.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   5985
   ScaleWidth      =   8760
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   375
      Index           =   2
      Left            =   6960
      TabIndex        =   13
      Top             =   5520
      Width           =   1695
   End
   Begin VB.Frame Frame2 
      Caption         =   "Actas a Imprimir"
      Height          =   3255
      Left            =   120
      TabIndex        =   11
      Top             =   2160
      Width           =   8535
      Begin VB.ListBox List1 
         Height          =   2595
         Index           =   2
         ItemData        =   "frmImpActaVer.frx":0442
         Left            =   7560
         List            =   "frmImpActaVer.frx":0444
         TabIndex        =   15
         Top             =   360
         Width           =   855
      End
      Begin VB.ListBox List1 
         Height          =   2595
         Index           =   1
         ItemData        =   "frmImpActaVer.frx":0446
         Left            =   1440
         List            =   "frmImpActaVer.frx":0448
         TabIndex        =   14
         Top             =   360
         Width           =   6015
      End
      Begin VB.ListBox List1 
         Height          =   2595
         Index           =   0
         ItemData        =   "frmImpActaVer.frx":044A
         Left            =   360
         List            =   "frmImpActaVer.frx":044C
         TabIndex        =   12
         Top             =   360
         Width           =   975
      End
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Limpiar"
      Height          =   375
      Index           =   1
      Left            =   5160
      TabIndex        =   2
      Top             =   5520
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Seleccionar"
      Height          =   375
      Index           =   0
      Left            =   3360
      TabIndex        =   1
      Top             =   5520
      Width           =   1695
   End
   Begin VB.Frame Frame1 
      Caption         =   "Identificación de Actas"
      Height          =   1935
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   8520
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   2880
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Número Interno:"
         Height          =   255
         Index           =   5
         Left            =   1680
         TabIndex        =   10
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label Label2 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   2
         Left            =   2880
         TabIndex        =   9
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Usuario:"
         Height          =   255
         Index           =   0
         Left            =   1680
         TabIndex        =   8
         Top             =   720
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Acta Nro:"
         Height          =   255
         Index           =   2
         Left            =   1680
         TabIndex        =   7
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label Label2 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   0
         Left            =   2880
         TabIndex        =   6
         Top             =   720
         Width           =   4335
      End
      Begin VB.Label Label2 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   1  'Fixed Single
         Height          =   285
         Index           =   1
         Left            =   2880
         TabIndex        =   5
         Top             =   1080
         Width           =   4335
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Modelo:"
         Height          =   255
         Index           =   1
         Left            =   1680
         TabIndex        =   4
         Top             =   1080
         Width           =   735
      End
   End
End
Attribute VB_Name = "frmImpActaVer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private ActVer As clsActVer
Private Empresa As clsEmpresa
Private Modelo As clsModelo
Private Aparato As clsAparato
Private MedEsp As clsMedEsp
Private Envol As clsEnvol
Private Toris As clsToris
Private Elipt As clsElipt
Private Esfer As clsEsfer
Private PruebaH As clsPruebaH
Private PruebaN As clsPruebaN
Private ValSeg As clsValSeg
Private Inspec As clsInspec

Private Sub Combo1_Click()
    Dim strAct As String
    Dim rst As DAO.Recordset
    strAct = Combo1.Text
    Set rst = ActVer.GetData(strAct)
    With rst
        Label2(0).Caption = !Usuario
        Label2(1).Caption = !Modelo
        Label2(2).Caption = !IDInterno
    End With
End Sub

Private Sub Command1_Click(Index As Integer)
    Dim strAct As String
    Dim strUsu As String
    Dim strMod As String
    Dim strID As String
    Dim dteFec As Date
    Dim dteFPH As Date
    Dim dtePPH As Date
    Dim strTipSol As String
    Dim strMetSol As String
    Dim strConfig As String
    Dim rst1 As DAO.Recordset
    Dim rst2 As DAO.Recordset
    Select Case Index
        Case 0 ' Seleccionar para imprimir
            strAct = Combo1.Text
            Set rst1 = ActVer.GetData(strAct)
            With rst1
                If Not .EOF And Not .BOF Then
                    strUsu = !Usuario
                    strMod = !Modelo
                    strID = !IDInterno
                    dteFec = !Fecha
                    dteFPH = !FechaPH
                    dtePPH = !ProxPH
                    ActVer.ActaNro = strAct
                    ActVer.CanVS = !CanVS
                    ActVer.Dia = StringFecha(Day(dteFec))
                    ActVer.Mes = StringFecha(Month(dteFec))
                    ActVer.Año = CStr(Year(dteFec))
                    ActVer.DiaProxPH = StringFecha(Day(dtePPH))
                    ActVer.MesProxPH = StringFecha(Month(dtePPH))
                    ActVer.AñoProxPH = CStr(Year(dtePPH))
                Else
                    MsgBox "El acta no tiene cargado el modelo"
                End If
            End With
            Set Empresa = New clsEmpresa
            Set rst1 = Empresa.GetData(strUsu)
            With rst1
                If Not .EOF And Not .BOF Then
                    ActVer.Usuario = !Empresa
                    ActVer.Rubro = !Rubro
                    ActVer.Calle = !Calle
                    ActVer.Numero = !Numero
                    ActVer.Telefono = !Telefono
                    ActVer.CodPos = !CodPos
                    ActVer.Localidad = !Localidad
                    ActVer.Partido = !Partido
                    ActVer.Provincia = !Provincia
                Else
                    MsgBox "El Usuario no existe"
                End If
            End With
            Set Modelo = New clsModelo
            Set rst1 = Modelo.GetData(strUsu, strMod)
            With rst1
                If Not .EOF And Not .BOF Then
                    strConfig = !Config
                    ActVer.Modelo = !Modelo
                    ActVer.Fabricante = !Fabricante
                    ActVer.Modd = !Modd
                    ActVer.Fluido = !Fluido
                    ActVer.CapacNom = !CapacNom
                    ActVer.Codigo = !Codigo
                    ActVer.Dispos = !Dispos
                    ActVer.TempMaxAdm = !TempMaxAdm
                    ActVer.PresionMaxAdm = !PresionMaxAdm
                    ActVer.TipoAp = !TipoAp
                    ActVer.DimAp = !DimAp
                    ActVer.PesVac = !PesVac
                    ActVer.PesOp = !PesOp
                    ActVer.PesAgua = !PesAgua
                    ActVer.Codigo = !Codigo
                    ActVer.Dispos = !Dispos
                    ActVer.TempMaxAdm = !TempMaxAdm
                Else
                    MsgBox "El modelo no existe"
                End If
            End With
            Set Aparato = New clsAparato
            Set rst1 = Aparato.GetData(strUsu, strMod, strID)
            With rst1
                If Not .EOF And Not .BOF Then
                    ActVer.ID = !IDInterno
                    ActVer.AñoFab = !AñoFab
                    ActVer.CanBocAcc = !CanBocAcc
                    ActVer.TipoBocAcc = !TipoBocAcc
                    ActVer.DimBocAcc = !DimBocAcc
                    ActVer.TipoJta = !TipoJta
                    ActVer.MatJta = !MatJta
                    ActVer.Conex = !Conex
                    ActVer.TipoConex = !TipoConex
                    ActVer.MatConex = !MatConex
                    ActVer.MedConex = !MedConex
                    ActVer.DiaMan = !DiaMan
                    ActVer.RangMan = !RangMan
                    ActVer.DiaTerm = !DiaTerm
                    ActVer.TipoTerm = !TipoTerm
                    ActVer.RangTerm = !RangTerm
                    ActVer.CanNiv = !CanNiv
                    ActVer.TipoJta = !TipoJta
                    ActVer.MatJta = !MatJta
                    ActVer.Conex = !Conex
                    ActVer.TipoNiv = !TipoNiv
                    ActVer.TipoPres = !TipoPres
                    ActVer.CalibPres = !CalibPres
                    ActVer.CanPres = !CanPres
                    ActVer.TipPurg = !TipPurg
                    ActVer.CanPurg = !CanPurg
                    ActVer.DiaPurg = !DiaPurg
                    ActVer.TipoAis = !TipoAis
                    ActVer.MatAis = !MatAis
                Else
                    MsgBox "El Aparato no existe"
                End If
            End With
            Set MedEsp = New clsMedEsp
            Set rst1 = MedEsp.GetDataAcVer(strAct)
            With rst1
                If Not .EOF And Not .BOF Then
                    ActVer.MinE = !MinE
                    ActVer.MinC1 = !MinC1
                    ActVer.MinC2 = !MinC2
                Else
                    MsgBox "La Medición de Espesores no existe"
                End If
            End With
            Set Envol = New clsEnvol
            Set rst1 = Envol.GetData(strUsu, strMod)
            With rst1
                If Not .EOF And Not .BOF Then
                    ActVer.DiamEnv = !DiamEnvol
                    ActVer.LongEnv = !LongEnvol
                    ActVer.DesEnv = !DesarEnv
                    strTipSol = !TipSev
                    If !MetSev <> "SIN COSTURA" And !MetSev <> "" Then
                        strMetSol = !MetSev & " (LONG.)"
                    End If
                    ActVer.RadLong = !RadSev
                Else
                    MsgBox "La Envolvente no existe"
                End If
            End With
            Select Case strConfig
                Case 12
                    Set Toris = New clsToris
                    Set rst1 = Toris.GetData(strUsu, strMod)
                    ActVer.TipoCab = "TORISFERICOS"
                    With rst1
                        If Not .EOF And Not .BOF Then
                            ActVer.DiamC1 = !Diametro
                            ActVer.DiamC2 = !Diametro
                            ActVer.DesarC1 = !Desarrollo
                            ActVer.DesarC2 = !Desarrollo
                            strTipSol = strTipSol & "/" & !TipStr
                            If strMetSol = "" Then
                                strMetSol = !MetStr & " (CIRC.)"
                            End If
                            ActVer.RadCirc = !RadStr
                        Else
                            MsgBox "El Cabezal Torisferico no existe"
                        End If
                    End With
                Case 13
                    Set Elipt = New clsElipt
                    Set rst1 = Elipt.GetData(strUsu, strMod)
                    ActVer.TipoCab = "SEMIELIPTICOS"
                    With rst1
                        If Not .EOF And Not .BOF Then
                            ActVer.DiamC1 = !Diametro
                            ActVer.DiamC2 = !Diametro
                            ActVer.DesarC1 = !Desarrollo
                            ActVer.DesarC2 = !Desarrollo
                            strTipSol = strTipSol & "/" & !TipSep
                            If strMetSol = "" Then
                                strMetSol = !MetSep & " (CIRC.)"
                            End If
                            ActVer.RadCirc = !RadSep
                        Else
                            MsgBox "El Cabezal Semieliptico no existe"
                        End If
                    End With
                Case 15
                    Set Esfer = New clsEsfer
                    Set rst1 = Esfer.GetData(strUsu, strMod)
                    ActVer.TipoCab = "SEMIESFERICOS"
                    With rst1
                        If Not .EOF And Not .BOF Then
                            ActVer.DiamC1 = !Diametro
                            ActVer.DiamC2 = !Diametro
                            ActVer.DesarC1 = !DesarEsf
                            ActVer.DesarC2 = !DesarEsf
                            strTipSol = strTipSol & "/" & !TipSef
                            If strMetSol = "" Then
                                strMetSol = !MetSef & " (CIRC.)"
                            End If
                            ActVer.RadCirc = !RadSef
                        Else
                            MsgBox "El Cabezal Semiesferico no existe"
                        End If
                    End With
            End Select
            ActVer.TipSol = strTipSol
            ActVer.MetSol = strMetSol
            Set PruebaH = New clsPruebaH
            Set rst1 = PruebaH.GetDataAcVer(strAct)
            With rst1
                If Not .EOF And Not .BOF Then
                    ActVer.ActaPH = !NroActa
                    ActVer.DurPH = !Duracion
                    ActVer.BombPH = !Bomba
                    ActVer.TempPH = !Tempagua
                    ActVer.RanPH = !Rango
                Else
                    MsgBox "La PH no existe"
                End If
            End With
            Set PruebaN = New clsPruebaN
            Set rst1 = PruebaN.GetDataAcVer(strAct)
            With rst1
                If Not .EOF And Not .BOF Then
                    ActVer.ActaPN = !NroActa
                    ActVer.FechaPN = !Fecha
                    ActVer.PresPN = !Presion
                    ActVer.DurPN = !Duracion
                    ActVer.RanPN = !Rango
                Else
                    MsgBox "La PN no existe"
                End If
            End With
            Set ValSeg = New clsValSeg
            Set rst1 = ValSeg.GetDataAcVer(strAct)
            With rst1
                If Not .EOF And Not .BOF Then
                    ActVer.TipVS = !Tipo
                    If !DiaSal <> "" Then
                        ActVer.DiaVS = !DiaEnt & "x" & !DiaSal
                    Else
                        ActVer.DiaVS = !DiaEnt
                    End If
                    ActVer.OtrVS = !OtrVS
                    ActVer.ActaVS = !NroActa
                    ActVer.TalVS = !TalVS
                Else
                    MsgBox "La Válvula de Seguridad no existe"
                End If
            End With
            
            Set Inspec = New clsInspec
            Set rst1 = Inspec.GetDataAcVer(strAct)
            With rst1
                If Not .EOF And Not .BOF Then
                    ActVer.Refuerz = !Refuerz
                    ActVer.OtrosEns = !OtrosEns
                    ActVer.Alivio = !Alivio
                    ActVer.TipAliv = !TipAliv
                    ActVer.MetAliv = !MetAliv
                    ActVer.Registro = !Registro
                    ActVer.NroReg = !NroReg
                    ActVer.PlacaId = !PlacaId
                    ActVer.TipoInsInt = !TipoInsInt
                    ActVer.InstInsInt = !InstInsInt
                    ActVer.TipoInsExt = !TipoInsExt
                    ActVer.InstInsExt = !InstInsExt
                    ActVer.Cuerpo = !Cuerpo
                    ActVer.CamTubo = !CamTubo
                    ActVer.Observ = !Observ
                Else
                    MsgBox "La Inspección no existe"
                End If
            End With
            Set rst2 = ActVer.PrintRep(Combo1.Text, strConfig)
            Set rst2 = ActVer.GetListRep
            With rst2
                If Not .EOF And Not .BOF Then
                    List1(0).Clear
                    List1(1).Clear
                    List1(2).Clear
                    Do Until .EOF
                        Set rst1 = ActVer.GetDataRep(rst2!ActaNro)
                        List1(0).AddItem rst1!ActaNro
                        List1(1).AddItem rst1!Modelo
                        List1(2).AddItem rst1!IDInterno
                        .MoveNext
                    Loop
                End If
            End With
        Case 1 'Limpiar Archivo
            ActVer.CleanFile
            LoadList
        Case 2 ' Salir
            Unload Me
    End Select
End Sub

Private Sub Form_Load()
    Me.Height = 6495
    Me.Width = 8880
    Me.Left = (frmInicio.ScaleWidth - Me.Width) / 2
    Me.Top = 400
    Dim rst As DAO.Recordset
    Dim rst1 As DAO.Recordset
    Set ActVer = New clsActVer
    Set rst = ActVer.GetList
    With rst
        If .RecordCount > 0 Then
            .MoveFirst
            Do Until .EOF
                If !ActaNro <> "" Then
                    Combo1.AddItem !ActaNro
                End If
                .MoveNext
            Loop
        End If
    End With
    Set rst = ActVer.GetListRep
    With rst
        If Not .EOF And Not .BOF Then
            Do Until .EOF
                Set rst1 = ActVer.GetDataRep(rst!ActaNro)
                List1(0).AddItem rst1!ActaNro
                List1(1).AddItem rst1!Modelo
                List1(2).AddItem rst1!IDInterno
                .MoveNext
            Loop
        End If
    End With
End Sub

Private Sub LoadList()
    Dim I As Integer
    Dim J As Integer
    Dim lngInd As Long
    Dim lngIndex() As Long
    Dim strUsu As String
    Dim strMod As String
    Dim strID As String
    Dim dteFec As Date
    Dim rst As DAO.Recordset
    Set rst = ActVer.GetListRep()
    With rst
        Debug.Print rst.RecordCount
        List1(0).Clear
        List1(1).Clear
        List1(2).Clear
        If Not .EOF And Not .BOF Then
            Do Until .EOF
                List1(0).AddItem !ActaNro
                List1(1).AddItem !Modelo
                List1(2).AddItem !IDInterno
                .MoveNext
            Loop
        End If
    End With
    If List1(0).ListCount > 0 Then
        ReDim lngIndex(List1(2).ListCount - 1)
        For I = 0 To List1(2).ListCount - 1
            lngIndex(I) = I
            For J = I + 1 To List1(2).ListCount - 1
                lngIndex(J) = J
                If List1(2).List(I) > List1(2).List(J) Then
                    'lngInd
                    lngIndex(I) = lngIndex(I) + 1
                    lngIndex(J) = J - 1
                End If
            Next J
        Next I
        For I = 0 To List1(2).ListCount - 1
            List1(2).ItemData(I) = lngIndex(I)
        Next
    End If
End Sub


