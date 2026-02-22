VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsActVer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database

'Acta Verificacion

Private strAct As String
Private dteFec As Date
Private strDia As String
Private strMes As String
Private strAño As String
'Usuario

Private strUsu As String
Private strRub As String
Private strCal As String
Private strNum As String
Private strTel As String
Private strCpos As String
Private strLoc As String
Private strPar As String
Private strPro As String

'Modelo

Private strMod As String
Private strModd As String
Private strFab As String
Private strFlu As String
Private sngCap As String
Private strMat As String
Private strCod As String
Private strDiS As String
Private lngTem As Long
Private sngPre As Single
Private sngPes As Single
Private lngPesVc As Long
Private lngPesOp As Long
Private lngPesAg As Long
Private strTipSol As String
Private strMetSol As String
Private strRadLong As String
Private strRadCirc As String
Private strTipAp As String
Private strDimAp As String

'Aparato

Private strID As String
Private strAñoFab As String
Private strCba As String
Private strTba As String
Private strDba As String
Private strTjt As String
Private strMjt As String
Private strCon As String
Private strTcx As String
Private strMcx As String
Private strMecx As String
Private strDmn As String
Private strRmn As String
Private strDtr As String
Private strTtr As String
Private strRtr As String
Private strCnv As String
Private strTnv As String
Private strTpr As String
Private strCpr As String
Private strCnpr As String
Private strTpg As String
Private strCpg As String
Private strDpg As String
Private strTas As String
Private strMas As String

' Medición de espesaores

Private strAcME As String
Private sngMinE  As Single
Private sngMinC1 As Single
Private sngMinC2 As Single

'Prueba Hidraulica

Private strAcPH As String
Private dteFecPH As Date
Private dtePrxPH As Date
Private strDPPH As String
Private strMPPH As String
Private strAPPH As String
Private strDPH  As String
Private strBPH  As String
Private lngTPH As Long
Private strRPH As String

'Prueba Neumatica

Private strAcPN As String
Private dteFecPN As Date
Private dtePrxPN As Date
Private sngPPN As Single
Private strDPN  As String
Private strRPN As String

'Envolvente

Private sngDenv As Single
Private sngLenv As Single
Private sngDsenv As Single

'Cabezales

Private strTCab As String
Private sngDsC1 As Single
Private sngDsC2 As Single
Private sngDiC1 As Single
Private sngDiC2 As Single

' Valvulas de Seguridad

Private strAcVS As String
Private strTipVS As String
Private strCanVS As String
Private strDiaVS As String
Private strOtrVS As String
Private strTalVS As String

' Inspeccion

Private strAcIE As String
Private blnAlv As Boolean
Private strTAlv As String
Private strMAlv As String
Private blnReg As Boolean
Private strNroReg As String
Private blnPla As Boolean
Private strTipI As String
Private strInsI As String
Private strTipE As String
Private strInsE As String
Private strCpo As String
Private strTub As String
Private strObs As String
Private strRef As String
Private strOEns As String
Private strTAT As String
'Private strOEns As String
' Encuadre

Private strEnc As String






Private strAcRD As String
Private strAcUS As String
Private strTII As String
Private strIII As String
Private strTIE As String
Private strIIE As String

' Acta de Verificacion

Public Property Get ActaNro() As String
    ActaNro = strAct
End Property

Public Property Let ActaNro(ByVal strValue As String)
    strAct = strValue
End Property

Public Property Get Fecha() As Date
    Fecha = dteFec
End Property

Public Property Let Fecha(ByVal dteValue As Date)
    dteFec = dteValue
End Property

Public Property Get Dia() As String
    Dia = strDia
End Property

Public Property Let Dia(ByVal strValue As String)
    strDia = strValue
End Property

Public Property Get Mes() As String
    Mes = strMes
End Property

Public Property Let Mes(ByVal strValue As String)
    strMes = strValue
End Property

Public Property Get Año() As String
    Año = strAño
End Property

Public Property Let Año(ByVal strValue As String)
    strAño = strValue
End Property

' Usuario

Public Property Get Usuario() As String
    Usuario = strUsu
End Property

Public Property Let Usuario(ByVal strValue As String)
    strUsu = strValue
End Property

Public Property Get Rubro() As String
    Rubro = strRub
End Property

Public Property Let Rubro(ByVal strValue As String)
    strRub = strValue
End Property

Public Property Get Calle() As String
    Calle = strCal
End Property

Public Property Let Calle(ByVal strValue As String)
    strCal = strValue
End Property

Public Property Get Numero() As String
    Numero = strNum
End Property

Public Property Let Numero(ByVal strValue As String)
    strNum = strValue
End Property

Public Property Get CodPos() As String
    CodPos = strCpos
End Property

Public Property Let CodPos(ByVal strValue As String)
    strCpos = strValue
End Property

Public Property Get Telefono() As String
    Telefono = strTel
End Property

Public Property Let Telefono(ByVal strValue As String)
    strTel = strValue
End Property

Public Property Get Localidad() As String
    Localidad = strLoc
End Property

Public Property Let Localidad(ByVal strValue As String)
    strLoc = strValue
End Property

Public Property Get Partido() As String
    Partido = strPar
End Property

Public Property Let Partido(ByVal strValue As String)
    strPar = strValue
End Property

Public Property Get Provincia() As String
    Provincia = strPro
End Property

Public Property Let Provincia(ByVal strValue As String)
    strPro = strValue
End Property

' Modelo

Public Property Get Modelo() As String
    Modelo = strMod
End Property

Public Property Let Modelo(ByVal strValue As String)
    strMod = strValue
End Property

Public Property Get Fabricante() As String
    Fabricante = strFab
End Property

Public Property Let Fabricante(ByVal strValue As String)
    strFab = strValue
End Property

Public Property Get Modd() As String
    Modd = strModd
End Property

Public Property Let Modd(ByVal strValue As String)
    strModd = strValue
End Property

Public Property Get Fluido() As String
    Fluido = strFlu
End Property

Public Property Let Fluido(ByVal strValue As String)
    strFlu = strValue
End Property

Public Property Get CapacNom() As Single
    CapacNom = sngCap
End Property

Public Property Let CapacNom(ByVal sngValue As Single)
    sngCap = sngValue
End Property

Public Property Get Codigo() As String
    Codigo = strCod
End Property

Public Property Let Codigo(ByVal strValue As String)
    strCod = strValue
End Property

Public Property Get TempMaxAdm() As Long
    TempMaxAdm = lngTem
End Property

Public Property Let TempMaxAdm(ByVal lngValue As Long)
    lngTem = lngValue
End Property

Public Property Get PresionMaxAdm() As Single
    PresionMaxAdm = sngPre
End Property

Public Property Let PresionMaxAdm(ByVal sngValue As Single)
    sngPre = sngValue
End Property

Public Property Get Peso() As Single
    Peso = sngPes
End Property

Public Property Let Peso(ByVal sngValue As Single)
    sngPes = sngValue
End Property

Public Property Get PesVac() As Long
    PesVac = lngPesVc
End Property

Public Property Let PesVac(ByVal lngValue As Long)
    lngPesVc = lngValue
End Property

Public Property Get PesOp() As Long
    PesOp = lngPesOp
End Property

Public Property Let PesOp(ByVal lngValue As Long)
    lngPesOp = lngValue
End Property

Public Property Get PesAgua() As Long
    PesAgua = lngPesAg
End Property

Public Property Let PesAgua(ByVal lngValue As Long)
    lngPesAg = lngValue
End Property

Public Property Get Material() As String
    Material = strMat
End Property

Public Property Let Material(ByVal strValue As String)
    strMat = strValue
End Property

Public Property Get TipSol() As String
    TipSol = strTipSol
End Property

Public Property Let TipSol(ByVal strValue As String)
    strTipSol = strValue
End Property

Public Property Get MetSol() As String
    MetSol = strMetSol
End Property

Public Property Let MetSol(ByVal strValue As String)
    strMetSol = strValue
End Property

Public Property Get RadLong() As String
    RadLong = strRadLong
End Property

Public Property Let RadLong(ByVal strValue As String)
    strRadLong = strValue
End Property

Public Property Get RadCirc() As String
    RadCirc = strRadCirc
End Property

Public Property Let RadCirc(ByVal strValue As String)
    strRadCirc = strValue
End Property

Public Property Get Config() As String
    Config = strCon
End Property

Public Property Let Config(ByVal strValue As String)
    strCon = strValue
End Property

Public Property Get Dispos() As String
    Dispos = strDiS
End Property

Public Property Let Dispos(ByVal strValue As String)
    strDiS = strValue
End Property

Public Property Get TipoAp() As String
    TipoAp = strTipAp
End Property

Public Property Let TipoAp(ByVal strValue As String)
    strTipAp = strValue
End Property

Public Property Get DimAp() As String
    DimAp = strDimAp
End Property

Public Property Let DimAp(ByVal strValue As String)
    strDimAp = strValue
End Property

' Medicion de espesores

Public Property Get ActaME() As String
    ActaME = strAcME
End Property

Public Property Let ActaME(ByVal strValue As String)
    strAcME = strValue
End Property

Public Property Get MinE() As Single
    MinE = sngMinE
End Property

Public Property Let MinE(ByVal sngValue As Single)
    sngMinE = sngValue
End Property

Public Property Get MinC1() As Single
    MinC1 = sngMinC1
End Property

Public Property Let MinC1(ByVal sngValue As Single)
    sngMinC1 = sngValue
End Property

Public Property Get MinC2() As Single
    MinC2 = sngMinC2
End Property

Public Property Let MinC2(ByVal sngValue As Single)
    sngMinC2 = sngValue
End Property

' Prueba Hidraulica

Public Property Get ActaPH() As String
    ActaPH = strAcPH
End Property

Public Property Let ActaPH(ByVal strValue As String)
    strAcPH = strValue
End Property

Public Property Get FechaPH() As Date
    FechaPH = dteFecPH
End Property

Public Property Let FechaPH(ByVal dteValue As Date)
    dteFecPH = dteValue
End Property

Public Property Get ProxPH() As Date
    ProxPH = dtePrxPH
End Property

Public Property Let ProxPH(ByVal dteValue As Date)
    dtePrxPH = dteValue
End Property

Public Property Get DiaProxPH() As String
    DiaProxPH = strDPPH
End Property

Public Property Let DiaProxPH(ByVal strValue As String)
    strDPPH = strValue
End Property

Public Property Get MesProxPH() As String
    MesProxPH = strMPPH
End Property

Public Property Let MesProxPH(ByVal strValue As String)
    strMPPH = strValue
End Property

Public Property Get AñoProxPH() As String
    AñoProxPH = strAPPH
End Property

Public Property Let AñoProxPH(ByVal strValue As String)
    strAPPH = strValue
End Property

Public Property Get BombPH() As String
    BombPH = strBPH
End Property

Public Property Let BombPH(ByVal strValue As String)
    strBPH = strValue
End Property

Public Property Get DurPH() As String
    DurPH = strDPH
End Property

Public Property Let DurPH(ByVal strValue As String)
    strDPH = strValue
End Property

Public Property Get TempPH() As Long
    TempPH = lngTPH
End Property

Public Property Let TempPH(ByVal lngValue As Long)
    lngTPH = lngValue
End Property

Public Property Get RanPH() As String
    RanPH = strRPH
End Property

Public Property Let RanPH(ByVal strValue As String)
    strRPH = strValue
End Property

' Prueba Neumatica

Public Property Get ActaPN() As String
    ActaPN = strAcPN
End Property

Public Property Let ActaPN(ByVal strValue As String)
    strAcPN = strValue
End Property

Public Property Get FechaPN() As Date
    FechaPN = dteFecPN
End Property

Public Property Let FechaPN(ByVal dteValue As Date)
    dteFecPN = dteValue
End Property

Public Property Get ProxPN() As Date
    ProxPN = dtePrxPN
End Property

Public Property Let ProxPN(ByVal dteValue As Date)
    dtePrxPN = dteValue
End Property

Public Property Get PresPN() As Single
    PresPN = sngPPN
End Property

Public Property Let PresPN(ByVal sngValue As Single)
    sngPPN = sngValue
End Property


Public Property Get DurPN() As String
    DurPN = strDPN
End Property

Public Property Let DurPN(ByVal strValue As String)
    strDPN = strValue
End Property

Public Property Get RanPN() As String
    RanPN = strRPN
End Property

Public Property Let RanPN(ByVal strValue As String)
    strRPN = strValue
End Property

' Envolvente

Public Property Get DiamEnv() As Single
    DiamEnv = sngDenv
End Property

Public Property Let DiamEnv(ByVal sngValue As Single)
    sngDenv = sngValue
End Property

Public Property Get LongEnv() As Single
    LongEnv = sngLenv
End Property

Public Property Let LongEnv(ByVal sngValue As Single)
    sngLenv = sngValue
End Property

Public Property Get DesEnv() As Single
    DesEnv = sngDsenv
End Property

Public Property Let DesEnv(ByVal sngValue As Single)
    sngDsenv = sngValue
End Property

'Cabezales

Public Property Get TipoCab() As String
    TipoCab = strTCab
End Property

Public Property Let TipoCab(ByVal strValue As String)
    strTCab = strValue
End Property

Public Property Get DesarC1() As Single
    DesarC1 = sngDsC1
End Property

Public Property Let DesarC1(ByVal sngValue As Single)
    sngDsC1 = sngValue
End Property
                
Public Property Get DesarC2() As Single
    DesarC2 = sngDsC2
End Property

Public Property Let DesarC2(ByVal sngValue As Single)
    sngDsC2 = sngValue
End Property
                
Public Property Get DiamC1() As Single
    DiamC1 = sngDiC1
End Property

Public Property Let DiamC1(ByVal sngValue As Single)
    sngDiC1 = sngValue
End Property
                
Public Property Get DiamC2() As Single
    DiamC2 = sngDiC2
End Property

Public Property Let DiamC2(ByVal sngValue As Single)
    sngDiC2 = sngValue
End Property

'Aparato

Public Property Get AñoFab() As String
    AñoFab = strAñoFab
End Property

Public Property Let AñoFab(ByVal strValue As String)
    strAñoFab = strValue
End Property

Public Property Get ID() As String
    ID = strID
End Property

Public Property Let ID(ByVal strValue As String)
    strID = strValue
End Property

Public Property Get TipoAlivTens() As String
    TipoAlivTens = strTAT
End Property

Public Property Let TipoAlivTens(ByVal strValue As String)
    strTAT = strValue
End Property

Public Property Get MetAlivTens() As String
    MetAlivTens = strMat
End Property

Public Property Let MetAlivTens(ByVal strValue As String)
    strMat = strValue
End Property

Public Property Get CanBocAcc() As String
    CanBocAcc = strCba
End Property

Public Property Let CanBocAcc(ByVal strValue As String)
    strCba = strValue
End Property

Public Property Get TipoBocAcc() As String
    TipoBocAcc = strTba
End Property

Public Property Let TipoBocAcc(ByVal strValue As String)
    strTba = strValue
End Property

Public Property Get DimBocAcc() As String
    DimBocAcc = strDba
End Property

Public Property Let DimBocAcc(ByVal strValue As String)
    strDba = strValue
End Property

Public Property Get TipoJta() As String
    TipoJta = strTjt
End Property

Public Property Let TipoJta(ByVal strValue As String)
    strTjt = strValue
End Property

Public Property Get MatJta() As String
    MatJta = strMjt
End Property

Public Property Let MatJta(ByVal strValue As String)
    strMjt = strValue
End Property

Public Property Get Conex() As String
    Conex = strCon
End Property

Public Property Let Conex(ByVal strValue As String)
    strCon = strValue
End Property

Public Property Get TipoConex() As String
    TipoConex = strTcx
End Property

Public Property Let TipoConex(ByVal strValue As String)
    strTcx = strValue
End Property
Public Property Get MatConex() As String
    MatConex = strMcx
End Property

Public Property Let MatConex(ByVal strValue As String)
    strMcx = strValue
End Property

Public Property Get MedConex() As String
    MedConex = strMecx
End Property

Public Property Let MedConex(ByVal strValue As String)
    strMecx = strValue
End Property

Public Property Get DiaMan() As String
    DiaMan = strDmn
End Property

Public Property Let DiaMan(ByVal strValue As String)
    strDmn = strValue
End Property

Public Property Get RangMan() As String
    RangMan = strRmn
End Property

Public Property Let RangMan(ByVal strValue As String)
    strRmn = strValue
End Property

Public Property Get DiaTerm() As String
    DiaTerm = strDtr
End Property

Public Property Let DiaTerm(ByVal strValue As String)
    strDtr = strValue
End Property

Public Property Get TipoTerm() As String
    TipoTerm = strTtr
End Property

Public Property Let TipoTerm(ByVal strValue As String)
    strTtr = strValue
End Property

Public Property Get RangTerm() As String
    RangTerm = strRtr
End Property

Public Property Let RangTerm(ByVal strValue As String)
    strRtr = strValue
End Property

Public Property Get CanNiv() As String
    CanNiv = strCnv
End Property

Public Property Let CanNiv(ByVal strValue As String)
    strCnv = strValue
End Property

Public Property Get TipoNiv() As String
    TipoNiv = strTnv
End Property

Public Property Let TipoNiv(ByVal strValue As String)
    strTnv = strValue
End Property

Public Property Get TipoPres() As String
    TipoPres = strTpr
End Property

Public Property Let TipoPres(ByVal strValue As String)
    strTpr = strValue
End Property

Public Property Get CalibPres() As String
    CalibPres = strCpr
End Property

Public Property Let CalibPres(ByVal strValue As String)
    strCpr = strValue
End Property

Public Property Get CanPres() As String
    CanPres = strCnpr
End Property

Public Property Let CanPres(ByVal strValue As String)
    strCnpr = strValue
End Property

Public Property Get TipVS() As String
    TipVS = strTipVS
End Property

Public Property Let TipVS(ByVal strValue As String)
    strTipVS = strValue
End Property

Public Property Get CanVS() As String
    CanVS = strCanVS
End Property

Public Property Let CanVS(ByVal strValue As String)
    strCanVS = strValue
End Property

Public Property Get DiaVS() As String
    DiaVS = strDiaVS
End Property

Public Property Let DiaVS(ByVal strValue As String)
    strDiaVS = strValue
End Property

Public Property Get OtrVS() As String
    OtrVS = strOtrVS
End Property

Public Property Let OtrVS(ByVal strValue As String)
    strOtrVS = strValue
End Property

Public Property Get ActaVS() As String
    ActaVS = strAcVS
End Property

Public Property Let ActaVS(ByVal strValue As String)
    strAcVS = strValue
End Property

Public Property Get TalVS() As String
    TalVS = strTalVS
End Property

Public Property Let TalVS(ByVal strValue As String)
    strTalVS = strValue
End Property

Public Property Get TipPurg() As String
    TipPurg = strTpg
End Property

Public Property Let TipPurg(ByVal strValue As String)
    strTpg = strValue
End Property

Public Property Get CanPurg() As String
    CanPurg = strCpg
End Property

Public Property Let CanPurg(ByVal strValue As String)
    strCpg = strValue
End Property

Public Property Get DiaPurg() As String
    DiaPurg = strDpg
End Property

Public Property Let DiaPurg(ByVal strValue As String)
    strDpg = strValue
End Property

Public Property Get TipoAis() As String
    TipoAis = strTas
End Property

Public Property Let TipoAis(ByVal strValue As String)
    strTas = strValue
End Property

Public Property Get MatAis() As String
    MatAis = strMas
End Property

Public Property Let MatAis(ByVal strValue As String)
    strMas = strValue
End Property

Public Property Get ActaIE() As String
    ActaIE = strAcIE
End Property

Public Property Let ActaIE(ByVal strValue As String)
    strAcIE = strValue
End Property

Public Property Get Alivio() As Boolean
    Alivio = blnAlv
End Property

Public Property Let Alivio(ByVal blnValue As Boolean)
    blnAlv = blnValue
End Property

Public Property Get TipAliv() As String
    TipAliv = strTAlv
End Property

Public Property Let TipAliv(ByVal strValue As String)
    strTAlv = strValue
End Property

Public Property Get MetAliv() As String
    MetAliv = strMAlv
End Property

Public Property Let MetAliv(ByVal strValue As String)
    strMAlv = strValue
End Property

Public Property Get Registro() As Boolean
    Registro = blnReg
End Property

Public Property Let Registro(ByVal blnValue As Boolean)
    blnReg = blnValue
End Property

Public Property Get NroReg() As String
    NroReg = strNroReg
End Property

Public Property Let NroReg(ByVal strValue As String)
    strNroReg = strValue
End Property

Public Property Get PlacaId() As Boolean
    PlacaId = blnPla
End Property

Public Property Let PlacaId(ByVal blnValue As Boolean)
    blnPla = blnValue
End Property

Public Property Get TipoInsInt() As String
    TipoInsInt = strTipI
End Property

Public Property Let TipoInsInt(ByVal strValue As String)
    strTipI = strValue
End Property

Public Property Get InstInsInt() As String
    InstInsInt = strInsI
End Property

Public Property Let InstInsInt(ByVal strValue As String)
    strInsI = strValue
End Property

Public Property Get TipoInsExt() As String
    TipoInsExt = strTipE
End Property

Public Property Let TipoInsExt(ByVal strValue As String)
    strTipE = strValue
End Property

Public Property Get InstInsExt() As String
    InstInsExt = strInsE
End Property

Public Property Let InstInsExt(ByVal strValue As String)
    strInsE = strValue
End Property

Public Property Get Cuerpo() As String
    Cuerpo = strCpo
End Property

Public Property Let Cuerpo(ByVal strValue As String)
    strCpo = strValue
End Property

Public Property Get CamTubo() As String
    CamTubo = strTub
End Property

Public Property Let CamTubo(ByVal strValue As String)
    strTub = strValue
End Property

Public Property Get Observ() As String
    Observ = strObs
End Property

Public Property Let Observ(ByVal strValue As String)
    strObs = strValue
End Property

Public Property Get Refuerz() As String
    Refuerz = strRef
End Property

Public Property Let Refuerz(ByVal strValue As String)
    strRef = strValue
End Property

Public Property Get OtrosEns() As String
    OtrosEns = strOEns
End Property

Public Property Let OtrosEns(ByVal strValue As String)
    strOEns = strValue
End Property

Public Property Get ActaRD() As String
    ActaRD = strAcRD
End Property

Public Property Let ActaRD(ByVal strValue As String)
    strAcRD = strValue
End Property

Public Property Get ActaUS() As String
    ActaUS = strAcUS
End Property

Public Property Let ActaUS(ByVal strValue As String)
    strAcUS = strValue
End Property

Public Property Get Encuadre() As String
    Encuadre = strEnc
End Property

Public Property Let Encuadre(ByVal strValue As String)
    strEnc = strValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub
Public Function GetList() As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "SELECT ActaNro FROM ActasVer"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListAV" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListAV")
        Else
            Set qdfDummy = .CreateQueryDef("GetListAV", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetList = rst
End Function

Public Function GetListRep() As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "SELECT ActaNro FROM PrintActas"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListAVP" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListAVP")
        Else
            Set qdfDummy = .CreateQueryDef("GetListAVP", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListRep = rst
End Function

Public Function GetData(strAct As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [ACT] String;"
    strSQL = strSQL & "SELECT * FROM ActasVer "
    strSQL = strSQL & "WHERE ActaNro=[ACT]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataAV" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataAV")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataAV", strSQL)
        End If
    End With
    qdfDummy.Parameters("ACT") = strAct
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Function GetDataRep(strAct As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [ACT] String;"
    strSQL = strSQL & "SELECT * FROM PrintActas "
    strSQL = strSQL & "WHERE ActaNro=[ACT]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataAVP" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataAVP")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataAVP", strSQL)
        End If
    End With
    qdfDummy.Parameters("ACT") = strAct
    Set rst = qdfDummy.OpenRecordset()
    Set GetDataRep = rst
End Function

Public Function GetFec(strAct As String)
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT Fecha FROM ActasVer "
    strSQL = strSQL & "WHERE ActaNro=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetFecAV" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetFecAV")
        Else
            Set qdfDummy = .CreateQueryDef("GetFecAV", strSQL)
        End If
    End With
    qdfDummy.Parameters("NRO") = strAct
    Set rst = qdfDummy.OpenRecordset()
    Set GetFec = rst
    Debug.Print rst.RecordCount
End Function


Public Sub Save(strAct As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strAct)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !ActaNro = ActaNro
        Else
            .Edit
        End If
        !Usuario = Usuario
        !Modelo = Modelo
        !IDInterno = ID
        !Fecha = Fecha
        !FechaPH = FechaPH
        !ProxPH = ProxPH
        !Encuadre = Encuadre
        !ActaME = ActaME
        !ActaPH = ActaPH
        !ActaPN = ActaPN
        !ActaVS = ActaVS
        !CanVS = CanVS
        !ActaIE = ActaIE
        !ActaRD = ActaRD
        !ActaUS = ActaUS
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Delete(strNro As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strNro)
    With rst
        If .EOF And .BOF Then
            MsgBox "No se ha seleccionado el Acta a Eliminar", vbInformation + vbOKOnly, "Registro Inexistente"
        Else
            If MsgBox("Está seguro de eliminar el Acta", vbQuestion + vbOKCancel, "Eliminar Acta de Verificación") = vbOK Then
                .Delete
            End If
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Function PrintRep(strAct As String, strConfig As String) As DAO.Recordset
    Dim rst As DAO.Recordset
    Set rst = GetDataRep(strAct)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !ActaNro = ActaNro
        Else
            .Edit
        End If
        'Acta de Verificación
        !Encuadre = Encuadre
        !ActaNro = strAct
        !Dia = Dia
        !Mes = Mes
        !Año = Año
        !DiaProxPH = DiaProxPH
        !MesProxPH = MesProxPH
        !AñoProxPH = AñoProxPH
        'Usuario
        !Usuario = Usuario
        !Rubro = Rubro
        !Calle = Calle
        !Numero = Numero
        !Telefono = Telefono
        !Localidad = Localidad
        !CodPos = CodPos
        !Partido = Partido
        !Provincia = Provincia
        'Modelo
        !Modelo = Modelo
        !Fabricante = Fabricante
        !Modd = Modd
        !Fluido = Fluido
        !CapacNom = CapacNom
        !Material = Material
        !Codigo = Codigo
        !Dispos = Dispos
        !TempDis = TempMaxAdm
        !TempTra = TempMaxAdm * 0.8
        !PresMaxCuer = PresionMaxAdm
        !PresPHCuer = PresionMaxAdm * 1.3
        !TipoAp = TipoAp
        !DimAp = DimAp
        !PesVac = PesVac
        !PesOp = PesOp
        !PesAgua = PesAgua
        !TipSol = TipSol
        !MetSol = MetSol
        !RadCirc = RadCirc
        !RadLong = RadLong
        !Codigo = Codigo
        !Dispos = Dispos
        'Aparato
        !IDInterno = ID
        !AñoFab = AñoFab
        !CanBocAcc = CanBocAcc
        !TipoBocAcc = TipoBocAcc
        !DimBocAcc = DimBocAcc
        !TipoJta = TipoJta
        !MatJta = MatJta
        !Conex = Conex
        !TipoConex = TipoConex
        !MatConex = MatConex
        !MedConex = MedConex
        !DiaMan = DiaMan
        !RangMan = RangMan
        !DiaTerm = DiaTerm
        !TipoTerm = TipoTerm
        !RangTerm = RangTerm
        !CanNiv = CanNiv
        !TipoNiv = TipoNiv
        !TipoPres = TipoPres
        !CalibPres = CalibPres
        !CanPres = CanPres
        !TipPurg = TipPurg
        !CanPurg = CanPurg
        !DiaPurg = DiaPurg
        !TipoAis = TipoAis
        !MatAis = MatAis
        ' Medicion de espesores
        !MinE = MinE
        !MinC1 = MinC1
        !MinC2 = MinC2
        ' Prueba Hidraulica
        If ActaPH <> "" Then
            !ActaPH = ActaPH
            !DurPH = DurPH
            !BombPH = BombPH
            !TempPH = TempPH
            !RanPH = RanPH
        End If
        ' Prueba Neumatica
        If ActaPN <> "" Then
            !ActaPN = ActaPN
            !FechaPN = FechaPN
'            !PrD = Day(!ProxPN)
'            !PrM = Month(!ProxPN)
'            !PrA = Year(!ProxPN)
            !PresPN = PresPN
            !DurPN = DurPN
            !RanPN = RanPN
        End If
        
        'Envolvente
        !DiamEnv = DiamEnv
        !LongEnv = LongEnv
        !DesEnv = DesEnv
        'Cabezales
        Select Case strConfig
            Case 12
                !TipoCab = "TORISFERICOS"
                !DesC1 = DesarC1
                !DiamC1 = DiamC1
                !DesC2 = DesarC2
                !DiamC2 = DiamC2
            Case 13
                !TipoCab = "SEMIELIPTICOS"
                !DesC1 = DesarC1
                !DiamC1 = DiamC1
                !DesC2 = DesarC2
                !DiamC2 = DiamC2
            Case 15
                !TipoCab = "SEMIESFERICOS"
                !DesC1 = DesarC1
                !DiamC1 = DiamC1
                !DesC2 = DesarC2
                !DiamC2 = DiamC2
        End Select
        ' Valvulas de Seguridad
        !ActaVS = ActaVS
        !TipVS = TipVS
        !CanVS = CanVS
        !DiaVS = DiaVS
        !OtrVS = OtrVS
        !TalVS = TalVS

        ' Valvulas de Seguridad
        !ActaIE = ActaIE
        !Refuerz = Refuerz
        !OtrosEns = OtrosEns
        !Alivio = Alivio
        !TipAliv = TipAliv
        !MetAliv = MetAliv
        !Registro = Registro
        !NroReg = NroReg
        !PlacaId = PlacaId
        !TipoInsInt = TipoInsInt
        !InstInsInt = InstInsInt
        !TipoInsExt = TipoInsExt
        !InstInsExt = InstInsExt
        !RepCuer = Cuerpo
        !RepTub = CamTubo
        !Observ = Observ


'        If US = True Then
'            !UltSol = True
'            !ActaUS = ActaUS
'        Else
'            !UltSol = False
'        End If
        .Update
    End With
    rst.Close
End Function

Public Function DimFile() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT * FROM PrintActas"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "DimFileActas" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("DimFileActas")
        Else
            Set qdfDummy = .CreateQueryDef("DimFileActas", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set DimFile = rst
End Function

Public Function CleanFile() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT * FROM PrintActas"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "CleanFileAct" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("CleanFileAct")
        Else
            Set qdfDummy = .CreateQueryDef("CleanFileAct", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    With rst
        Do Until .EOF
            .Delete
            .MoveNext
        Loop
    End With
    Set CleanFile = rst
End Function
