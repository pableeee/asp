VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsMedEsp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private strID As String
Private strNro As String
Private dteFec As Date
Private strEsq As String
Private strAcVer  As String
Private strMeq As String
Private strNoE As String
Private strTrans As String
Private sngE11 As Single
Private sngE12 As Single
Private sngE13 As Single
Private sngE14 As Single
Private sngE21 As Single
Private sngE22 As Single
Private sngE23 As Single
Private sngE24 As Single
Private sngE31 As Single
Private sngE32 As Single
Private sngE33 As Single
Private sngE34 As Single
Private sngE41 As Single
Private sngE42 As Single
Private sngE43 As Single
Private sngE44 As Single
Private sngE19 As Single
Private sngE110 As Single
Private sngE111 As Single
Private sngE29 As Single
Private sngE210 As Single
Private sngE211 As Single
Private sngC11 As Single
Private sngC12 As Single
Private sngC13 As Single
Private sngC14 As Single
Private sngC15 As Single
Private sngC16 As Single
Private sngC21 As Single
Private sngC22 As Single
Private sngC23 As Single
Private sngC24 As Single
Private sngC25 As Single
Private sngC26 As Single
' Corregido hasta aqui
Private sngT11 As Single
Private sngT12 As Single
Private sngT13 As Single
Private sngT14 As Single
Private sngT21 As Single
Private sngT22 As Single
Private sngT23 As Single
Private sngT24 As Single
Private sngB11 As Single
Private sngB12 As Single
Private sngB13 As Single
Private sngB14 As Single
Private sngB21 As Single
Private sngB22 As Single
Private sngB23 As Single
Private sngB24 As Single
Private sngP11 As Single
Private sngP12 As Single
Private sngP13 As Single
Private sngP14 As Single
Private sngP21 As Single
Private sngP22 As Single
Private sngP23 As Single
Private sngP24 As Single

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Public Property Get Usuario() As String
    Usuario = strUsu
End Property

Public Property Let Usuario(ByVal strValue As String)
    strUsu = strValue
End Property

Public Property Get Modelo() As String
    Modelo = strMod
End Property

Public Property Let Modelo(ByVal strValue As String)
    strMod = strValue
End Property

Public Property Get ID() As String
    ID = strID
End Property

Public Property Let ID(ByVal strValue As String)
    strID = strValue
End Property

Public Property Get NroActa() As String
    NroActa = strNro
End Property

Public Property Let NroActa(ByVal strValue As String)
    strNro = strValue
End Property

Public Property Get NroAcVer() As String
    NroAcVer = strAcVer
End Property

Public Property Let NroAcVer(ByVal strValue As String)
    strAcVer = strValue
End Property

Public Property Get Fecha() As Date
    Fecha = dteFec
End Property

Public Property Let Fecha(ByVal dteValue As Date)
    dteFec = dteValue
End Property

Public Property Get Esquema() As String
    Esquema = strEsq
End Property

Public Property Let Esquema(ByVal strValue As String)
    strEsq = strValue
End Property

Public Property Get EqMedModr() As String
    EqMedModr = strMeq
End Property

Public Property Let EqMedModr(ByVal strValue As String)
    strMeq = strValue
End Property

Public Property Get EqMedNro() As String
    EqMedNro = strNoE
End Property

Public Property Let EqMedNro(ByVal strValue As String)
    strNro = strValue
End Property

Public Property Get EqMedTrans() As String
    EqMedTrans = strTrans
End Property

Public Property Let EqMedTrans(ByVal strValue As String)
    strTrans = strValue
End Property

Public Property Get E11() As Single
    E11 = sngE11
End Property

Public Property Let E11(ByVal sngValue As Single)
    sngE11 = sngValue
End Property

Public Property Get E12() As Single
    E12 = sngE12
End Property

Public Property Let E12(ByVal sngValue As Single)
    sngE12 = sngValue
End Property

Public Property Get E13() As Single
    E13 = sngE13
End Property

Public Property Let E13(ByVal sngValue As Single)
    sngE13 = sngValue
End Property

Public Property Get E14() As Single
    E14 = sngE14
End Property

Public Property Let E14(ByVal sngValue As Single)
    sngE14 = sngValue
End Property

Public Property Get E21() As Single
    E21 = sngE21
End Property

Public Property Let E21(ByVal sngValue As Single)
    sngE21 = sngValue
End Property

Public Property Get E22() As Single
    E22 = sngE22
End Property

Public Property Let E22(ByVal sngValue As Single)
    sngE22 = sngValue
End Property

Public Property Get E23() As Single
    E23 = sngE23
End Property

Public Property Let E23(ByVal sngValue As Single)
    sngE23 = sngValue
End Property

Public Property Get E24() As Single
    E24 = sngE24
End Property

Public Property Let E24(ByVal sngValue As Single)
    sngE24 = sngValue
End Property

Public Property Get E31() As Single
    E31 = sngE31
End Property

Public Property Let E31(ByVal sngValue As Single)
    sngE31 = sngValue
End Property

Public Property Get E32() As Single
    E32 = sngE32
End Property

Public Property Let E32(ByVal sngValue As Single)
    sngE32 = sngValue
End Property

Public Property Get E33() As Single
    E33 = sngE33
End Property

Public Property Let E33(ByVal sngValue As Single)
    sngE33 = sngValue
End Property

Public Property Get E34() As Single
    E34 = sngE34
End Property

Public Property Let E34(ByVal sngValue As Single)
    sngE34 = sngValue
End Property

Public Property Get E41() As Single
    E41 = sngE41
End Property

Public Property Let E41(ByVal sngValue As Single)
    sngE41 = sngValue
End Property

Public Property Get E42() As Single
    E42 = sngE42
End Property

Public Property Let E42(ByVal sngValue As Single)
    sngE42 = sngValue
End Property

Public Property Get E43() As Single
    E43 = sngE43
End Property

Public Property Let E43(ByVal sngValue As Single)
    sngE43 = sngValue
End Property

Public Property Get E44() As Single
    E44 = sngE44
End Property

Public Property Let E44(ByVal sngValue As Single)
    sngE44 = sngValue
End Property

Public Property Let E19(ByVal sngValue As Single)
    sngE19 = sngValue
End Property

Public Property Get E19() As Single
    E19 = sngE19
End Property

Public Property Let E110(ByVal sngValue As Single)
    sngE110 = sngValue
End Property

Public Property Get E110() As Single
    E110 = sngE110
End Property

Public Property Let E111(ByVal sngValue As Single)
    sngE111 = sngValue
End Property

Public Property Get E111() As Single
    E111 = sngE111
End Property

Public Property Let E29(ByVal sngValue As Single)
    sngE29 = sngValue
End Property

Public Property Get E29() As Single
    E29 = sngE29
End Property

Public Property Let E210(ByVal sngValue As Single)
    sngE210 = sngValue
End Property

Public Property Get E210() As Single
    E210 = sngE210
End Property

Public Property Let E211(ByVal sngValue As Single)
    sngE211 = sngValue
End Property

Public Property Get E211() As Single
    E211 = sngE211
End Property
Public Property Get C11() As Single
    C11 = sngC11
End Property

Public Property Let C11(ByVal sngValue As Single)
    sngC11 = sngValue
End Property

Public Property Get C12() As Single
    C12 = sngC12
End Property

Public Property Let C12(ByVal sngValue As Single)
    sngC12 = sngValue
End Property

Public Property Get C13() As Single
    C13 = sngC13
End Property

Public Property Let C13(ByVal sngValue As Single)
    sngC13 = sngValue
End Property

Public Property Get C14() As Single
    C14 = sngC14
End Property

Public Property Let C14(ByVal sngValue As Single)
    sngC14 = sngValue
End Property

Public Property Get C15() As Single
    C15 = sngC15
End Property

Public Property Let C15(ByVal sngValue As Single)
    sngC15 = sngValue
End Property

Public Property Get C16() As Single
    C16 = sngC16
End Property

Public Property Let C16(ByVal sngValue As Single)
    sngC16 = sngValue
End Property

Public Property Get C21() As Single
    C21 = sngC21
End Property

Public Property Let C21(ByVal sngValue As Single)
    sngC21 = sngValue
End Property

Public Property Get C22() As Single
    C22 = sngC22
End Property

Public Property Let C22(ByVal sngValue As Single)
    sngC22 = sngValue
End Property

Public Property Get C23() As Single
    C23 = sngC23
End Property

Public Property Let C23(ByVal sngValue As Single)
    sngC23 = sngValue
End Property

Public Property Get C24() As Single
    C24 = sngC24
End Property

Public Property Let C24(ByVal sngValue As Single)
    sngC24 = sngValue
End Property

Public Property Get C25() As Single
    C25 = sngC25
End Property

Public Property Let C25(ByVal sngValue As Single)
    sngC25 = sngValue
End Property

Public Property Get C26() As Single
    C26 = sngC26
End Property

Public Property Let C26(ByVal sngValue As Single)
    sngC26 = sngValue
End Property

Public Property Get T11() As Single
    T11 = sngT11
End Property

Public Property Let T11(ByVal sngValue As Single)
    sngT11 = sngValue
End Property

Public Property Get T12() As Single
    T12 = sngT12
End Property

Public Property Let T12(ByVal sngValue As Single)
    sngT12 = sngValue
End Property

Public Property Get T13() As Single
    T13 = sngT13
End Property

Public Property Let T13(ByVal sngValue As Single)
    sngT13 = sngValue
End Property

Public Property Get T14() As Single
    T14 = sngT14
End Property

Public Property Let T14(ByVal sngValue As Single)
    sngT14 = sngValue
End Property

Public Property Get T15() As Single
    T15 = sngT15
End Property

Public Property Let T15(ByVal sngValue As Single)
    sngT15 = sngValue
End Property

Public Property Get T16() As Single
    T16 = sngT16
End Property

Public Property Let T16(ByVal sngValue As Single)
    sngT16 = sngValue
End Property

Public Property Get T21() As Single
    T21 = sngT21
End Property

Public Property Let T21(ByVal sngValue As Single)
    sngT21 = sngValue
End Property

Public Property Get T22() As Single
    T22 = sngT22
End Property

Public Property Let T22(ByVal sngValue As Single)
    sngT22 = sngValue
End Property

Public Property Get T23() As Single
    T23 = sngT23
End Property

Public Property Let T23(ByVal sngValue As Single)
    sngT23 = sngValue
End Property

Public Property Get T24() As Single
    T24 = sngT24
End Property

Public Property Let T24(ByVal sngValue As Single)
    sngT24 = sngValue
End Property

Public Property Get T25() As Single
    T25 = sngT25
End Property

Public Property Let T25(ByVal sngValue As Single)
    sngT25 = sngValue
End Property

Public Property Get T26() As Single
    T26 = sngT26
End Property

Public Property Let T26(ByVal sngValue As Single)
    sngT26 = sngValue
End Property

Public Property Get B11() As Single
    B11 = sngB11
End Property

Public Property Let B11(ByVal sngValue As Single)
    sngB11 = sngValue
End Property

Public Property Get B12() As Single
    B12 = sngB12
End Property

Public Property Let B12(ByVal sngValue As Single)
    sngB12 = sngValue
End Property

Public Property Get B13() As Single
    B13 = sngB13
End Property

Public Property Let B13(ByVal sngValue As Single)
    sngB13 = sngValue
End Property

Public Property Get B14() As Single
    B14 = sngB14
End Property

Public Property Let B14(ByVal sngValue As Single)
    sngB14 = sngValue
End Property

Public Property Get B21() As Single
    B21 = sngB21
End Property

Public Property Let B21(ByVal sngValue As Single)
    sngB21 = sngValue
End Property

Public Property Get B22() As Single
    B22 = sngB22
End Property

Public Property Let B22(ByVal sngValue As Single)
    sngB22 = sngValue
End Property

Public Property Get B23() As Single
    B23 = sngB23
End Property

Public Property Let B23(ByVal sngValue As Single)
    sngB23 = sngValue
End Property

Public Property Get B24() As Single
    B24 = sngB24
End Property

Public Property Let B24(ByVal sngValue As Single)
    sngB24 = sngValue
End Property

Public Property Get P11() As Single
    P11 = sngP11
End Property

Public Property Let P11(ByVal sngValue As Single)
    sngP11 = sngValue
End Property

Public Property Get P12() As Single
    P12 = sngP12
End Property

Public Property Let P12(ByVal sngValue As Single)
    sngP12 = sngValue
End Property

Public Property Get P13() As Single
    P13 = sngP13
End Property

Public Property Let P13(ByVal sngValue As Single)
    sngP13 = sngValue
End Property

Public Property Get P14() As Single
    P14 = sngP14
End Property

Public Property Let P14(ByVal sngValue As Single)
    sngP14 = sngValue
End Property

Public Property Get P21() As Single
    P21 = sngP21
End Property

Public Property Let P21(ByVal sngValue As Single)
    sngP21 = sngValue
End Property

Public Property Get P22() As Single
    P22 = sngP22
End Property

Public Property Let P22(ByVal sngValue As Single)
    sngP22 = sngValue
End Property

Public Property Get P23() As Single
    P23 = sngP23
End Property

Public Property Let P23(ByVal sngValue As Single)
    sngP23 = sngValue
End Property

Public Property Get P24() As Single
    P24 = sngP24
End Property

Public Property Let P24(ByVal sngValue As Single)
    sngP24 = sngValue
End Property

Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub

Public Function GetListRep() As DAO.Recordset
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "SELECT * FROM MedEspImp"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListMEP" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListMEP")
        Else
            Set qdfDummy = .CreateQueryDef("GetListMEP", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListRep = rst
End Function

Public Function GetData(strNro As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT * FROM MedEsp "
    strSQL = strSQL & "WHERE NroActa=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataME" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataME")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataME", strSQL)
        End If
    End With
    qdfDummy.Parameters("NRO") = strNro
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Function GetDataAcVer(strNro As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT * FROM MedEsp "
    strSQL = strSQL & "WHERE NroAcVer=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataAVME" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataAVME")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataAVME", strSQL)
        End If
    End With
    qdfDummy.Parameters("NRO") = strNro
    Set rst = qdfDummy.OpenRecordset()
    Set GetDataAcVer = rst
End Function

Public Sub Save(strNro As String)
    Dim strDia As String
    Dim strMes As String
    Dim strAño As String
    Dim rst As DAO.Recordset
    Set rst = GetData(strNro)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !NroActa = strNro
        Else
            .Edit
        End If
        !Usuario = Usuario
        !Modelo = Modelo
        !IDInterno = ID
        !Fecha = Fecha
        !NroAcVer = NroAcVer
        !Esquema = Esquema
        !EqMedModr = EqMedModr
        !EqMedNro = EqMedNro
        !EqMedTrans = EqMedTrans
        strDia = CStr(Day(Fecha))
        strMes = CStr(Month(Fecha))
        strAño = CStr(Year(Fecha) + 1)
        !ProxME = CDate(strDia & "/" & strMes & "/" & strAño)
        !E11 = E11
        !E12 = E12
        !E13 = E13
        !E14 = E14
        !E21 = E21
        !E22 = E22
        !E23 = E23
        !E24 = E24
        !E31 = E31
        !E32 = E32
        !E33 = E33
        !E34 = E34
        !E41 = E41
        !E42 = E42
        !E43 = E43
        !E44 = E44
        !E19 = E19
        !E110 = E110
        !E111 = E111
        !E29 = E29
        !E210 = E210
        !E211 = E211
        !ProE = Epr
        !MinE = MinEnv
        !C11 = C11
        !C12 = C12
        !C13 = C13
        !C14 = C14
        !C15 = C15
        !C16 = C16
        !C21 = C21
        !C22 = C22
        !C23 = C23
        !C24 = C24
        !C25 = C25
        !C26 = C26
        !MinC1 = MinCab1
        !MinC2 = MinCab2
        !ProC1 = Cpr1
        !ProC2 = Cpr2
        !T11 = T11
        !T12 = T12
        !T13 = T13
        !T14 = T14
        !T21 = T21
        !T22 = T22
        !T23 = T23
        !T24 = T24
        !MinT1 = MinTap1
        !MinT2 = MinTap2
        !ProT1 = Tpr1
        !ProT2 = Tpr2
        !P11 = P11
        !P12 = P12
        !P13 = P13
        !P14 = P14
        !P21 = P21
        !P22 = P22
        !P23 = P23
        !P24 = P24
        !MinP1 = MinPla1
        !MinP2 = MinPla2
        !ProP1 = Ppr1
        !ProP2 = Ppr2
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
            MsgBox "El registro no existe ", vbInformation
        Else
            .Delete
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Function MinEnv()
    Dim I As Integer
    Dim sngMin As Single
    Dim MinE(21) As Single
    If E11 > 0 Then MinE(0) = E11 Else MinE(0) = 100
    If E12 > 0 Then MinE(1) = E12 Else MinE(1) = 100
    If E13 > 0 Then MinE(2) = E13 Else MinE(2) = 100
    If E14 > 0 Then MinE(3) = E14 Else MinE(3) = 100
    If E21 > 0 Then MinE(4) = E21 Else MinE(4) = 100
    If E22 > 0 Then MinE(5) = E22 Else MinE(5) = 100
    If E23 > 0 Then MinE(6) = E23 Else MinE(6) = 100
    If E24 > 0 Then MinE(7) = E24 Else MinE(7) = 100
    If E31 > 0 Then MinE(8) = E31 Else MinE(8) = 100
    If E32 > 0 Then MinE(9) = E32 Else MinE(9) = 100
    If E33 > 0 Then MinE(10) = E33 Else MinE(10) = 100
    If E34 > 0 Then MinE(11) = E34 Else MinE(11) = 100
    If E41 > 0 Then MinE(12) = E41 Else MinE(12) = 100
    If E42 > 0 Then MinE(13) = E42 Else MinE(13) = 100
    If E43 > 0 Then MinE(14) = E43 Else MinE(14) = 100
    If E44 > 0 Then MinE(15) = E44 Else MinE(15) = 100
    If E19 > 0 Then MinE(16) = E19 Else MinE(16) = 100
    If E110 > 0 Then MinE(17) = E110 Else MinE(17) = 100
    If E111 > 0 Then MinE(18) = E111 Else MinE(18) = 100
    If E29 > 0 Then MinE(19) = E29 Else MinE(19) = 100
    If E210 > 0 Then MinE(20) = E210 Else MinE(20) = 100
    If E211 > 0 Then MinE(21) = E211 Else MinE(21) = 100
    sngMin = 100
    For I = 0 To 21
        If MinE(I) < sngMin Then
            sngMin = MinE(I)
        End If
    Next
    If sngMin <> 100 Then
        MinEnv = sngMin
    Else
        MinEnv = 0
    End If
End Function

Public Function MinCab1()
    Dim I As Integer
    Dim sngMin As Single
    Dim MinC(5) As Single
    If C11 > 0 Then MinC(0) = C11 Else MinC(0) = 100
    If C12 > 0 Then MinC(1) = C12 Else MinC(1) = 100
    If C13 > 0 Then MinC(2) = C13 Else MinC(2) = 100
    If C14 > 0 Then MinC(3) = C14 Else MinC(3) = 100
    If C15 > 0 Then MinC(4) = C15 Else MinC(4) = 100
    If C16 > 0 Then MinC(5) = C16 Else MinC(5) = 100
    sngMin = 100
    For I = 0 To 5
        If MinC(I) < sngMin Then
            sngMin = MinC(I)
        End If
    Next
    If sngMin <> 100 Then
        MinCab1 = sngMin
    Else
        MinCab1 = 0
    End If
End Function

Public Function MinCab2()
    Dim I As Integer
    Dim sngMin As Single
    Dim MinC(5) As Single
    If C21 > 0 Then MinC(0) = C21 Else MinC(0) = 100
    If C22 > 0 Then MinC(1) = C22 Else MinC(1) = 100
    If C23 > 0 Then MinC(2) = C23 Else MinC(2) = 100
    If C24 > 0 Then MinC(3) = C24 Else MinC(3) = 100
    If C25 > 0 Then MinC(4) = C25 Else MinC(4) = 100
    If C26 > 0 Then MinC(5) = C26 Else MinC(5) = 100
    sngMin = 100
    For I = 0 To 5
        If MinC(I) < sngMin Then
            sngMin = MinC(I)
        End If
    Next
    If sngMin <> 100 Then
        MinCab2 = sngMin
    Else
        MinCab2 = 0
    End If
End Function

Public Function MinTap1()
    Dim I As Integer
    Dim sngMin As Single
    Dim MinT(4) As Single
    If T11 > 0 Then MinT(0) = T11 Else MinT(0) = 100
    If T12 > 0 Then MinT(1) = T12 Else MinT(1) = 100
    If T13 > 0 Then MinT(2) = T13 Else MinT(2) = 100
    If T14 > 0 Then MinT(3) = T14 Else MinT(3) = 100
    sngMin = 100
    For I = 0 To 4
        If MinT(I) < sngMin Then
            sngMin = MinT(I)
        End If
    Next
    If sngMin <> 100 Then
        MinTap1 = sngMin
    Else
        MinTap1 = 0
    End If
End Function

Public Function MinTap2()
    Dim I As Integer
    Dim sngMin As Single
    Dim MinT(4) As Single
    If T21 > 0 Then MinT(0) = T21 Else MinT(0) = 100
    If T22 > 0 Then MinT(1) = T22 Else MinT(1) = 100
    If T23 > 0 Then MinT(2) = T23 Else MinT(2) = 100
    If T24 > 0 Then MinT(3) = T24 Else MinT(3) = 100
    sngMin = 100
    For I = 0 To 4
        If MinT(I) < sngMin Then
            sngMin = MinT(I)
        End If
    Next
    If sngMin <> 100 Then
        MinTap2 = sngMin
    Else
        MinTap2 = 0
    End If
End Function

Public Function MinBri1()
    Dim I As Integer
    Dim sngMin As Single
    Dim MinB(3) As Single
    If B11 > 0 Then MinB(0) = B11 Else MinB(0) = 100
    If B12 > 0 Then MinB(1) = B12 Else MinB(1) = 100
    If B13 > 0 Then MinB(2) = B13 Else MinB(2) = 100
    If B14 > 0 Then MinB(3) = B14 Else MinB(3) = 100
    sngMin = 100
    For I = 0 To 3
        If MinB(I) < sngMin Then
            sngMin = MinB(I)
        End If
    Next
    If sngMin <> 100 Then
        MinBri1 = sngMin
    Else
        MinBri1 = 0
    End If
End Function

Public Function MinBri2()
    Dim I As Integer
    Dim sngMin As Single
    Dim MinB(3) As Single
    If B21 > 0 Then MinB(0) = B21 Else MinB(0) = 100
    If B22 > 0 Then MinB(1) = B22 Else MinB(1) = 100
    If B23 > 0 Then MinB(2) = B23 Else MinB(2) = 100
    If B24 > 0 Then MinB(3) = B24 Else MinB(3) = 100
    sngMin = 100
    For I = 0 To 3
        If MinB(I) < sngMin Then
            sngMin = MinB(I)
        End If
    Next
    If sngMin <> 100 Then
        MinBri2 = sngMin
    Else
        MinBri2 = 0
    End If
End Function

Public Function MinPla1()
    Dim I As Integer
    Dim sngMin As Single
    Dim MinP(3) As Single
    If P11 > 0 Then MinP(0) = P11 Else MinP(0) = 100
    If P12 > 0 Then MinP(1) = P12 Else MinP(1) = 100
    If P13 > 0 Then MinP(2) = P13 Else MinP(2) = 100
    If P14 > 0 Then MinP(3) = P14 Else MinP(3) = 100
    sngMin = 100
    For I = 0 To 3
        If MinP(I) < sngMin Then
            sngMin = MinP(I)
        End If
    Next
    If sngMin <> 100 Then
        MinPla1 = sngMin
    Else
        MinPla1 = 0
    End If
End Function

Public Function MinPla2()
    Dim I As Integer
    Dim sngMin As Single
    Dim MinP(3) As Single
    If P21 > 0 Then MinP(0) = P21 Else MinP(0) = 100
    If P22 > 0 Then MinP(1) = P22 Else MinP(1) = 100
    If P23 > 0 Then MinP(2) = P23 Else MinP(2) = 100
    If P24 > 0 Then MinP(3) = P24 Else MinP(3) = 100
    sngMin = 100
    For I = 0 To 3
        If MinP(I) < sngMin Then
            sngMin = MinP(I)
        End If
    Next
    If sngMin <> 100 Then
        MinPla2 = sngMin
    Else
        MinPla2 = 0
    End If
End Function

Public Function GetList(strUsu As String, strMod As String, strID As String)
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String;"
    strSQL = strSQL & "SELECT NroActa FROM MedEsp "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListFE" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListFE")
        Else
            Set qdfDummy = .CreateQueryDef("GetListFE", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    qdfDummy.Parameters("ID") = strID
    Set rst = qdfDummy.OpenRecordset()
    Set GetList = rst
End Function

Public Function GetListEqu() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT EqMedModr FROM MedEsp"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListMed" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListMed")
        Else
            Set qdfDummy = .CreateQueryDef("GetListMed", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListEqu = rst
End Function

Public Function GetListNoM() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT EqMedNro FROM MedEsp"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListNoM" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListNoM")
        Else
            Set qdfDummy = .CreateQueryDef("GetListNoM", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListNoM = rst
End Function

Public Function GetListEsq() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Esquema FROM MedEsp"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListEsq" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListEsq")
        Else
            Set qdfDummy = .CreateQueryDef("GetListEsq", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListEsq = rst
End Function


Private Function Epr()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProE(21) As Single
    ProE(0) = E11
    ProE(1) = E12
    ProE(2) = E13
    ProE(3) = E14
    ProE(4) = E21
    ProE(5) = E22
    ProE(6) = E23
    ProE(7) = E24
    ProE(8) = E31
    ProE(9) = E32
    ProE(10) = E33
    ProE(11) = E34
    ProE(12) = E41
    ProE(13) = E42
    ProE(14) = E43
    ProE(15) = E44
    ProE(16) = E19
    ProE(17) = E110
    ProE(18) = E111
    ProE(19) = E29
    ProE(20) = E210
    ProE(21) = E211
    J = 0
    For I = 0 To 15
        If ProE(I) <> 0 Then
            sngPro = sngPro + ProE(I)
            J = J + 1
        End If
    Next
    If sngPro <> 0 And J <> 0 Then
        sngPro = sngPro / J
    Else
        sngPro = 0
    End If
    Epr = sngPro
End Function

Private Function Cpr1()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProC(5) As Single
    ProC(0) = C11
    ProC(1) = C12
    ProC(2) = C13
    ProC(3) = C14
    ProC(4) = C15
    ProC(5) = C16
    J = 0
    For I = 0 To 5
        If ProC(I) <> 0 Then
            sngPro = sngPro + ProC(I)
            J = J + 1
        End If
    Next
    If sngPro <> 0 And J <> 0 Then
        sngPro = sngPro / J
    Else
        sngPro = 0
    End If
    Cpr1 = sngPro
End Function

Private Function Cpr2()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProC(5) As Single
    ProC(0) = C21
    ProC(1) = C22
    ProC(2) = C23
    ProC(3) = C24
    ProC(4) = C25
    ProC(5) = C26
    J = 0
    For I = 0 To 5
        If ProC(I) <> 0 Then
            sngPro = sngPro + ProC(I)
            J = J + 1
        End If
    Next
    If sngPro <> 0 And J <> 0 Then
        sngPro = sngPro / J
    Else
        sngPro = 0
    End If
    Cpr2 = sngPro
End Function

Private Function Tpr1()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProT(8) As Single
    ProT(0) = T11
    ProT(1) = T12
    ProT(2) = T13
    ProT(3) = T14
    ProT(4) = T21
    ProT(5) = T22
    ProT(6) = T23
    ProT(7) = T24
    J = 0
    For I = 0 To 8
        If ProT(I) <> 0 Then
            sngPro = sngPro + ProT(I)
            J = J + 1
        End If
    Next
    If sngPro <> 0 And J <> 0 Then
        sngPro = sngPro / J
    Else
        sngPro = 0
    End If
    Tpr1 = sngPro
End Function

Private Function Tpr2()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProT(3) As Single
    ProT(0) = T21
    ProT(1) = T22
    ProT(2) = T23
    ProT(3) = T24
    J = 0
    For I = 0 To 3
        If ProT(I) <> 0 Then
            sngPro = sngPro + ProT(I)
            J = J + 1
        End If
    Next
    If sngPro <> 0 And J <> 0 Then
        sngPro = sngPro / J
    Else
        sngPro = 0
    End If
    Tpr2 = sngPro
End Function

Private Function Bpr1()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProB(3) As Single
    ProB(0) = B11
    ProB(1) = B12
    ProB(2) = B13
    ProB(3) = B14
    J = 0
    For I = 0 To 3
        If ProB(I) <> 0 Then
            sngPro = sngPro + ProB(I)
            J = J + 1
        End If
    Next
    If sngPro <> 0 And J <> 0 Then
        sngPro = sngPro / J
    Else
        sngPro = 0
    End If
    Bpr1 = sngPro
End Function

Private Function Bpr2()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProB(3) As Single
    ProB(0) = B21
    ProB(1) = B22
    ProB(2) = B23
    ProB(3) = B24
    J = 0
    For I = 0 To 3
        If ProB(I) <> 0 Then
            sngPro = sngPro + ProB(I)
            J = J + 1
        End If
    Next
    If sngPro <> 0 And J <> 0 Then
        sngPro = sngPro / J
    Else
        sngPro = 0
    End If
    Bpr2 = sngPro
End Function

Private Function Ppr1()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProP(3) As Single
    ProP(0) = P11
    ProP(1) = P12
    ProP(2) = P13
    ProP(3) = P14
    J = 0
    For I = 0 To 3
        If ProP(I) <> 0 Then
            sngPro = sngPro + ProP(I)
            J = J + 1
        End If
    Next
    If sngPro <> 0 And J <> 0 Then
        sngPro = sngPro / J
    Else
        sngPro = 0
    End If
    Ppr1 = sngPro
End Function

Private Function Ppr2()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProP(3) As Single
    ProP(0) = P21
    ProP(1) = P22
    ProP(2) = P23
    ProP(3) = P24
    J = 0
    For I = 0 To 3
        If ProP(I) <> 0 Then
            sngPro = sngPro + ProP(I)
            J = J + 1
        End If
    Next
    If sngPro <> 0 And J <> 0 Then
        sngPro = sngPro / J
    Else
        sngPro = 0
    End If
    Ppr2 = sngPro
End Function

Public Function PrintRep(strAct As String, strConfig As String, strCod As String) As DAO.Recordset
    Dim strSQL As String
    Dim strTipCab As String
    Dim strErr As String
    Dim rst1 As DAO.Recordset
    Dim rst2 As DAO.Recordset
    Set rst2 = db.OpenRecordset("MedEspImp")
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strErr = ""
    If strCod = "ASME VIII-DIV.1" Then
        Select Case strConfig
            Case 1
                strTipCab = "SIN CABEZALES"
                strSQL = "PARAMETERS [ACT] String;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente "
                strSQL = strSQL & "WHERE MedEsp.NroActa=[ACT] "
                strSQL = strSQL & "AND Modelos.Usuario=MedEsp.Usuario AND Modelos.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Envolvente.Usuario=MedEsp.Usuario AND Envolvente.Modelo=MedEsp.Modelo"
                                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepME1" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepME1")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepME1", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 12
                strTipCab = "TORISFERICOS"
                strSQL = "PARAMETERS [ACT] String;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Torisferico.EspCalTor "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Torisferico "
                strSQL = strSQL & "WHERE MedEsp.NroActa=[ACT] "
                strSQL = strSQL & "AND Modelos.Usuario=MedEsp.Usuario AND Modelos.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Envolvente.Usuario=MedEsp.Usuario AND Envolvente.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Torisferico.Usuario=MedEsp.Usuario AND Torisferico.Modelo=MedEsp.Modelo"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepME12" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepME12")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepME12", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 124
                strTipCab = "TORISFERICOS"
                strSQL = "PARAMETERS [ACT] String;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Torisferico.EspCalTor "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Torisferico "
                strSQL = strSQL & "WHERE MedEsp.NroActa=[ACT] "
                strSQL = strSQL & "AND Modelos.Usuario=MedEsp.Usuario AND Modelos.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Envolvente.Usuario=MedEsp.Usuario AND Envolvente.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Torisferico.Usuario=MedEsp.Usuario AND Torisferico.Modelo=MedEsp.Modelo"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepME12" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepME12")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepME12", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 13
                strTipCab = "SEMIELIPTICOS"
                strSQL = "PARAMETERS [ACT] String;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Eliptico.EspCalElp "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Eliptico "
                strSQL = strSQL & "WHERE MedEsp.NroActa=[ACT] "
                strSQL = strSQL & "AND Modelos.Usuario=MedEsp.Usuario AND Modelos.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Envolvente.Usuario=MedEsp.Usuario AND Envolvente.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Eliptico.Usuario=MedEsp.Usuario AND Eliptico.Modelo=MedEsp.Modelo"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepME13" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepME13")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepME13", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 134
                strTipCab = "SEMIELIPTICOS/CONOS"
                strSQL = "PARAMETERS [ACT] String;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Eliptico.EspCalElp "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Eliptico "
                strSQL = strSQL & "WHERE MedEsp.NroActa=[ACT] "
                strSQL = strSQL & "AND Modelos.Usuario=MedEsp.Usuario AND Modelos.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Envolvente.Usuario=MedEsp.Usuario AND Envolvente.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Eliptico.Usuario=MedEsp.Usuario AND Eliptico.Modelo=MedEsp.Modelo"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepME13" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepME13")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepME13", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 1367
                strTipCab = "SEMIELIPTICO/PLANO"
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[Fec] Date;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Eliptico.EspCalElp,"
                strSQL = strSQL & "Tapas.EspCalTap "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Eliptico,Tapas "
                strSQL = strSQL & "WHERE MedEsp.Usuario=[Usu] "
                strSQL = strSQL & "AND MedEsp.Modelo=[Mod] AND MedEsp.IDInterno=[ID] "
                strSQL = strSQL & "AND MedEsp.FechaMed=[Fec] AND Modelos.Usuario=[Usu] "
                strSQL = strSQL & "AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Eliptico.Usuario=[Usu] AND Eliptico.Modelo=[Mod] "
                strSQL = strSQL & "AND Tapas.Usuario=[Usu] AND Tapas.Modelo=[Mod]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepME1367" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepME1367")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepME1367", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 14
                strTipCab = "TORICONICOS"
                strSQL = "PARAMETERS [ACT] String;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Conos.EspCalCon "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Conos "
                strSQL = strSQL & "WHERE MedEsp.NroActa=[ACT] "
                strSQL = strSQL & "AND Modelos.Usuario=MedEsp.Usuario AND Modelos.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Envolvente.Usuario=MedEsp.Usuario AND Envolvente.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Conos.Usuario=MedEsp.Usuario AND Conos.Modelo=MedEsp.Modelo"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepME14" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepME14")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepME14", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 15
                strTipCab = "SEMIESFERICOS"
                strSQL = "PARAMETERS [ACT] String;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Esferico.EspCalEsf "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Esferico "
                strSQL = strSQL & "WHERE MedEsp.NroActa=[ACT] "
                strSQL = strSQL & "AND Modelos.Usuario=MedEsp.Usuario AND Modelos.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Envolvente.Usuario=MedEsp.Usuario AND Envolvente.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Esferico.Usuario=MedEsp.Usuario AND Esferico.Modelo=MedEsp.Modelo"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepME15" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepME15")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepME15", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 16
                strTipCab = "PLANOS"
                strSQL = "PARAMETERS [ACT] String;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Tapas.EspCalTap "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Tapas "
                strSQL = strSQL & "WHERE MedEsp.NroActa=[ACT] "
                strSQL = strSQL & "AND Modelos.Usuario=MedEsp.Usuario AND Modelos.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Envolvente.Usuario=MedEsp.Usuario AND Envolvente.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Tapas.Usuario=MedEsp.Usuario AND Tapas.Modelo=MedEsp.Modelo"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepME16" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepME16")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepME16", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 18 ' Placa y Tubos
                strTipCab = "PLACA Y TUBOS"
                strSQL = "PARAMETERS [ACT] String;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Placas.EspCalPla "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Placas "
                strSQL = strSQL & "WHERE MedEsp.NroActa=[ACT] "
                strSQL = strSQL & "AND Modelos.Usuario=MedEsp.Usuario AND Modelos.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Envolvente.Usuario=MedEsp.Usuario AND Envolvente.Modelo=MedEsp.Modelo "
                strSQL = strSQL & "AND Placas.Usuario=MedEsp.Usuario AND Placas.Modelo=MedEsp.Modelo"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepME18" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepME18")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepME18", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case Else
                strErr = "Error"
        End Select
    ElseIf strCod = "IRAM 2526/97" Then
        strTipCab = "SEMIESFERICOS FORJADOS"
        strSQL = "PARAMETERS [ACT] String;"
        strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
        strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
        strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
        strSQL = strSQL & "Envolvente.LongEnvol "
        strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente "
        strSQL = strSQL & "WHERE MedEsp.NroActa=[ACT] "
        strSQL = strSQL & "AND Modelos.Usuario=MedEsp.Usuario AND Modelos.Modelo=MedEsp.Modelo "
        strSQL = strSQL & "AND Envolvente.Usuario=MedEsp.Usuario AND Envolvente.Modelo=MedEsp.Modelo"
        With db
            For Each qdfDummy In .QueryDefs
                If qdfDummy.Name = "PrintRepMEIRAM" Then
                    blnQdExst = True
                End If
            Next
            If blnQdExst = True Then
                Set qdfDummy = .QueryDefs("PrintRepMEIRAM")
            Else
                Set qdfDummy = .CreateQueryDef("PrintRepMEIRAM", strSQL)
            End If
        End With
        qdfDummy.Parameters("Act") = strAct
        Set rst1 = qdfDummy.OpenRecordset()
        Debug.Print rst1.RecordCount
    End If
    If strErr <> "Error" Then
        With rst2
            .AddNew
            !Usuario = rst1!Usuario
            !Modelo = rst1!Modelo
            !IDInterno = rst1!IDInterno
            !NroActa = rst1!NroActa
            !Fecha = rst1!Fecha
            !CapacNom = rst1!CapacNom
            !Fabricante = rst1!Fabricante
            !DiamEnvol = rst1!DiamEnvol
            !LongEnvol = rst1!LongEnvol
            !Dispos = rst1!Dispos
            !Esquema = rst1!Esquema
            !EqMedModr = rst1!EqMedModr
            !EqMedNro = rst1!EqMedNro
            !ProxME = rst1!ProxME
            !E11 = rst1!E11
            !E12 = rst1!E12
            !E13 = rst1!E13
            !E14 = rst1!E14
            !E21 = rst1!E21
            !E22 = rst1!E22
            !E23 = rst1!E23
            !E24 = rst1!E24
            !E31 = rst1!E31
            !E32 = rst1!E32
            !E33 = rst1!E33
            !E34 = rst1!E34
            !E41 = rst1!E41
            !E42 = rst1!E42
            !E43 = rst1!E43
            !E44 = rst1!E44
            !E19 = rst1!E19
            !E110 = rst1!E110
            !E111 = rst1!E111
            !E29 = rst1!E29
            !E210 = rst1!E210
            !E211 = rst1!E211
            !ProE = rst1!ProE
            !MinE = rst1!MinE
            !EspCalEnv = rst1!EspCalEnv
            !RemEnv = rst1!MinE - rst1!EspCalEnv
            If strCod = "ASME VIII-DIV.1" Then
                Select Case strConfig
                    Case 12
                        !C11 = rst1!C11
                        !C12 = rst1!C12
                        !C13 = rst1!C13
                        !C14 = rst1!C14
                        !C15 = rst1!C15
                        !C16 = rst1!C16
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !C25 = rst1!C25
                        !C26 = rst1!C26
                        !ProC1 = rst1!ProC1
                        !ProC2 = rst1!ProC2
                        !EspCalc = rst1!EspCalTor
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !MinC = rst1!MinC1
                            !RemC = rst1!MinC1 - rst1!EspCalTor
                        Else
                            !MinC = rst1!MinC2
                            !RemC = rst1!MinC2 - rst1!EspCalTor
                        End If
                    Case 124
                        !C11 = rst1!C11
                        !C12 = rst1!C12
                        !C13 = rst1!C13
                        !C14 = rst1!C14
                        !C15 = rst1!C15
                        !C16 = rst1!C16
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !C25 = rst1!C25
                        !C26 = rst1!C26
                        !ProC1 = rst1!ProC1
                        !ProC2 = rst1!ProC2
                        !EspCalc = rst1!EspCalTor
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !MinC = rst1!MinC1
                            !RemC = rst1!MinC1 - rst1!EspCalTor
                        Else
                            !MinC = rst1!MinC2
                            !RemC = rst1!MinC2 - rst1!EspCalTor
                        End If
                    Case 13
                        !C11 = rst1!C11
                        !C12 = rst1!C12
                        !C13 = rst1!C13
                        !C14 = rst1!C14
                        !C15 = rst1!C15
                        !C16 = rst1!C16
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !C25 = rst1!C25
                        !C26 = rst1!C26
                        !ProC1 = rst1!ProC1
                        !ProC2 = rst1!ProC2
                        !EspCalc = rst1!EspCalElp
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !MinC = rst1!MinC1
                            !RemC = rst1!MinC1 - rst1!EspCalElp
                        Else
                            !MinC = rst1!MinC2
                            !RemC = rst1!MinC2 - rst1!EspCalElp
                        End If
                    Case 134
                        !C11 = rst1!C11
                        !C12 = rst1!C12
                        !C13 = rst1!C13
                        !C14 = rst1!C14
                        !C15 = rst1!C15
                        !C16 = rst1!C16
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !C25 = rst1!C25
                        !C26 = rst1!C26
                        !ProC1 = rst1!ProC1
                        !ProC2 = rst1!ProC2
                        !EspCalc = rst1!EspCalElp
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !MinC = rst1!MinC1
                            !RemC = rst1!MinC1 - rst1!EspCalElp
                        Else
                            !MinC = rst1!MinC2
                            !RemC = rst1!MinC2 - rst1!EspCalElp
                        End If
                    Case 1367
                        !EspCalC1 = rst1!EspCalTap
                        !EspCalC2 = rst1!EspCalElp
                        !RemC1 = rst1!MinT1 - rst1!EspCalTap
                        !RemC2 = rst1!MinC2 - rst1!EspCalElp
                        !T11 = rst1!T11
                        !T12 = rst1!T12
                        !T13 = rst1!T13
                        !T14 = rst1!T14
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !ProC1 = rst1!ProT1
                        !MinC1 = rst1!MinT1
                        !ProC2 = rst1!ProC2
                        !MinC2 = rst1!MinC2
                    Case 14
                        !C11 = rst1!C11
                        !C12 = rst1!C12
                        !C13 = rst1!C13
                        !C14 = rst1!C14
                        !C15 = rst1!C15
                        !C16 = rst1!C16
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !C25 = rst1!C25
                        !C26 = rst1!C26
                        !ProC1 = rst1!ProC1
                        !ProC2 = rst1!ProC2
                        !EspCalc = rst1!EspCalCon
                        If rst1!MinC1 <= rst1!MinC2 And rst1!MinC1 <> 0 Then
                            !MinC = rst1!MinC1
                            !RemC = rst1!MinC1 - rst1!EspCalCon
                        ElseIf rst1!MinC2 <= rst1!MinC1 And rst1!MinC2 <> 0 Then
                            !MinC = rst1!MinC2
                            !RemC = rst1!MinC2 - rst1!EspCalCon
                        ElseIf rst1!MinC2 = 0 And rst1!MinC1 <> 0 Then
                            !MinC = rst1!MinC1
                            !RemC = rst1!MinC1 - rst1!EspCalCon
                        ElseIf rst1!MinC1 = 0 And rst1!MinC2 <> 0 Then
                            !MinC = rst1!MinC2
                            !RemC = rst1!MinC2 - rst1!EspCalCon
                        End If
                    Case 15
                        !C11 = rst1!C11
                        !C12 = rst1!C12
                        !C13 = rst1!C13
                        !C14 = rst1!C14
                        !C15 = rst1!C15
                        !C16 = rst1!C16
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !C25 = rst1!C25
                        !C26 = rst1!C26
                        !ProC1 = rst1!ProC1
                        !ProC2 = rst1!ProC2
                        !EspCalc = rst1!EspCalEsf
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !MinC = rst1!MinC1
                            !RemC = rst1!MinC1 - rst1!EspCalEsf
                        Else
                            !MinC = rst1!MinC2
                            !RemC = rst1!MinC2 - rst1!EspCalEsf
                        End If
                    Case 16
                        !T11 = rst1!T11
                        !T12 = rst1!T12
                        !T13 = rst1!T13
                        !T14 = rst1!T14
                        !T15 = rst1!T15
                        !T16 = rst1!T16
                        !T21 = rst1!T21
                        !T22 = rst1!T22
                        !T23 = rst1!T23
                        !T24 = rst1!T24
                        !T25 = rst1!T25
                        !T26 = rst1!T26
                        !ProT1 = rst1!ProT1
                        !ProT2 = rst1!ProT2
                        !EspCalc = rst1!EspCalTap
                        If rst1!MinT1 <= rst1!MinT2 And rst1!MinT1 <> 0 Then
                            !MinT = rst1!MinT1
                            !RemT = rst1!MinT1 - rst1!EspCalTap
                        ElseIf rst1!MinT2 <= rst1!MinT1 And rst1!MinT2 <> 0 Then
                            !MinT = rst1!MinT2
                            !RemT = rst1!MinT2 - rst1!EspCalTap
                        ElseIf rst1!MinT2 = 0 And rst1!MinT1 <> 0 Then
                            !MinT = rst1!MinT1
                            !RemT = rst1!MinT1 - rst1!EspCalTap
                        ElseIf rst1!MinT1 = 0 And rst1!MinT2 <> 0 Then
                            !MinT = rst1!MinT2
                            !RemT = rst1!MinT2 - rst1!EspCalTap
                        End If
                    Case 18
                        !C11 = rst1!C11
                        !C12 = rst1!C12
                        !C13 = rst1!C13
                        !C14 = rst1!C14
                        !C15 = rst1!C15
                        !C16 = rst1!C16
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !C25 = rst1!C25
                        !C26 = rst1!C26
                        !ProC1 = rst1!ProP1
                        !ProC2 = rst1!ProP2
                        !EspCalc = rst1!EspCalPla
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !MinC = rst1!MinC1
                            !RemC = rst1!MinC1 - rst1!EspCalPla
                        Else
                            !MinC = rst1!MinC2
                            !RemC = rst1!MinC2 - rst1!EspCalPla
                        End If
                    Case 1

                End Select
            ElseIf strCod = "IRAM 2526/97" Then
                !C11 = rst1!C11
                !C12 = rst1!C12
                !C13 = rst1!C13
                !C14 = rst1!C14
                !C15 = rst1!C15
                !C16 = rst1!C16
                !C21 = rst1!C21
                !C22 = rst1!C22
                !C23 = rst1!C23
                !C24 = rst1!C24
                !C25 = rst1!C25
                !C26 = rst1!C26
                !ProC1 = rst1!ProC1
                !ProC2 = rst1!ProC2
                !EspCalc = rst1!EspCalEnv
                If rst1!MinC1 <= rst1!MinC2 Then
                    !MinC = rst1!MinC1
                    !RemC = rst1!MinC1 - rst1!EspCalEnv
                Else
                    !MinC = rst1!MinC2
                    !RemC = rst1!MinC2 - rst1!EspCalEnv
                End If
            End If
            .Update
        End With
        Set PrintRep = rst2
    End If
    rst1.Close
    Set rst1 = Nothing
    rst2.Close
    Set rst2 = Nothing
End Function

Public Sub CleanFile()
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Set rst = db.OpenRecordset("MedEspImp")
    With rst
        If Not .EOF And Not .BOF Then
            Do Until .EOF
                .Delete
                .MoveNext
            Loop
        End If
    End With
End Sub

Public Function GetNext() As String
    Dim lngLast As Long
    Dim lngLong As Long
    Dim strVal As String
    Dim tblCred As Recordset
    Set tblCred = db.OpenRecordset("MedEsp", dbOpenTable)
    With tblCred
        .Index = "PrimaryKey"
        If Not .EOF Then
            .MoveLast
            lngLast = CLng(Mid(!NroActa, 1, 4))
            lngLast = lngLast + 1
            
        Else
            lngLast = 1
        End If
    End With
    strVal = CStr(lngLast)
    lngLong = Len(strVal)
    Select Case lngLong
        Case 1
            GetNext = "000" & strVal
        Case 2
            GetNext = "00" & strVal
        Case 3
            GetNext = "0" & strVal
        Case 4
            GetNext = strVal
        Case Else
            MsgBox "Error de Programa", vbExclamation + vbOKOnly, "Función Numerar"
    End Select
End Function

