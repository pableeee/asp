VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsMedDur"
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
Private strMeq As String
Private strNoE As String
Private sngE11 As Single
Private sngE12 As Single
Private sngE13 As Single
Private sngE14 As Single
Private sngE21 As Single
Private sngE22 As Single
Private sngE23 As Single
Private sngE24 As Single
Private sngC11 As Single
Private sngC12 As Single
Private sngC13 As Single
Private sngC14 As Single
Private sngC21 As Single
Private sngC22 As Single
Private sngC23 As Single
Private sngC24 As Single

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
    strNoE = strValue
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
    strSQL = "SELECT * FROM MedDurImp"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListMDP" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListMDP")
        Else
            Set qdfDummy = .CreateQueryDef("GetListMDP", strSQL)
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
    strSQL = strSQL & "SELECT * FROM MedDur "
    strSQL = strSQL & "WHERE NroActa=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataMD" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataMD")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataMD", strSQL)
        End If
    End With
    qdfDummy.Parameters("NRO") = strNro
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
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
        !Esquema = Esquema
        !EqMedModr = EqMedModr
        !EqMedNro = EqMedNro
        strDia = CStr(Day(Fecha))
        strMes = CStr(Month(Fecha))
        strAño = CStr(Year(Fecha) + 1)
        !E11 = E11
        !E12 = E12
        !E13 = E13
        !E14 = E14
        !E21 = E21
        !E22 = E22
        !E23 = E23
        !E24 = E24
        !C11 = C11
        !C12 = C12
        !C13 = C13
        !C14 = C14
        !C21 = C21
        !C22 = C22
        !C23 = C23
        !C24 = C24
        !ProE = Epr
        !ProC = Cpr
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

Public Function GetList(strUsu As String, strMod As String, strID As String)
    Dim strSQL As String
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    Dim rst As DAO.Recordset
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String;"
    strSQL = strSQL & "SELECT NroActa FROM MedDur "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListFD" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListFD")
        Else
            Set qdfDummy = .CreateQueryDef("GetListFD", strSQL)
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
    strSQL = "SELECT DISTINCT EqMedModr FROM MedDur"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListMD" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListMD")
        Else
            Set qdfDummy = .CreateQueryDef("GetListMD", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListEqu = rst
End Function

Public Function GetListNo() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT EqMedNro FROM MedDur"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListNoD" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListNoD")
        Else
            Set qdfDummy = .CreateQueryDef("GetListNoD", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListNo = rst
End Function

Public Function GetListEsq() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Esquema FROM MedDur"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListEsqD" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListEsqD")
        Else
            Set qdfDummy = .CreateQueryDef("GetListEsqD", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListEsq = rst
End Function


Private Function Epr()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProE(7) As Single
    ProE(0) = E11
    ProE(1) = E12
    ProE(2) = E13
    ProE(3) = E14
    ProE(4) = E21
    ProE(5) = E22
    ProE(6) = E23
    ProE(7) = E24
    J = 0
    For I = 0 To 7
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

Private Function Cpr()
    Dim I As Integer
    Dim J As Integer
    Dim sngPro As Single
    Dim ProC(7) As Single
    ProC(0) = C11
    ProC(1) = C12
    ProC(2) = C13
    ProC(3) = C14
    ProC(4) = C21
    ProC(5) = C22
    ProC(6) = C23
    ProC(7) = C24
    J = 0
    For I = 0 To 7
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
    Cpr = sngPro
End Function

Public Function PrintRep(strAct As String, strConfig As String) As DAO.Recordset
    Dim strSQL As String
    Dim strTipCab As String
    Dim strErr As String
    Dim rst1 As DAO.Recordset
    Dim rst2 As DAO.Recordset
    Set rst2 = db.OpenRecordset("MedDurImp")
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strErr = ""
    Select Case strConfig
        Case 12
            strTipCab = "TORISFERICOS"
            strSQL = "PARAMETERS [ACT] String;"
            strSQL = strSQL & "SELECT MedDur.*,Modelos.Fabricante,"
            strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
            strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
            strSQL = strSQL & "Envolvente.LongEnvol,Torisferico.EspCalTor "
            strSQL = strSQL & "FROM MedDur,Modelos,Envolvente,Torisferico "
            strSQL = strSQL & "WHERE MedDur.NroActa=[ACT] "
            strSQL = strSQL & "AND Modelos.Usuario=MedDur.Usuario AND Modelos.Modelo=MedDur.Modelo "
            strSQL = strSQL & "AND Envolvente.Usuario=MedDur.Usuario AND Envolvente.Modelo=MedDur.Modelo "
            strSQL = strSQL & "AND Torisferico.Usuario=MedDur.Usuario AND Torisferico.Modelo=MedDur.Modelo"
            With db
                For Each qdfDummy In .QueryDefs
                    If qdfDummy.Name = "PrintRepMD12" Then
                        blnQdExst = True
                    End If
                Next
                If blnQdExst = True Then
                    Set qdfDummy = .QueryDefs("PrintRepMD12")
                Else
                    Set qdfDummy = .CreateQueryDef("PrintRepMD12", strSQL)
                End If
            End With
            qdfDummy.Parameters("Act") = strAct
            Set rst1 = qdfDummy.OpenRecordset()
            Debug.Print rst1.RecordCount
        Case 13
            strTipCab = "SEMIELIPTICOS"
            strSQL = "PARAMETERS [ACT] String;"
            strSQL = strSQL & "SELECT MedDur.*,Modelos.Fabricante,"
            strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
            strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
            strSQL = strSQL & "Envolvente.LongEnvol,Eliptico.EspCalElp "
            strSQL = strSQL & "FROM MedDur,Modelos,Envolvente,Eliptico "
            strSQL = strSQL & "WHERE MedDur.NroActa=[ACT] "
            strSQL = strSQL & "AND Modelos.Usuario=MedDur.Usuario AND Modelos.Modelo=MedDur.Modelo "
            strSQL = strSQL & "AND Envolvente.Usuario=MedDur.Usuario AND Envolvente.Modelo=MedDur.Modelo "
            strSQL = strSQL & "AND Eliptico.Usuario=MedDur.Usuario AND Eliptico.Modelo=MedDur.Modelo"
            With db
                For Each qdfDummy In .QueryDefs
                    If qdfDummy.Name = "PrintRepMD13" Then
                        blnQdExst = True
                    End If
                Next
                If blnQdExst = True Then
                    Set qdfDummy = .QueryDefs("PrintRepMD13")
                Else
                    Set qdfDummy = .CreateQueryDef("PrintRepMD13", strSQL)
                End If
            End With
            qdfDummy.Parameters("Act") = strAct
            Set rst1 = qdfDummy.OpenRecordset()
            Debug.Print rst1.RecordCount
        Case 14
            strTipCab = "TORICONICOS"
            strSQL = "PARAMETERS [ACT] String;"
            strSQL = strSQL & "SELECT MedDur.*,Modelos.Fabricante,"
            strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
            strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
            strSQL = strSQL & "Envolvente.LongEnvol,Conos.EspCalCon "
            strSQL = strSQL & "FROM MedDur,Modelos,Envolvente,Conos "
            strSQL = strSQL & "WHERE MedDur.NroActa=[ACT] "
            strSQL = strSQL & "AND Modelos.Usuario=MedDur.Usuario AND Modelos.Modelo=MedDur.Modelo "
            strSQL = strSQL & "AND Envolvente.Usuario=MedDur.Usuario AND Envolvente.Modelo=MedDur.Modelo "
            strSQL = strSQL & "AND Conos.Usuario=MedDur.Usuario AND Conos.Modelo=MedDur.Modelo"
            With db
                For Each qdfDummy In .QueryDefs
                    If qdfDummy.Name = "PrintRepMD14" Then
                        blnQdExst = True
                    End If
                Next
                If blnQdExst = True Then
                    Set qdfDummy = .QueryDefs("PrintRepMD14")
                Else
                    Set qdfDummy = .CreateQueryDef("PrintRepMD14", strSQL)
                End If
            End With
            qdfDummy.Parameters("Act") = strAct
            Set rst1 = qdfDummy.OpenRecordset()
            Debug.Print rst1.RecordCount
        Case 15
            strTipCab = "SEMIESFERICOS"
            strSQL = "PARAMETERS [ACT] String;"
            strSQL = strSQL & "SELECT MedDur.*,Modelos.Fabricante,"
            strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
            strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
            strSQL = strSQL & "Envolvente.LongEnvol,Esferico.EspCalEsf "
            strSQL = strSQL & "FROM MedDur,Modelos,Envolvente,Esferico "
            strSQL = strSQL & "WHERE MedDur.NroActa=[ACT] "
            strSQL = strSQL & "AND Modelos.Usuario=MedDur.Usuario AND Modelos.Modelo=MedDur.Modelo "
            strSQL = strSQL & "AND Envolvente.Usuario=MedDur.Usuario AND Envolvente.Modelo=MedDur.Modelo "
            strSQL = strSQL & "AND Esferico.Usuario=MedDur.Usuario AND Esferico.Modelo=MedDur.Modelo"
            With db
                For Each qdfDummy In .QueryDefs
                    If qdfDummy.Name = "PrintRepMD15" Then
                        blnQdExst = True
                    End If
                Next
                If blnQdExst = True Then
                    Set qdfDummy = .QueryDefs("PrintRepMD15")
                Else
                    Set qdfDummy = .CreateQueryDef("PrintRepMD15", strSQL)
                End If
            End With
            qdfDummy.Parameters("Act") = strAct
            Set rst1 = qdfDummy.OpenRecordset()
            Debug.Print rst1.RecordCount
            qdfDummy.Parameters("Act") = strAct
            Set rst1 = qdfDummy.OpenRecordset()
            Debug.Print rst1.RecordCount
        Case Else
            strErr = "Error"
    End Select
    If strErr <> "Error" Then
        With rst2
            .AddNew
            !Usuario = rst1!Usuario
            !Modelo = rst1!Modelo
            !IDInterno = rst1!IDInterno
            !NroActa = rst1!NroActa
            !Fecha = rst1!Fecha
            !Esquema = rst1!Esquema
            !EqMedModr = rst1!EqMedModr
            !EqMedNro = rst1!EqMedNro
            !E11 = rst1!E11
            !E12 = rst1!E12
            !E13 = rst1!E13
            !E14 = rst1!E14
            !ProE = rst1!ProE
            Select Case strConfig
                Case 12
                    !C11 = rst1!C11
                    !C12 = rst1!C12
                    !C13 = rst1!C13
                    !C21 = rst1!C21
                    !C22 = rst1!C22
                    !C23 = rst1!C23
                    !ProC = rst1!ProC
                Case 13
                    !C11 = rst1!C11
                    !C12 = rst1!C12
                    !C13 = rst1!C13
                    !C21 = rst1!C21
                    !C22 = rst1!C22
                    !C23 = rst1!C23
                    !ProC = rst1!ProC
                Case 14
                    !C11 = rst1!C11
                    !C12 = rst1!C12
                    !C13 = rst1!C13
                    !C21 = rst1!C21
                    !C22 = rst1!C22
                    !C23 = rst1!C23
                    !ProC = rst1!ProC
                Case 15
                    !C11 = rst1!C11
                    !C12 = rst1!C12
                    !C13 = rst1!C13
                    !C21 = rst1!C21
                    !C22 = rst1!C22
                    !C23 = rst1!C23
                    !ProC = rst1!ProC
            End Select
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
    Set rst = db.OpenRecordset("MedDurImp")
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
    Set tblCred = db.OpenRecordset("MedDur", dbOpenTable)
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
