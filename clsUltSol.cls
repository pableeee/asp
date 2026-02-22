VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsUltSol"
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
Private sngPres As Single
Private strDur As String
Private strRan As String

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

Public Property Get Presion() As Single
    Presion = sngPres
End Property

Public Property Let Presion(ByVal sngValue As Single)
    sngPres = sngValue
End Property

Public Property Get Duracion() As String
    Duracion = strDur
End Property

Public Property Let Duracion(ByVal strValue As String)
    strDur = strValue
End Property

Public Property Get Rango() As String
    Rango = strRan
End Property

Public Property Let Rango(ByVal strValue As String)
    strRan = strValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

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
    strSQL = strSQL & "SELECT * FROM PruebaN "
    strSQL = strSQL & "WHERE NroActa=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataPN" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataPN")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataPN", strSQL)
        End If
    End With
    qdfDummy.Parameters("Nro") = strNro
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Function GetDataRep(strUsu As String, strMod As String, strID As String, dteFec As Date) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
'    Select Case strConfig
'        Case 12
            strSQL = "PARAMETERS [Usu] String, [Mod] String,[ID] String,[Fec] Date;"
            strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
            strSQL = strSQL & "Modelos.CapacNom,Modelos.Config,Envolvente.DiamEnvol,Envolvente.LongEnvol "
            strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente "
            strSQL = strSQL & "WHERE MedEsp.Usuario=[Usu] AND MedEsp.Modelo=[Mod] AND MedEsp.IDInterno=[ID] AND MedEsp.FechaMed=[Fec]"
            strSQL = strSQL & "AND Modelos.Usuario=[USU] AND Modelos.Modelo=[MOD] "
            strSQL = strSQL & "AND Envolvente.Usuario=[USU] AND Envolvente.Modelo=[MOD]"
            With db
                For Each qdfDummy In .QueryDefs
                    If qdfDummy.Name = "GetDataREP" Then
                        blnQdExst = True
                    End If
                Next
                If blnQdExst = True Then
                    Set qdfDummy = .QueryDefs("GetDataREP")
                Else
                    Set qdfDummy = .CreateQueryDef("GetDataREP", strSQL)
                End If
            End With
            qdfDummy.Parameters("Usu") = strUsu
            qdfDummy.Parameters("Mod") = strMod
            qdfDummy.Parameters("ID") = strID
            qdfDummy.Parameters("Fec") = dteFec
    Set rst = qdfDummy.OpenRecordset()
    Set GetDataRep = rst
End Function

Public Sub Save(strNro As String)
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
        !Presion = Presion
        !Duracion = Duracion
        !Rango = Rango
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
    strSQL = "PARAMETERS [USU] String,[MOD] String,[ID] String;"
    strSQL = strSQL & "SELECT NroActa FROM PruebaN "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListPN" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListPN")
        Else
            Set qdfDummy = .CreateQueryDef("GetListPN", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    qdfDummy.Parameters("ID") = strID
    Set rst = qdfDummy.OpenRecordset()
    Set GetList = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetListDur() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Duracion FROM PruebaN"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListDur" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListDur")
        Else
            Set qdfDummy = .CreateQueryDef("GetListDur", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListDur = rst
End Function

Public Function GetListBba() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Bomba FROM PruebaH"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListBba" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListBba")
        Else
            Set qdfDummy = .CreateQueryDef("GetListBba", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListBba = rst
End Function

Public Function GetListRan() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Rango FROM PruebaH"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListRan" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListRan")
        Else
            Set qdfDummy = .CreateQueryDef("GetListRan", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListRan = rst
End Function

Public Function PrintRep(strUsu As String, strMod As String, strID As String, dteFec As Date, strConfig As String, strCod As String) As DAO.Recordset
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
            Case 12
                strTipCab = "TORISFERICOS"
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[Fec] Date;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Torisferico.EspCalTor "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Torisferico "
                strSQL = strSQL & "WHERE MedEsp.Usuario=[Usu] "
                strSQL = strSQL & "AND MedEsp.Modelo=[Mod] AND MedEsp.IDInterno=[ID] "
                strSQL = strSQL & "AND MedEsp.FechaMed=[Fec] AND Modelos.Usuario=[Usu] "
                strSQL = strSQL & "AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Torisferico.Usuario=[Usu] AND Torisferico.Modelo=[Mod]"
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
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Fec") = dteFec
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 13
                strTipCab = "SEMIELIPTICOS"
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[Fec] Date;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Eliptico.EspCalElp "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Eliptico "
                strSQL = strSQL & "WHERE MedEsp.Usuario=[Usu] "
                strSQL = strSQL & "AND MedEsp.Modelo=[Mod] AND MedEsp.IDInterno=[ID] "
                strSQL = strSQL & "AND MedEsp.FechaMed=[Fec] AND Modelos.Usuario=[Usu] "
                strSQL = strSQL & "AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Eliptico.Usuario=[Usu] AND Eliptico.Modelo=[Mod]"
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
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Fec") = dteFec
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
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Fec") = dteFec
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 15
                strTipCab = "SEMIESFERICOS"
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[Fec] Date;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Esferico.EspCalEsf "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Esferico "
                strSQL = strSQL & "WHERE MedEsp.Usuario=[Usu] "
                strSQL = strSQL & "AND MedEsp.Modelo=[Mod] AND MedEsp.IDInterno=[ID] "
                strSQL = strSQL & "AND MedEsp.FechaMed=[Fec] AND Modelos.Usuario=[Usu] "
                strSQL = strSQL & "AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Esferico.Usuario=[Usu] AND Esferico.Modelo=[Mod]"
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
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Fec") = dteFec
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 18 ' Placa y Tubos
                strTipCab = "PLACA Y TUBOS"
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[Fec] Date;"
                strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
                strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
                strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
                strSQL = strSQL & "Envolvente.LongEnvol,Placas.EspCalPla "
                strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente,Placas "
                strSQL = strSQL & "WHERE MedEsp.Usuario=[Usu] "
                strSQL = strSQL & "AND MedEsp.Modelo=[Mod] AND MedEsp.IDInterno=[ID] "
                strSQL = strSQL & "AND MedEsp.FechaMed=[Fec] AND Modelos.Usuario=[Usu] "
                strSQL = strSQL & "AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod]"
                strSQL = strSQL & "AND Placas.Usuario=[Usu] AND Placas.Modelo=[Mod]"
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
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Fec") = dteFec
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case Else
                strErr = "Error"
        End Select
    ElseIf strCod = "IRAM 2526/97" Then
        strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[Fec] Date;"
        strSQL = strSQL & "SELECT MedEsp.*,Modelos.Fabricante,"
        strSQL = strSQL & "Modelos.Dispos,Modelos.CapacNom,"
        strSQL = strSQL & "Envolvente.EspCalEnv,Envolvente.DiamEnvol,"
        strSQL = strSQL & "Envolvente.LongEnvol "
        strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente "
        strSQL = strSQL & "WHERE MedEsp.Usuario=[Usu] "
        strSQL = strSQL & "AND MedEsp.Modelo=[Mod] AND MedEsp.IDInterno=[ID] "
        strSQL = strSQL & "AND MedEsp.FechaMed=[Fec] AND Modelos.Usuario=[Usu] "
        strSQL = strSQL & "AND Modelos.Modelo=[Mod] "
        strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod]"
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
        qdfDummy.Parameters("Usu") = strUsu
        qdfDummy.Parameters("Mod") = strMod
        qdfDummy.Parameters("ID") = strID
        qdfDummy.Parameters("Fec") = dteFec
        Set rst1 = qdfDummy.OpenRecordset()
        Debug.Print rst1.RecordCount
    End If
    If strErr <> "Error" Then
        With rst2
            .AddNew
            !Usuario = rst1!Usuario
            !Modelo = rst1!Modelo
            !IDInterno = rst1!IDInterno
            !FechaMed = rst1!FechaMed
            !CapacNom = rst1!CapacNom
            !Fabricante = rst1!Fabricante
            !DiamEnvol = rst1!DiamEnvol
            !LongEnvol = rst1!LongEnvol
            !Dispos = rst1!Dispos
            !EqMedModr = rst1!EqMedModr
            !EqMedNro = rst1!EqMedNro
            !E11 = rst1!E11
            !E12 = rst1!E12
            !E13 = rst1!E13
            !E21 = rst1!E21
            !E22 = rst1!E22
            !E23 = rst1!E23
            !E31 = rst1!E31
            !E32 = rst1!E32
            !E33 = rst1!E33
            !E41 = rst1!E41
            !E42 = rst1!E42
            !E43 = rst1!E43
            !ProE = rst1!ProE
            !MinE = rst1!MinE
            !EspCalEnv = rst1!EspCalEnv
            !RemEnv = rst1!MinE - rst1!EspCalEnv
            If strCod = "ASME VIII-DIV.1" Then
                Select Case strConfig
                    Case 12
                        !EspCalTor = rst1!EspCalTor
                        !RemTor1 = rst1!MinC1 - rst1!EspCalTor
                        !RemTor2 = rst1!MinC2 - rst1!EspCalTor
                        !C11 = rst1!C11
                        !C12 = rst1!C12
                        !C13 = rst1!C13
                        !C14 = rst1!C14
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !ProC1 = rst1!ProC1
                        !ProC2 = rst1!ProC2
                        !MinC1 = rst1!MinC1
                        !MinC2 = rst1!MinC2
                    Case 13
                        !EspCalElp = rst1!EspCalElp
                        !RemElp1 = rst1!MinC1 - rst1!EspCalElp
                        !RemElp2 = rst1!MinC2 - rst1!EspCalElp
                        !C11 = rst1!C11
                        !C12 = rst1!C12
                        !C13 = rst1!C13
                        !C14 = rst1!C14
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !ProC1 = rst1!ProC1
                        !ProC2 = rst1!ProC2
                        !MinC1 = rst1!MinC1
                        !MinC2 = rst1!MinC2
                    Case 1367
                        !EspCalTap = rst1!EspCalTap
                        !RemTap1 = rst1!MinT1 - rst1!EspCalTap
                        !EspCalElp = rst1!EspCalElp
                        !RemElp2 = rst1!MinC2 - rst1!EspCalElp
                        !T11 = rst1!T11
                        !T12 = rst1!T12
                        !T13 = rst1!T13
                        !T14 = rst1!T14
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !ProC2 = rst1!ProC2
                        !MinC2 = rst1!MinC2
                        !ProT1 = rst1!ProT1
                        !MinT1 = rst1!MinT1
                    Case 15
                        !EspCalEsf = rst1!EspCalEsf
                        !RemEsf1 = rst1!MinC1 - rst1!EspCalEsf
                        !RemEsf2 = rst1!MinC2 - rst1!EspCalEsf
                        !C11 = rst1!C11
                        !C12 = rst1!C12
                        !C13 = rst1!C13
                        !C14 = rst1!C14
                        !C21 = rst1!C21
                        !C22 = rst1!C22
                        !C23 = rst1!C23
                        !C24 = rst1!C24
                        !ProC1 = rst1!ProC1
                        !ProC2 = rst1!ProC2
                        !MinC1 = rst1!MinC1
                        !MinC2 = rst1!MinC2
                    Case 18
                        !EspCalPla = rst1!EspCalPla
                        !RemPla1 = rst1!MinP1 - rst1!EspCalPla
                        !RemPla2 = rst1!MinP2 - rst1!EspCalPla
                        !P11 = rst1!P11
                        !P12 = rst1!P12
                        !P13 = rst1!P13
                        !P14 = rst1!P14
                        !P21 = rst1!P21
                        !P22 = rst1!P22
                        !P23 = rst1!P23
                        !P24 = rst1!P24
                        !ProP1 = rst1!ProP1
                        !ProP2 = rst1!ProP2
                        !MinP1 = rst1!MinP1
                        !MinP2 = rst1!MinP2
                End Select
            ElseIf strCod = "IRAM 2526/97" Then
                !C11 = rst1!C11
                !C12 = rst1!C12
                !C13 = rst1!C13
                !C14 = rst1!C14
                !C21 = rst1!C21
                !C22 = rst1!C22
                !C23 = rst1!C23
                !C24 = rst1!C24
                !ProC1 = rst1!ProC1
                !ProC2 = rst1!ProC2
                !MinC1 = rst1!MinC1
                !MinC2 = rst1!MinC2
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
    Set tblCred = db.OpenRecordset("PruebaH", dbOpenTable)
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
