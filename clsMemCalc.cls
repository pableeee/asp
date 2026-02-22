VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsMemCalc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private strID As String
Private sngP As Single
Private sngS As Single
Private sngEe As Single
Private sngEc As Single
Private sngRo As Single
Private sngD0 As Single
Private sngT As Single
Private sngth As Single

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

Public Property Get P() As Single
    P = sngP
End Property

Public Property Let P(ByVal sngValue As Single)
    sngP = sngValue
End Property

Public Property Get S() As Single
    S = sngS
End Property

Public Property Let S(ByVal sngValue As Single)
    sngS = sngValue
End Property

Public Property Get Ee() As Single
    Ee = sngEe
End Property

Public Property Let Ee(ByVal sngValue As Single)
    sngEe = sngValue
End Property

Public Property Get Ec() As Single
    Ec = sngEc
End Property

Public Property Let Ec(ByVal sngValue As Single)
    sngEc = sngValue
End Property

Public Property Get Ro() As Single
    Ro = sngRo
End Property

Public Property Let Ro(ByVal sngValue As Single)
    sngRo = sngValue
End Property

Public Property Get D0() As Single
    D0 = sngD0
End Property

Public Property Let D0(ByVal sngValue As Single)
    sngD0 = sngValue
End Property

Public Property Get T() As Single
    T = sngT
End Property

Public Property Let T(ByVal sngValue As Single)
    sngT = sngValue
End Property

Public Property Get th() As Single
    th = sngth
End Property

Public Property Let th(ByVal sngValue As Single)
    sngth = sngValue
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
    strSQL = "SELECT * FROM MemCalcImp"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListMCP" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListMCP")
        Else
            Set qdfDummy = .CreateQueryDef("GetListMCP", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListRep = rst
    Debug.Print rst.RecordCount
End Function

Public Function GetData(strUsu As String, strMod As String, strID As String, dteFec As Date, strCod As String, strConfig As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    If strCod = "ASME VIII-DIV.1" Then
        Select Case strConfig
            Case 12
                strSQL = "PARAMETERS [Usu] String, [Mod] String,[ID] String;"
                strSQL = strSQL & "SELECT * FROM MemCalc12 "
                strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "GetDataMC12" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("GetDataMC12")
                    Else
                        Set qdfDummy = .CreateQueryDef("GetDataMC12", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
            Case 13
                strSQL = "PARAMETERS [Usu] String, [Mod] String,[ID] String;"
                strSQL = strSQL & "SELECT * FROM MemCalc13 "
                strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "GetDataMC13" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("GetDataMC13")
                    Else
                        Set qdfDummy = .CreateQueryDef("GetDataMC13", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
            Case 134
                strSQL = "PARAMETERS [Usu] String, [Mod] String,[ID] String;"
                strSQL = strSQL & "SELECT * FROM MemCalc134 "
                strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "GetDataMC134" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("GetDataMC134")
                    Else
                        Set qdfDummy = .CreateQueryDef("GetDataMC134", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
            Case 1367
                strSQL = "PARAMETERS [Usu] String, [Mod] String,[ID] String;"
                strSQL = strSQL & "SELECT * FROM MemCalc1367 "
                strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "GetDataMC1367" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("GetDataMC1367")
                    Else
                        Set qdfDummy = .CreateQueryDef("GetDataMC1367", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
            Case 15
                strSQL = "PARAMETERS [Usu] String, [Mod] String,[ID] String;"
                strSQL = strSQL & "SELECT * FROM MemCalc15 "
                strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "GetDataMC15" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("GetDataMC15")
                    Else
                        Set qdfDummy = .CreateQueryDef("GetDataMC15", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
            Case 18
                strSQL = "PARAMETERS [Usu] String, [Mod] String,[ID] String;"
                strSQL = strSQL & "SELECT * FROM MemCalc18 "
                strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "GetDataMEP18" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("GetDataMC18")
                    Else
                        Set qdfDummy = .CreateQueryDef("GetDataMC18", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
        End Select
    ElseIf strCod = "IRAM 2526/97" Then
        strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[Fec] Date;"
        strSQL = strSQL & "SELECT Modelos.*,Envolvente.*,MedEsp.* "
        strSQL = strSQL & "FROM MedEsp,Modelos,Envolvente "
        strSQL = strSQL & "WHERE MedEsp.Usuario=[Usu] "
        strSQL = strSQL & "AND MedEsp.Modelo=[Mod] AND MedEsp.IDInterno=[ID] "
        strSQL = strSQL & "AND MedEsp.FechaMed=[Fec] AND Modelos.Usuario=[Usu] "
        strSQL = strSQL & "AND Modelos.Modelo=[Mod] "
        strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
        With db
            For Each qdfDummy In .QueryDefs
                If qdfDummy.Name = "GetDataMCIRAM" Then
                    blnQdExst = True
                End If
            Next
            If blnQdExst = True Then
                Set qdfDummy = .QueryDefs("GetDataMCIRAM")
            Else
                Set qdfDummy = .CreateQueryDef("GetDataMCIRAM", strSQL)
            End If
        End With
        qdfDummy.Parameters("Usu") = strUsu
        qdfDummy.Parameters("Mod") = strMod
        qdfDummy.Parameters("ID") = strID
        qdfDummy.Parameters("FEC") = dteFec
    End If
    Set rst = qdfDummy.OpenRecordset()
    Debug.Print rst.RecordCount
    Set GetData = rst
End Function

Public Function PrintRep(strUsu As String, strMod As String, strID As String, strAct As String, strCod As String, strConfig As String) As DAO.Recordset
    Dim strSQL As String
    Dim strErr As String
    Dim rst1 As DAO.Recordset
    Dim rst2 As DAO.Recordset
    Set rst2 = db.OpenRecordset("MemCalcImp")
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strErr = ""
    If strCod = "ASME VIII-DIV.1" Then
        Select Case strConfig
            Case 12
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[ACT] String;"
                strSQL = strSQL & "SELECT Modelos.*,Envolvente.*,Torisferico.*,MedEsp.* "
                strSQL = strSQL & "FROM Modelos,Envolvente,Torisferico,MedEsp "
                strSQL = strSQL & "WHERE Modelos.Usuario=[Usu] AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Torisferico.Usuario=[Usu] AND Torisferico.Modelo=[Mod] "
                strSQL = strSQL & "AND MedEsp.NroActa=[ACT]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepMC12" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepMC12")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepMC12", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 124
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[ACT] String;"
                strSQL = strSQL & "SELECT Modelos.*,Envolvente.*,Torisferico.*,Conos.*,MedEsp.* "
                strSQL = strSQL & "FROM Modelos,Envolvente,Torisferico,Conos,MedEsp "
                strSQL = strSQL & "WHERE Modelos.Usuario=[Usu] AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Torisferico.Usuario=[Usu] AND Torisferico.Modelo=[Mod] "
                strSQL = strSQL & "AND Conos.Usuario=[Usu] AND Conos.Modelo=[Mod] "
                strSQL = strSQL & "AND MedEsp.NroActa=[ACT]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepMC124" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepMC124")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepMC124", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 13
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[ACT] String;"
                strSQL = strSQL & "SELECT Modelos.*,Envolvente.*,Eliptico.*,MedEsp.* "
                strSQL = strSQL & "FROM Modelos,Envolvente,Eliptico,MedEsp "
                strSQL = strSQL & "WHERE Modelos.Usuario=[Usu] AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Eliptico.Usuario=[Usu] AND Eliptico.Modelo=[Mod] "
                strSQL = strSQL & "AND MedEsp.NroActa=[ACT]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepMC13" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepMC13")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepMC13", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 1367
'                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[Fec] Date;"
'                strSQL = strSQL & "SELECT Modelos.*,Envolvente.*,Eliptico.*,Tapas.*,MedEsp.* "
'                strSQL = strSQL & "FROM Modelos,Envolvente,Eliptico,Tapas,MedEsp "
'                strSQL = strSQL & "WHERE Modelos.Usuario=[Usu] AND Modelos.Modelo=[Mod] "
'                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
'                strSQL = strSQL & "AND Eliptico.Usuario=[Usu] AND Eliptico.Modelo=[Mod] "
'                strSQL = strSQL & "AND Tapas.Usuario=[Usu] AND Tapas.Modelo=[Mod] "
'                strSQL = strSQL & "AND MedEsp.NroActa=[ACT]"
'                With db
'                    For Each qdfDummy In .QueryDefs
'                        If qdfDummy.Name = "PrintRepMC1367" Then
'                            blnQdExst = True
'                        End If
'                    Next
'                    If blnQdExst = True Then
'                        Set qdfDummy = .QueryDefs("PrintRepMC1367")
'                    Else
'                        Set qdfDummy = .CreateQueryDef("PrintRepMC1367", strSQL)
'                    End If
'                End With
'                qdfDummy.Parameters("Usu") = strUsu
'                qdfDummy.Parameters("Mod") = strMod
'                qdfDummy.Parameters("ID") = strID
'                qdfDummy.Parameters("Act") = strAct
'                Set rst1 = qdfDummy.OpenRecordset()
'                Debug.Print rst1.RecordCount
            Case 14
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[ACT] String;"
                strSQL = strSQL & "SELECT Modelos.*,Envolvente.*,Conos.*,MedEsp.* "
                strSQL = strSQL & "FROM Modelos,Envolvente,Conos,MedEsp "
                strSQL = strSQL & "WHERE Modelos.Usuario=[Usu] AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Conos.Usuario=[Usu] AND Conos.Modelo=[Mod] "
                strSQL = strSQL & "AND MedEsp.NroActa=[ACT]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepMC14" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepMC14")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepMC14", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 15
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[ACT] String;"
                strSQL = strSQL & "SELECT Modelos.*,Envolvente.*,Esferico.*,MedEsp.* "
                strSQL = strSQL & "FROM Modelos,Envolvente,Esferico,MedEsp "
                strSQL = strSQL & "WHERE Modelos.Usuario=[Usu] AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Esferico.Usuario=[Usu] AND Esferico.Modelo=[Mod] "
                strSQL = strSQL & "AND MedEsp.NroActa=[ACT]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepMC15" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepMC15")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepMC15", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 16
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[ACT] String;"
                strSQL = strSQL & "SELECT Modelos.*,Envolvente.*,Tapas.*,MedEsp.* "
                strSQL = strSQL & "FROM Modelos,Envolvente,Tapas,MedEsp "
                strSQL = strSQL & "WHERE Modelos.Usuario=[Usu] AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Tapas.Usuario=[Usu] AND Tapas.Modelo=[Mod] "
                strSQL = strSQL & "AND MedEsp.NroActa=[ACT]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepMC16" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepMC16")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepMC16", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case 18 ' Placa y Tubos
                strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[ACT] String;"
                strSQL = strSQL & "SELECT Modelos.*,Envolvente.*,Placas.*,MedEsp.* "
                strSQL = strSQL & "FROM Modelos,Envolvente,Placas,MedEsp "
                strSQL = strSQL & "WHERE Modelos.Usuario=[Usu] AND Modelos.Modelo=[Mod] "
                strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
                strSQL = strSQL & "AND Placas.Usuario=[Usu] AND Placas.Modelo=[Mod] "
                strSQL = strSQL & "AND MedEsp.NroActa=[ACT]"
                With db
                    For Each qdfDummy In .QueryDefs
                        If qdfDummy.Name = "PrintRepMC18" Then
                            blnQdExst = True
                        End If
                    Next
                    If blnQdExst = True Then
                        Set qdfDummy = .QueryDefs("PrintRepMC18")
                    Else
                        Set qdfDummy = .CreateQueryDef("PrintRepMC18", strSQL)
                    End If
                End With
                qdfDummy.Parameters("Usu") = strUsu
                qdfDummy.Parameters("Mod") = strMod
                qdfDummy.Parameters("ID") = strID
                qdfDummy.Parameters("Act") = strAct
                Set rst1 = qdfDummy.OpenRecordset()
                Debug.Print rst1.RecordCount
            Case Else
                strErr = "Error"
        End Select
    ElseIf strCod = "IRAM 2526/97" Then
        strSQL = "PARAMETERS [Usu] String,[Mod] String,[ID] String,[ACT] String;"
        strSQL = strSQL & "SELECT Modelos.*,Envolvente.*,MedEsp.* "
        strSQL = strSQL & "FROM Modelos,Envolvente,MedEsp "
        strSQL = strSQL & "WHERE Modelos.Usuario=[Usu] AND Modelos.Modelo=[Mod] "
        strSQL = strSQL & "AND Envolvente.Usuario=[Usu] AND Envolvente.Modelo=[Mod] "
        strSQL = strSQL & "AND MedEsp.NroActa=[ACT]"
        With db
            For Each qdfDummy In .QueryDefs
                If qdfDummy.Name = "PrintRepMCIRAM" Then
                    blnQdExst = True
                End If
            Next
            If blnQdExst = True Then
                Set qdfDummy = .QueryDefs("PrintRepMCIRAM")
            Else
                Set qdfDummy = .CreateQueryDef("PrintRepMCIRAM", strSQL)
            End If
        End With
        qdfDummy.Parameters("Usu") = strUsu
        qdfDummy.Parameters("Mod") = strMod
        qdfDummy.Parameters("ID") = strID
        qdfDummy.Parameters("Act") = strAct
        Set rst1 = qdfDummy.OpenRecordset()
        Debug.Print rst1.RecordCount
    End If
    If strErr <> "Error" Then
        With rst2
            .AddNew
            ' Identificacion
            !Usuario = strUsu
            !Modelo = strMod
            !IDInterno = strID
            !NroActa = strAct
            ' Especificaciones del Modelo
            !Codigo = rst1!Codigo
            !Config = rst1!Config
            !Servicio = rst1!Servicio
            !CapacNom = rst1!CapacNom
            !Fluido = rst1!Fluido
            !Fabricante = rst1!Fabricante
            !Dispos = rst1!Dispos
            ' Parametros de diseño
            !Pma = rst1!PresionMaxAdm
            !Tmd = rst1!TempMaxAdm
            If strCod = "ASME VIII-DIV.1" Then
                ' Envolvente
                !Roenv = rst1!DiamEnvol / 2
                !Doenv = rst1!DiamEnvol
                !Lgenv = rst1!LongEnvol
                !Eev = rst1!EficJtaEnv
                !Sev = rst1!TenAdmEnv
                !Acenv = rst1!AceroEnv
                !TipSev = rst1!TipSev
                !MetSev = rst1!MetSev
                !RadSev = rst1!RadSev
                !Mienv = rst1!MinE
                ' Resultado de envolvente
                !thenv = rst1!EspCalEnv
                !trenv = rst1!MinE - rst1!EspCalEnv
                Select Case strConfig
                    Case 12
                        !Lotor = rst1!Lo
                        !Litor = rst1!RadMay
                        !Ritor = rst1!RadMen
                        !m = rst1!m
                        !Etr = rst1!EficJtaTor
                        !str = rst1!TenAdmTor
                        !Actor = rst1!AceroTor
                        !TipStr = rst1!TipStr
                        !MetStr = rst1!MetStr
                        !RadStr = rst1!RadStr
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !Mitor = rst1!MinC1
                            !trtr = rst1!MinC1 - rst1!EspCalTor
                        Else
                            !Mitor = rst1!MinC2
                            !trtr = rst1!MinC2 - rst1!EspCalTor
                        End If
                        !thtor = rst1!EspCalTor
                        .Update
                    Case 124
                        'Torisferico
                        !Lotor = rst1!Lo
                        !Litor = rst1!RadMay
                        !Ritor = rst1!RadMen
                        !m = rst1!m
                        !Etr = rst1!EficJtaTor
                        !str = rst1!TenAdmTor
                        !Actor = rst1!AceroTor
                        !TipStr = rst1!TipStr
                        !MetStr = rst1!MetStr
                        !RadStr = rst1!RadStr
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !Mitor = rst1!MinC1
                            !trtr = rst1!MinC1 - rst1!EspCalTor
                        Else
                            !Mitor = rst1!MinC2
                            !trtr = rst1!MinC2 - rst1!EspCalTor
                        End If
                        !thtor = rst1!EspCalTor
                        ' Cono
                        !DMayCon = rst1!DiaMay
                        !DMenCon = rst1!DiaMen
                        !AltCon = rst1!Altura
                        !Alfa = rst1!AlfaCon
                        !Econ = rst1!EficJtaCon
                        !Scon = rst1!TenAdmCon
                        !Accon = rst1!AceroCon
                        !TipScon = rst1!TipScon
                        !MetScon = rst1!MetScon
                        !RadScon = rst1!RadScon
                        If rst1!MinC1 <= rst1!MinC2 And rst1!MinC1 <> 0 Then
                            !Micon = rst1!MinC1
                            !trcon = rst1!MinC1 - rst1!EspCalCon
                        ElseIf rst1!MinC2 <= rst1!MinC1 And rst1!MinC2 <> 0 Then
                            !Micon = rst1!MinC2
                            !trcon = rst1!MinC2 - rst1!EspCalCon
                        ElseIf rst1!MinC1 = 0 Then
                            !Micon = rst1!MinC2
                            !trcon = rst1!MinC2 - rst1!EspCalCon
                        ElseIf rst1!MinC2 = 0 And rst1!MinC1 <> 0 Then
                            !Micon = rst1!MinC1
                            !trcon = rst1!MinC1 - rst1!EspCalCon
                        ElseIf rst1!MinC1 = 0 And rst1!MinC2 <> 0 Then
                            !Micon = rst1!MinC2
                            !trcon = rst1!MinC2 - rst1!EspCalCon
                        End If
                        !thcon = rst1!EspCalCon
                        .Update
                    Case 13
                        !Doelp = rst1!Diametro
                        !Dielp = rst1!DiaMay
                        !hielp = rst1!Altura
                        !k = rst1!k
                        !Eep = rst1!EficJtaElp
                        !Sep = rst1!TenAdmElp
                        !Acelp = rst1!AceroElp
                        !TipSep = rst1!TipSep & ""
                        !MetSep = rst1!MetSep & ""
                        !RadSep = rst1!RadSep & ""
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !Mielp = rst1!MinC1
                            !trep = rst1!MinC1 - rst1!EspCalElp
                        Else
                            !Mielp = rst1!MinC2
                            !trep = rst1!MinC2 - rst1!EspCalElp
                        End If
                        !thelp = rst1!EspCalElp
                        .Update
                    Case 134
                        'Semieliptico
                        !Doelp = rst1!Diametro
                        !Dielp = rst1!DiaMay
                        !hielp = rst1!Altura
                        !k = rst1!k
                        !Eep = rst1!EficJtaElp
                        !Sep = rst1!TenAdmElp
                        !Acelp = rst1!AceroElp
                        !TipSep = rst1!TipSep & ""
                        !MetSep = rst1!MetSep & ""
                        !RadSep = rst1!RadSep & ""
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !Mielp = rst1!MinC1
                            !trep = rst1!MinC1 - rst1!EspCalElp
                        Else
                            !Mielp = rst1!MinC2
                            !trep = rst1!MinC2 - rst1!EspCalElp
                        End If
                        !thelp = rst1!EspCalElp
                        ' Cono
                        !DMayCon = rst1!DiaMay
                        !DMenCon = rst1!DiaMen
                        !AltCon = rst1!Altura
                        !Alfa = rst1!AlfaCon
                        !Econ = rst1!EficJtaCon
                        !Scon = rst1!TenAdmCon
                        !Accon = rst1!AceroCon
                        !TipScon = rst1!TipScon
                        !MetScon = rst1!MetScon
                        !RadScon = rst1!RadScon
                        If rst1!MinC1 <= rst1!MinC2 And rst1!MinC1 <> 0 Then
                            !Micon = rst1!MinC1
                            !trcon = rst1!MinC1 - rst1!EspCalCon
                        ElseIf rst1!MinC2 <= rst1!MinC1 And rst1!MinC2 <> 0 Then
                            !Micon = rst1!MinC2
                            !trcon = rst1!MinC2 - rst1!EspCalCon
                        ElseIf rst1!MinC1 = 0 Then
                            !Micon = rst1!MinC2
                            !trcon = rst1!MinC2 - rst1!EspCalCon
                        ElseIf rst1!MinC2 = 0 And rst1!MinC1 <> 0 Then
                            !Micon = rst1!MinC1
                            !trcon = rst1!MinC1 - rst1!EspCalCon
                        ElseIf rst1!MinC1 = 0 And rst1!MinC2 <> 0 Then
                            !Micon = rst1!MinC2
                            !trcon = rst1!MinC2 - rst1!EspCalCon
                        End If
                        !thcon = rst1!EspCalCon
                        .Update
                    Case 1367
                        !Doelp = rst1!Diametro
                        !Dielp = rst1!DiaMay
                        !hielp = rst1!Altura
                        !Kfact = rst1!k
                        !Ejelp = rst1!EficJtaElp
                        !Saelp = rst1!TenAdmElp
                        !Acelp = rst1!AceroElip
                        !Mielp = rst1!MinC
                        !thelp = rst1!EspCalElp
                        !trelp = rst1!MinC - rst1!EspCalElp
                        !Dotap = rst1!d
                        !Wctap = rst1!W
                        !hGtap = rst1!hG
                        !Cstap = rst1!C
                        !Satap = rst1!TenAdmTap
                        !Actap = rst1!AceroTap
                        !Mitap = rst1!MinT
                        !thtap = rst1!EspCalTap
                        !trtap = rst1!MinT - rst1!EspCalTap
                        .Update
                    Case 14
                        !DMayCon = rst1!DiaMay
                        !DMenCon = rst1!DiaMen
                        !AltCon = rst1!Altura
                        !Alfa = rst1!AlfaCon
                        !Econ = rst1!EficJtaCon
                        !Scon = rst1!TenAdmCon
                        !Accon = rst1!AceroCon
                        !TipScon = rst1!TipScon
                        !MetScon = rst1!MetScon
                        !RadScon = rst1!RadScon
                        If rst1!MinC1 <= rst1!MinC2 And rst1!MinC1 <> 0 Then
                            !Micon = rst1!MinC1
                            !trcon = rst1!MinC1 - rst1!EspCalCon
                        ElseIf rst1!MinC2 <= rst1!MinC1 And rst1!MinC2 <> 0 Then
                            !Micon = rst1!MinC2
                            !trcon = rst1!MinC2 - rst1!EspCalCon
                        ElseIf rst1!MinC1 = 0 Then
                            !Micon = rst1!MinC2
                            !trcon = rst1!MinC2 - rst1!EspCalCon
                        ElseIf rst1!MinC2 = 0 And rst1!MinC1 <> 0 Then
                            !Micon = rst1!MinC1
                            !trcon = rst1!MinC1 - rst1!EspCalCon
                        ElseIf rst1!MinC1 = 0 And rst1!MinC2 <> 0 Then
                            !Micon = rst1!MinC2
                            !trcon = rst1!MinC2 - rst1!EspCalCon
                        End If
                        !thcon = rst1!EspCalCon
                        .Update
                    Case 15
                        !Roesf = rst1!Diametro / 2
                        !Eef = rst1!EficJtaEsf
                        !Sef = rst1!TenAdmEsf
                        !Acesf = rst1!Acero
                        !TipSef = rst1!TipSef
                        !MetSef = rst1!MetSef
                        !RadSef = rst1!RadSef
                        If rst1!MinC1 <= rst1!MinC2 Then
                            !Miesf = rst1!MinC1
                            !tref = rst1!MinC1 - rst1!EspCalEsf
                        Else
                            !Miesf = rst1!MinC2
                            !tref = rst1!MinC2 - rst1!EspCalEsf
                        End If
                        !thesf = rst1!EspCalEsf
                        .Update
                    Case 16
                        !Dotap = rst1!d
                        !Cftap = rst1!C
                        !Etap = rst1!EficJtaTap
                        !Satap = rst1!TenAdmTap
                        !Actap = rst1!AceroTap
                        !TipStap = rst1!TipStap
                        !MetStap = rst1!MetStap
                        !RadStap = rst1!RadStap
                        If rst1!MinT1 <= rst1!MinT2 And rst1!MinT1 <> 0 Then
                            !Mitap = rst1!MinT1
                            !trtap = rst1!MinT1 - rst1!EspCalTap
                        ElseIf rst1!MinT2 <= rst1!MinT1 And rst1!MinT2 <> 0 Then
                            !Mitap = rst1!MinT2
                            !trtap = rst1!MinT2 - rst1!EspCalTap
                        ElseIf rst1!MinT1 = 0 Then
                            !Mitap = rst1!MinT2
                            !trtap = rst1!MinT2 - rst1!EspCalTap
                        ElseIf rst1!MinT2 = 0 And rst1!MinT1 <> 0 Then
                            !Mitap = rst1!MinT1
                            !trtap = rst1!MinT1 - rst1!EspCalTap
                        ElseIf rst1!MinT1 = 0 And rst1!MinT2 <> 0 Then
                            !Mitap = rst1!MinT2
                            !trtap = rst1!MinT2 - rst1!EspCalTap
                        End If
                        !thtap = rst1!EspCalTap
                        .Update
                    Case 18
                        !Dopla = rst1!D0
                        !Dipla = rst1!d
                        !Cfpla = rst1!C
                        !Kfpla = rst1!k
                        !Sapla = rst1!TenAdmPla
                        !Acpla = rst1!AceroPla
                        !Ejpla = rst1!EficJtaPla
                        If rst1!MinP1 <= rst1!MinP2 And rst1!MinP1 <> 0 Then
                            !Mipla = rst1!MinP1
                            !trpla = rst1!MinP1 - rst1!EspCalPla
                        ElseIf rst1!MinP2 <= rst1!MinP1 And rst1!MinP2 <> 0 Then
                            !Mipla = rst1!MinP2
                            !trpla = rst1!MinP2 - rst1!EspCalPla
                        ElseIf rst1!MinP1 = 0 Then
                            !Mipla = rst1!MinP2
                            !trpla = rst1!MinP2 - rst1!EspCalPla
                        ElseIf rst1!MinP2 = 0 And rst1!MinP1 <> 0 Then
                            !Mipla = rst1!MinP1
                            !trpla = rst1!MinP1 - rst1!EspCalPla
                        ElseIf rst1!MinP1 = 0 And rst1!MinP2 <> 0 Then
                            !Mipla = rst1!MinP2
                            !trpla = rst1!MinP2 - rst1!EspCalPla
                        End If
                        !thpla = rst1!EspCalPla
                        .Update
                End Select
            ElseIf strCod = "IRAM 2526/97" Then
                !d = rst1!DiamEnvol
                !Lgcil = rst1!LongEnvol
                !Re = rst1!Re
                !Rg = rst1!Rg
                !f = rst1!f
                !Accil = rst1!AceroEnv
                !Micil = rst1!MinE
                !A = rst1!EspCalEnv
                !trcil = rst1!MinE - rst1!EspCalEnv
                !VerAm = rst1!DiamEnvol / 250 + 1
                .Update
            End If
        End With
        Set PrintRep = rst2
    End If
    rst1.Close
    Set rst1 = Nothing
    rst2.Close
    Set rst2 = Nothing
End Function

Public Function CleanFile() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT * FROM MemCalcImp"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "CleanFileMemCalc" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("CleanFileMemCalc")
        Else
            Set qdfDummy = .CreateQueryDef("CleanFileMemCalc", strSQL)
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
