VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsPruebaN"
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
Private strAcVer As String
Private dteFec As Date
Private sngPres As Single
Private strFte As String
Private strMan As String
Private strRan As String
Private strDur As String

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
Public Property Get Presion() As Single
    Presion = sngPres
End Property

Public Property Let Presion(ByVal sngValue As Single)
    sngPres = sngValue
End Property

Public Property Get Fuente() As String
    Fuente = strFte
End Property

Public Property Let Fuente(ByVal strValue As String)
    strFte = strValue
End Property
Public Property Get Manometro() As String
    Manometro = strMan
End Property

Public Property Let Manometro(ByVal strValue As String)
    strMan = strValue
End Property

Public Property Get Rango() As String
    Rango = strRan
End Property

Public Property Let Rango(ByVal strValue As String)
    strRan = strValue
End Property

Public Property Get Duracion() As String
    Duracion = strDur
End Property

Public Property Let Duracion(ByVal strValue As String)
    strDur = strValue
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
    strSQL = "SELECT * FROM PruebaNImp"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListPNI" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListPNI")
        Else
            Set qdfDummy = .CreateQueryDef("GetListPNI", strSQL)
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

Public Function GetDataAcVer(strNro As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT * FROM PruebaN "
    strSQL = strSQL & "WHERE NroAcVer=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataAVPN" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataAVPN")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataAVPN", strSQL)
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
        !NroAcVer = NroAcVer & ""
        !Fecha = Fecha
        !Presion = Presion
        !Fuente = Fuente & ""
        !Manometro = Manometro & ""
        !Rango = Rango & ""
        !Duracion = Duracion & ""
        strDia = CStr(Day(Fecha))
        strMes = CStr(Month(Fecha))
        strAño = CStr(Year(Fecha) + 5)
        !ProxPN = CDate(strDia & "/" & strMes & "/" & strAño)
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

Public Function GetListFte() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Fuente FROM PruebaN"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListFtePN" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListFtePN")
        Else
            Set qdfDummy = .CreateQueryDef("GetListFtePN", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListFte = rst
End Function

Public Function GetListMan() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Manometro FROM PruebaN"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListManPN" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListManPN")
        Else
            Set qdfDummy = .CreateQueryDef("GetListManPN", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListMan = rst
End Function
Public Function GetListRan() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Rango FROM PruebaN"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListRanPN" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListRanPN")
        Else
            Set qdfDummy = .CreateQueryDef("GetListRanPN", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListRan = rst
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
            If qdfDummy.Name = "GetListDurPN" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListDurPN")
        Else
            Set qdfDummy = .CreateQueryDef("GetListDurPN", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListDur = rst
End Function

Public Function PrintRep(strAct As String) As DAO.Recordset
    Dim strSQL As String
    Dim strTipCab As String
    Dim strErr As String
    Dim rst1 As DAO.Recordset
    Dim rst2 As DAO.Recordset
    Set rst2 = db.OpenRecordset("PruebaNImp")
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strErr = ""
    strSQL = "PARAMETERS [ACT] String;"
    strSQL = strSQL & "SELECT PruebaN.*,Modelos.Fabricante,"
    strSQL = strSQL & "Modelos.CapacNom,Modelos.PresionMaxAdm "
    strSQL = strSQL & "FROM PruebaN,Modelos "
    strSQL = strSQL & "WHERE PruebaN.NroActa=[ACT] "
    strSQL = strSQL & "AND Modelos.Usuario=PruebaN.Usuario AND Modelos.Modelo=PruebaN.Modelo"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "PrintRepPN" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("PrintRepPN")
        Else
            Set qdfDummy = .CreateQueryDef("PrintRepPN", strSQL)
        End If
    End With
    qdfDummy.Parameters("Act") = strAct
    Set rst1 = qdfDummy.OpenRecordset()
    Debug.Print rst1.RecordCount
    If strErr <> "Error" Then
        With rst2
            .AddNew
            !NroActa = rst1!NroActa
            !Fecha = rst1!Fecha
            !Usuario = rst1!Usuario
            !Modelo = rst1!Modelo
            !IDInterno = rst1!IDInterno
            !CapacNom = rst1!CapacNom
            !Fabricante = rst1!Fabricante
            !PresAdm = rst1!PresionMaxAdm
            !Presion = rst1!Presion
            !Fuente = rst1!Fuente
            !Manometro = rst1!Manometro
            !Rango = rst1!Rango
            !Duracion = rst1!Duracion
            !ProxPN = rst1!ProxPN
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
    Set rst = db.OpenRecordset("PruebaNImp")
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
    Set tblCred = db.OpenRecordset("PruebaN", dbOpenTable)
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
