VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsInspec"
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
Private strNroR As String
Private blnReg As Boolean
Private blnPla As Boolean
Private blnAlv As Boolean
Private strTAlv As String
Private strMAlv As String
Private blnInt As Boolean
Private blnExt As Boolean
Private strTipI As String
Private strInsI As String
Private strTipE As String
Private strInsE As String
Private strCpo As String
Private strTub As String
Private strObs As String
Private strRef As String
Private strOEns As String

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

Public Property Get Registro() As Boolean
    Registro = blnReg
End Property

Public Property Let Registro(ByVal blnValue As Boolean)
    blnReg = blnValue
End Property

Public Property Get NroReg() As String
    NroReg = strNroR
End Property

Public Property Let NroReg(ByVal strValue As String)
    strNroR = strValue
End Property

Public Property Get PlacaId() As Boolean
    PlacaId = blnPla
End Property

Public Property Let PlacaId(ByVal blnValue As Boolean)
    blnPla = blnValue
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
    strSQL = strSQL & "SELECT * FROM Inspec "
    strSQL = strSQL & "WHERE NroActa=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataIS" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataIS")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataIS", strSQL)
        End If
    End With
    qdfDummy.Parameters("NRO") = strNro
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

Public Function GetDataAcVer(strNro As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [NRO] String;"
    strSQL = strSQL & "SELECT * FROM Inspec "
    strSQL = strSQL & "WHERE NroAcVer=[NRO]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataAVIns" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataAVIns")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataAVIns", strSQL)
        End If
    End With
    qdfDummy.Parameters("NRO") = strNro
    Set rst = qdfDummy.OpenRecordset()
    Set GetDataAcVer = rst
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
        !NroAcVer = NroAcVer & ""
        !Fecha = Fecha
        If Registro = True Then !Registro = True Else !Registro = False
        !NroReg = NroReg
        If PlacaId = True Then !PlacaId = True Else !PlacaId = False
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
        !Cuerpo = Cuerpo
        !CamTubo = CamTubo
        !Observ = Observ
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
    strSQL = strSQL & "SELECT NroActa FROM Inspec "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod] AND IDInterno=[ID]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListIS" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListIS")
        Else
            Set qdfDummy = .CreateQueryDef("GetListIS", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    qdfDummy.Parameters("ID") = strID
    Set rst = qdfDummy.OpenRecordset()
    Set GetList = rst
End Function

Public Function GetListTipI() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT TipoInsInt FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListTipI" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListTipI")
        Else
            Set qdfDummy = .CreateQueryDef("GetListTipI", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListTipI = rst
End Function

Public Function GetListInsI() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT InstInsInt FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListInsI" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListInsI")
        Else
            Set qdfDummy = .CreateQueryDef("GetListInsI", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListInsI = rst
End Function

Public Function GetListTipE() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT TipoInsExt FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListTipE" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListTipE")
        Else
            Set qdfDummy = .CreateQueryDef("GetListTipE", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListTipE = rst
End Function

Public Function GetListInsE() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT InstInsExt FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListInsE" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListInsE")
        Else
            Set qdfDummy = .CreateQueryDef("GetListInsE", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListInsE = rst
End Function

Public Function GetListCpo() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Cuerpo FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListCpo" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListCpo")
        Else
            Set qdfDummy = .CreateQueryDef("GetListCpo", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListCpo = rst
End Function

Public Function GetListTub() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT CamTubo FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListTub" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListTub")
        Else
            Set qdfDummy = .CreateQueryDef("GetListTub", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListTub = rst
End Function

Public Function GetListObs() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Observ FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListObs" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListObs")
        Else
            Set qdfDummy = .CreateQueryDef("GetListObs", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListObs = rst
End Function

Public Function GetListRef() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT Refuerz FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListRef" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListRef")
        Else
            Set qdfDummy = .CreateQueryDef("GetListRef", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListRef = rst
End Function

Public Function GetListOtr() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT OtrosEns FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListOtr" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListOtr")
        Else
            Set qdfDummy = .CreateQueryDef("GetListOtr", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListOtr = rst
End Function
    
Public Function GetListTAlv() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT TipAliv FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListTAlv" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListTAlv")
        Else
            Set qdfDummy = .CreateQueryDef("GetListTAlv", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListTAlv = rst
End Function

Public Function GetListMAlv() As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "SELECT DISTINCT MetAliv FROM Inspec"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetListMAlv" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetListMAlv")
        Else
            Set qdfDummy = .CreateQueryDef("GetListMAlv", strSQL)
        End If
    End With
    Set rst = qdfDummy.OpenRecordset()
    Set GetListMAlv = rst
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
    Set tblCred = db.OpenRecordset("Inspec", dbOpenTable)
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
