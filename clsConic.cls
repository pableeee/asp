VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsConic"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private db As Database
Private strUsu As String
Private strMod As String
Private lngCan As Long
Private sngDiaMay As Single
Private sngDiaMen As Single
Private sngAlt As Single
Private strSol As String
Private strRad As String
Private sngEfi As Single
Private strTScn As String
Private strMScn As String
Private strScn As String
Private strRScn As String
Private sngAlf As Single
Private lngCns As Long
Private strAce As String
Private lngTen As Long
Private sngEsp As Single
Private sngEspNom As Single
Private sngDes As Single
Private sngCap As Single
Private sngPes As Single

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

Public Property Get Cantidad() As Long
    Cantidad = lngCan
End Property

Public Property Let Cantidad(ByVal lngValue As Long)
    lngCan = lngValue
End Property

Public Property Get DiaMay() As Single
    DiaMay = sngDiaMay
End Property

Public Property Let DiaMay(ByVal sngValue As Single)
    sngDiaMay = sngValue
End Property

Public Property Get DiaMen() As Single
    DiaMen = sngDiaMen
End Property

Public Property Let DiaMen(ByVal sngValue As Single)
    sngDiaMen = sngValue
End Property

Public Property Get Altura() As Single
    Altura = sngAlt
End Property

Public Property Let Altura(ByVal sngValue As Single)
    sngAlt = sngValue
End Property

Public Property Get Alfa() As Single
    Alfa = sngAlf
End Property

Public Property Let Alfa(ByVal sngValue As Single)
    sngAlf = sngValue
End Property

Public Property Get TensAdm() As Long
    TensAdm = lngTen
End Property

Public Property Let TensAdm(ByVal lngValue As Long)
    lngTen = lngValue
End Property

Public Property Get Acero() As String
    Acero = strAce
End Property

Public Property Let Acero(ByVal strValue As String)
    strAce = strValue
End Property

Public Property Get SolDisc() As String
    SolDisc = strSol
End Property

Public Property Let SolDisc(ByVal strValue As String)
    strSol = strValue
End Property
                
Public Property Get RadDisc() As String
    RadDisc = strRad
End Property

Public Property Let RadDisc(ByVal strValue As String)
    strRad = strValue
End Property
                
Public Property Get Eficiencia() As Single
    Eficiencia = sngEfi
End Property

Public Property Let Eficiencia(ByVal sngValue As Single)
    sngEfi = sngValue
End Property
                
Public Property Get TipScn() As String
    TipScn = strTScn
End Property

Public Property Let TipScn(ByVal strValue As String)
    strTScn = strValue
End Property
                
Public Property Get MetScn() As String
    MetScn = strMScn
End Property

Public Property Let MetScn(ByVal strValue As String)
    strMScn = strValue
End Property
                
Public Property Get RadScn() As String
    RadScn = strRScn
End Property

Public Property Let RadScn(ByVal strValue As String)
    strRScn = strValue
End Property
                
Public Property Get Espesor() As Single
    Espesor = sngEsp
End Property

Public Property Let Espesor(ByVal sngValue As Single)
    sngEsp = sngValue
End Property

Public Property Get EspNom() As Single
    EspNom = sngEspNom
End Property

Public Property Let EspNom(ByVal sngValue As Single)
    sngEspNom = sngValue
End Property

Public Property Get DesarCon() As Single
    DesarCon = sngDes
End Property

Public Property Let DesarCon(ByVal sngValue As Single)
    sngDes = sngValue
End Property

Public Property Get CapacCon() As Single
    CapacCon = sngCap
End Property

Public Property Let CapacCon(ByVal sngValue As Single)
    sngCap = sngValue
End Property

Public Property Get PesoCon() As Single
    PesoCon = sngPes
End Property

Public Property Let PesoCon(ByVal sngValue As Single)
    sngPes = sngValue
End Property

Private Sub Class_Initialize()
    Set db = OpenDatabase(strPath & strData)
End Sub

Public Function GetData(strUsu As String, strMod As String) As DAO.Recordset
    Dim strSQL As String
    Dim rst As DAO.Recordset
    Dim qdfDummy As QueryDef
    Dim blnQdExst As Boolean
    blnQdExst = False
    strSQL = "PARAMETERS [Usu] String,[Mod] String;"
    strSQL = strSQL & "SELECT * FROM Conos "
    strSQL = strSQL & "WHERE Usuario=[Usu] AND Modelo=[Mod]"
    With db
        For Each qdfDummy In .QueryDefs
            If qdfDummy.Name = "GetDataCO" Then
                blnQdExst = True
            End If
        Next
        If blnQdExst = True Then
            Set qdfDummy = .QueryDefs("GetDataCO")
        Else
            Set qdfDummy = .CreateQueryDef("GetDataCO", strSQL)
        End If
    End With
    qdfDummy.Parameters("Usu") = strUsu
    qdfDummy.Parameters("Mod") = strMod
    Set rst = qdfDummy.OpenRecordset()
    Set GetData = rst
End Function

Public Sub Save(strUsu As String, strMod As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strUsu, strMod)
    With rst
        If .EOF And .BOF Then
            .AddNew
            !Usuario = Usuario
            !Modelo = Modelo
        Else
            .Edit
        End If
        !Cantidad = Cantidad
        !DiaMay = DiaMay
        !DiaMen = DiaMen
        !Altura = Altura
        !AlfaCon = Alfa
        !SolDisc = SolDisc
        !RadDisc = RadDisc
        !EficJtaCon = Eficiencia
        !TipScon = TipScn
        !MetScon = MetScn
        !RadScon = RadScn
        !AceroCon = Acero
        !TenAdmCon = TensAdm
        !EspCalCon = Espesor
        !EspNomCon = EspNom
        !Desarrollo = DesarCon
        !Capacidad = CapacCon
        !Peso = PesoCon
        .Update
    End With
    rst.Close
    Set rst = Nothing
End Sub

Public Sub Delete(strUsu As String, strMod As String)
    Dim rst As DAO.Recordset
    Set rst = GetData(strUsu, strMod)
    Debug.Print rst.RecordCount
    With rst
        If .EOF And .BOF Then
            Exit Sub
        Else
            .Delete
        End If
    End With
    rst.Close
    Set rst = Nothing
End Sub

Private Sub Class_Terminate()
    db.Close
    Set db = Nothing
End Sub

Public Function EspCalCon(ByVal sngP As Single, ByVal sngDo As Single, ByVal sngCosa As Single, ByVal lngS As Long, ByVal snge As Single) As Single
    If sngP = 0 Or sngDo = 0 Or lngS = 0 Or snge = 0 Or sngCosa = 0 Then
        MsgBox "Debe completar todos los datos para el cálculo", vbInformation + vbOKOnly, "Validadción de Datos"
        Exit Function
    Else
        EspCalCon = (sngP * sngDo) / (2 * sngCosa * (lngS * snge + sngP * 0.4))
    End If
End Function

Public Function Des(ByVal sngDiaMay As Single, ByVal sngDiaMen As Single, ByVal sngAlt As Single) As Single
    Des = Pi * (sngDiaMay - sngDiaMen) / 2000000 * ((sngDiaMay ^ 2 / 4 + sngAlt ^ 2 * (sngDiaMay / (sngDiaMay - sngDiaMen)) ^ 2) ^ (1 / 2) - (sngDiaMen ^ 2 / 4 + sngAlt ^ 2 * (sngDiaMen / (sngDiaMay - sngDiaMen)) ^ 2) ^ (1 / 2) + (sngDiaMay - sngDiaMen) / 2)
End Function
'
Public Function Cap(ByVal sngDiaMay As Single, ByVal sngDiaMen As Single, ByVal sngAlt As Single) As Single
    Cap = Pi * sngAlt / 12000000000# * (sngDiaMay ^ 2 - sngDiaMen ^ 2)
End Function
'

Public Function Pes(sngDesar As Single, sngEsp As Single)
    Pes = sngDesar * sngEsp * 7.9
End Function



