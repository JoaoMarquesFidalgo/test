VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNTClasse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "datNTClasse"

Public Property Let strConnectionString(ByVal vNewValue As String)
    mstrConnectionString = vNewValue
End Property

Public Function rsSelect(strclBonifica As String) As Recordset
    Dim strSQL As String
    Dim Conn As Connection
    
    On Error GoTo rsSelectErr
   
    strSQL = "dbo.usp_SelectTblClasseByKey '" & strclBonifica & "'"
    Set Conn = New Connection
    Conn.Open GetConnString()
    Set rsSelect = Conn.Execute(strSQL)
        
    Exit Function
    
rsSelectErr:
    TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As Recordset
    Dim Conn As Connection
    
    On Error GoTo rsSelectAllErr
    Set Conn = New Connection
    Conn.Open GetConnString()
   
    Set rsSelectAll = Conn.Execute("dbo.usp_SelectAllTblClasse")
        
    Exit Function

rsSelectAllErr:
    TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function

Public Function intGetClasse(ByVal intAno As Integer, _
                             ByVal dblRABC As Double, _
                             ByVal strSistema As String) As Integer

    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim params As ADODB.Parameters
    
    On Error GoTo ErrorHandler

    ' Create connection and command objects
    Set cn = New ADODB.Connection
    Set cmd = New ADODB.Command

    ' Set connection properties and open
    cn.ConnectionString = GetConnString()
    cn.CursorLocation = adUseClient
    cn.Open

    ' Set command properties
    With cmd
        Set .ActiveConnection = cn
        .CommandText = "dbo.usp_SelectClassebyRABC"
        .CommandType = adCmdStoredProc
        Set params = .Parameters
    End With

    ' Define stored procedure params and append to command
    params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
    params.Append cmd.CreateParameter("@Ano", adInteger, adParamInput, 0)
    params.Append cmd.CreateParameter("@RABC", adDouble, adParamInput, 0)
    params.Append cmd.CreateParameter("@prog", adVarChar, adParamInput, 1)

    ' Specify input parameter values
    params("@Ano") = intAno
    params("@RABC") = dblRABC
    params("@prog") = strSistema

    ' Execute the command
    Set rs = cmd.Execute

    If rs.EOF Or rs.BOF Then
        intGetClasse = 0
    Else
        intGetClasse = rs(0)
    End If

    iiSetComplete
    Exit Function
    
ErrorHandler:
    intGetClasse = 0
    iiSetAbort
    TrataErrRaise cstrCLASSE, "intGetClasse"
End Function

Public Function rsSelectAllClasseLimite() As Recordset
    Dim Conn As Connection
    
    On Error GoTo rsSelectAllErr
    Set Conn = New Connection
    Conn.Open GetConnString()
   
    Set rsSelectAllClasseLimite = Conn.Execute("dbo.usp_SelectAllTblClasseLimite")
        
    Exit Function

rsSelectAllErr:
    TrataErrRaise cstrCLASSE, "rsSelectAllClasseLimite"
End Function

'Atribui uma classe de bonificação aos dados pós NovoDN
Public Function intAtribuiClasse(ByVal cdbanco As String, _
                                 ByVal cdbalcao As String, _
                                 ByVal numContrato As String, _
                                 ByVal dtmDataInicioAnuidade As Date, _
                                 ByVal lngSistemaAmortizacao As Long, _
                                 ByVal dtmDataFormalizaContratoActual As Date) As Integer

    On Error GoTo ErrorHandler

    Dim Conn As Connection
    Dim Comm As Command

    Set Conn = New Connection
    Set Comm = New Command

    Conn.Open GetConnString()

    Set Comm.ActiveConnection = Conn
    Comm.CommandText = "dbo.usp_AtribuiClasse"
    Comm.CommandType = adCmdStoredProc
    Comm.Parameters.Append Comm.CreateParameter("cdBanco", adChar, adParamInput, 4, cdbanco)
    Comm.Parameters.Append Comm.CreateParameter("cdBalcao", adChar, adParamInput, 4, cdbalcao)
    Comm.Parameters.Append Comm.CreateParameter("numContrato", adVarChar, adParamInput, 20, numContrato)
    Comm.Parameters.Append Comm.CreateParameter("dtinicioanuidade", adDBTimeStamp, adParamInput, , dtmDataInicioAnuidade)
    Comm.Parameters.Append Comm.CreateParameter("cdSistema", adTinyInt, adParamInput, , lngSistemaAmortizacao)
    Comm.Parameters.Append Comm.CreateParameter("dtFormalizaActual", adDBTimeStamp, adParamInput, , dtmDataFormalizaContratoActual)
    Comm.Parameters.Append Comm.CreateParameter("cdclasse", adInteger, adParamOutput)
    
    Comm.Execute

    intAtribuiClasse = Comm("cdclasse")
        
    iiSetComplete
    Exit Function
    
ErrorHandler:
    iiSetAbort
    TrataErrRaise cstrCLASSE, "intAtribuiClasse"
End Function


