VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNTDGITA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "datNTDGITA"

' Define a string de conexão
Public Property Let strConnectionString(ByVal vNewValue As String)
    mstrConnectionString = vNewValue
End Property

' Função para selecionar registros da tabela AgrDgita por FichEnv
Public Function rsSelectAgrDgitabyFichEnv(ByVal NseqFich As Integer) As Recordset
    On Error GoTo rsSelectAllAgrDgitaErr
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim params As ADODB.Parameters
    
    ' Inicializa conexão e comando
    Set cn = New ADODB.Connection
    Set cmd = New ADODB.Command
    cn.ConnectionString = GetConnString()
    cn.CursorLocation = adUseClient
    cn.Open
    
    ' Configura o comando para executar a procedure armazenada
    With cmd
        Set .ActiveConnection = cn
        .CommandText = "dbo.usp_SelectAgrDgitabyFichEnv"
        .CommandType = adCmdStoredProc
        Set params = .Parameters
    End With
    
    ' Define os parâmetros da procedure
    params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
    params.Append cmd.CreateParameter("@Numfich", adInteger, adParamInput, 0)
    params("@Numfich") = NseqFich

    ' Executa e retorna o recordset
    Set rs = cmd.Execute
    Set rsSelectAgrDgitabyFichEnv = rs
    Exit Function

rsSelectAllAgrDgitaErr:
    TrataErrRaise cstrCLASSE, "rsSelectAgrDgitabyFichEnv"
End Function

' Função para selecionar registros da tabela AgrDgita por FichProc
Public Function rsSelectAgrDgitabyFichproc(ByVal NseqFich As Integer) As Recordset
    On Error GoTo rsSelectAllAgrDgitaErr
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim params As ADODB.Parameters
    
    ' Create connection and command objects
    Set cn = New ADODB.Connection
    Set cmd = New ADODB.Command
    cn.ConnectionString = GetConnString()
    cn.CursorLocation = adUseClient
    cn.Open

    With cmd
        Set .ActiveConnection = cn
        .CommandText = "dbo.usp_SelectAgrDgitabyFichProc"
        .CommandType = adCmdStoredProc
        Set params = .Parameters
    End With

    params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
    params.Append cmd.CreateParameter("@Numfich", adInteger, adParamInput, 0)
    params("@Numfich") = NseqFich

    Set rs = cmd.Execute
    Set rsSelectAgrDgitabyFichproc = rs
    Exit Function

rsSelectAllAgrDgitaErr:
    TrataErrRaise cstrCLASSE, "rsSelectAgrDgitabyFichproc"
End Function

' Função para selecionar o status de envio de DGITA
Public Function rsSelectStatusEnvDGITA(ByVal cdbanco As String, _
                                       ByVal cdbalcao As String, _
                                       ByVal intIdCont As Double, _
                                       ByVal strNIF As String) As Recordset
    On Error GoTo rsSelectAllAgrDgitaErr
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim params As ADODB.Parameters
    
    ' Configura e executa a procedure com múltiplos parâmetros de entrada
    Set cn = New ADODB.Connection
    Set cmd = New ADODB.Command
    cn.ConnectionString = GetConnString()
    cn.CursorLocation = adUseClient
    cn.Open

    With cmd
        Set .ActiveConnection = cn
        .CommandText = "dbo.usp_SelectStatusEnvDGITA"
        .CommandType = adCmdStoredProc
        Set params = .Parameters
    End With

    ' Parâmetros
    params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
    params.Append cmd.CreateParameter("@cdbanco", adVarChar, adParamInput, 4)
    params.Append cmd.CreateParameter("@cdbalcao", adVarChar, adParamInput, 4)
    params.Append cmd.CreateParameter("@nidentcontrato", adDouble, adParamInput, 0)
    params.Append cmd.CreateParameter("@NIF", adVarChar, adParamInput, 9)
    
    ' Valores dos parâmetros
    params("@cdbanco") = cdbanco
    params("@cdbalcao") = cdbalcao
    params("@nidentcontrato") = intIdCont
    params("@NIF") = strNIF

    Set rs = cmd.Execute
    Set rsSelectStatusEnvDGITA = rs
    Exit Function

rsSelectAllAgrDgitaErr:
    TrataErrRaise cstrCLASSE, "rsSelectStatusEnvDGITA"
End Function

Public Function rsSelectAllAgrDgita() As Recordset
    On Error GoTo rsSelectAllAgrDgitaErr
    
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim params As ADODB.Parameters

    ' Create connection and command objects
    Set cn = New ADODB.Connection
    Set cmd = New ADODB.Command
    
    ' Set connection properties and open
    cn.ConnectionString = GetConnString()
    cn.CursorLocation = adUseClient
    cn.ConnectionTimeout = 600
    cn.Open

    ' Set command properties
    With cmd
        Set .ActiveConnection = cn
        .CommandText = "dbo.usp_SelectAllAgrDGITA"
        .CommandType = adCmdStoredProc
        .CommandTimeout = 600
        Set params = .Parameters
    End With

    ' Execute command and set return value
    Set rs = cmd.Execute
    Set rsSelectAllAgrDgita = rs

    Exit Function

rsSelectAllAgrDgitaErr:
    TrataErrRaise cstrCLASSE, "rsSelectAllAgrDgita"
End Function

Public Function rsValIdContrato(ByVal cdbanco As String, ByVal cdbalcao As String, ByVal intIdCont As Double) As Recordset
    On Error GoTo rsSelectAllAgrDgitaErr
    
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim params As ADODB.Parameters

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
        .CommandText = "dbo.usp_SelectAgrDgitabyIdContrato"
        .CommandType = adCmdStoredProc
        Set params = .Parameters
    End With

    ' Define stored procedure params and append to command
    params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
    params.Append cmd.CreateParameter("@cdbanco", adVarChar, adParamInput, 4)
    params.Append cmd.CreateParameter("@cdbalcao", adVarChar, adParamInput, 4)
    params.Append cmd.CreateParameter("@nidentcontrato", adDouble, adParamInput, 0)
    
    ' Specify input parameter values
    params("@cdbanco") = cdbanco
    params("@cdbalcao") = cdbalcao
    params("@nidentcontrato") = intIdCont

    ' Execute command and set return value
    Set rs = cmd.Execute
    Set rsValIdContrato = rs

    Exit Function

rsSelectAllAgrDgitaErr:
    TrataErrRaise cstrCLASSE, "rsValIdContrato"
End Function

Public Function rsSelectAllDgitaComContrato(ByVal NseqFich As Integer) As Recordset
    On Error GoTo rsSelectAllAgrDgitaErr
    
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim params As ADODB.Parameters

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
        .CommandText = "dbo.usp_SelectAllAgrDGITAREc"
        .CommandType = adCmdStoredProc
        .CommandTimeout = 600
        Set params = .Parameters
    End With

    ' Define stored procedure params and append to command
    params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
    params.Append cmd.CreateParameter("@Numfich", adInteger, adParamInput, 0)

    ' Specify input parameter values
    params("@Numfich") = NseqFich

    ' Execute command and set return value
    Set rs = cmd.Execute
    Set rsSelectAllDgitaComContrato = rs

    Exit Function

rsSelectAllAgrDgitaErr:
    TrataErrRaise cstrCLASSE, "rsSelectAllDgitaComContrato"
End Function

Public Function rsSelectAllStatusCond() As Recordset
    On Error GoTo rsSelectAllAgrDgitaErr
    
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim params As ADODB.Parameters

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
        .CommandText = "dbo.usp_SelectAllTblStatusCond"
        .CommandType = adCmdStoredProc
        Set params = .Parameters
    End With

    ' Execute command and set return value
    Set rs = cmd.Execute
    Set rsSelectAllStatusCond = rs

    Exit Function

rsSelectAllAgrDgitaErr:
    TrataErrRaise cstrCLASSE, "rsSelectAllStatusCond"
End Function


