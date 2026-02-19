VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNTLogFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "RVB_UniqueId" ,"3B166301037F"
Option Explicit

Private Const cstrCLASSE = "datNTLogFile"

Public Property Let strConnectionString(ByVal vNewValue As String)
    mstrConnectionString = vNewValue
End Property

'##ModelId=3B1663020195
Public Function rsSelect(strfiletype As String) As Recordset
    On Error GoTo rsSelectErr

    Dim strSQL As String
    Dim Conn As Connection

    strSQL = "dbo.usp_SelectTblLogFile '" & strfiletype & "'"
    Set Conn = New Connection
    Conn.Open GetConnString()
    Set rsSelect = Conn.Execute(strSQL)

    Exit Function

rsSelectErr:
    TrataErrRaise cstrCLASSE, "rsSelect"
End Function

'##ModelId=3B16630201A9
Public Function dblNumSequencial(ByVal strfiletype As String, _
                                  Optional ByVal strFormatoNumero = "000") As Double
    On Error GoTo dblNumSequencialErr

    Dim rs As Recordset
    Dim Conn As Connection
    Dim strSQL As String

    Set rs = rsSelect(strfiletype)
    If (rs.EOF Or rs.BOF) Then
        dblNumSequencial = 1
    Else
        dblNumSequencial = rs(0).Value
    End If

    ' Para que é que isto serve?
    ' Resposta: os números sequenciais vão de 1 a 999
    ' Quando chega a 1000 deve voltar a 1
    ' Como para efeitos de BD guardamos o número todo,
    ' e para efeitos de ficheiro só os 3 últimos dígitos,
    ' não podemos permitir números acabados em 0
    If Right(CStr(dblNumSequencial), Len(strFormatoNumero)) = strFormatoNumero Then
        dblNumSequencial = dblNumSequencial + 1
    End If

    Exit Function

dblNumSequencialErr:
    TrataErrRaise cstrCLASSE, "dblNumSequencial"
End Function

' Retorna registo da tbllogfile dando o campo chaveficproc
Public Function rsSelectByChaveFicProc(ByVal dblchaveficproc As Double) As Recordset
    On Error GoTo rsSelectErr

    Dim strSQL As String
    Dim Conn As Connection

    strSQL = "dbo.usp_SelectTblLogFileByChaveFicProc " & dblchaveficproc
    Set Conn = New Connection
    Conn.Open GetConnString()
    Set rsSelectByChaveFicProc = Conn.Execute(strSQL)

    Exit Function

rsSelectErr:
    TrataErrRaise cstrCLASSE, "rsSelectByChaveFicProc"
End Function

' Seleciona os registos da tblLogfile inner join tblficheiro onde a situação=5
' No caso de 2ªs vias, vai selecionar os registos da tbllogfile com situacao = N
Public Function rsSelectTblLogFilebySituacao(ByVal strCdBanco As String, _
                                              Optional ByVal strSegundaVia As String = "N") As Recordset
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim params As ADODB.Parameters

    On Error GoTo ErrorHandler

    ' Sproc Wizard Code Generation START ---------------------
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
        .CommandText = "dbo.usp_SelectTblLogfileFichBySituacao"
        .CommandType = adCmdStoredProc
        Set params = .Parameters
    End With

    ' Define stored procedure params and append to command.
    params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
    params.Append cmd.CreateParameter("@cdbanco", adVarChar, adParamInput, 4)
    params.Append cmd.CreateParameter("@SegundaVia", adChar, adParamInput, 1)

    ' Specify input parameter values
    params("@cdbanco") = strCdBanco
    params("@SegundaVia") = strSegundaVia

    ' Execute the command
    Set rs = cmd.Execute

    ' Sproc Wizard Code Generation END -----------------------
    Set rsSelectTblLogFilebySituacao = rs

    iiSetComplete
    Exit Function

ErrorHandler:
    iiSetAbort
    TrataErrRaise cstrCLASSE, "rsSelectTblLogFilebySituacao"
End Function

' Seleciona os registos da tblLogfile por filetype, situação e banco
' (caso banco não preenchido, devolve todos)
Public Function rsSelectTblLogFilebyFiletypeSituacao(ByVal strfiletype As String, _
                                                      ByVal strCdBanco As String, _
                                                      ByVal strSituacao As String) As Recordset
    Dim cn As ADODB.Connection
    Dim cmd As ADODB.Command
    Dim rs As ADODB.Recordset
    Dim params As ADODB.Parameters

    On Error GoTo ErrorHandler

    ' Sproc Wizard Code Generation START ---------------------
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
        .CommandText = "dbo.usp_SelectTblLogFileByTypeSituacao"
        .CommandType = adCmdStoredProc
        Set params = .Parameters
    End With

    ' Define stored procedure params and append to command.
    params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
    params.Append cmd.CreateParameter("@filetype", adVarChar, adParamInput, 4)
    params.Append cmd.CreateParameter("@cdbanco", adVarChar, adParamInput, 4)
    params.Append cmd.CreateParameter("@Situacao", adVarChar, adParamInput, 1)

    ' Specify input parameter values
    params("@filetype") = strfiletype
    params("@cdbanco") = strCdBanco
    params("@Situacao") = strSituacao

    ' Execute the command
    Set rs = cmd.Execute

    ' Sproc Wizard Code Generation END -----------------------
    Set rsSelectTblLogFilebyFiletypeSituacao = rs

    iiSetComplete
    Exit Function

ErrorHandler:
    iiSetAbort
    TrataErrRaise cstrCLASSE, "rsSelectTblLogFilebyFiletypeSituacao"
End Function


