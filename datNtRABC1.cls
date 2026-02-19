VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNtRABC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "datNTRABC"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property


Public Function rsSelectIndCorrecao(ByVal intElemento As Integer, _
                                    ByVal dtmDataInicioAnuidade As Date) As Recordset

102 On Error GoTo ErrorHandler
    

    ' Sproc Wizard Code Generation START ---------------------

112 Dim cn As ADODB.Connection
114 Dim cmd As ADODB.Command
116 Dim rs As ADODB.Recordset
118 Dim params As ADODB.Parameters
122 On Error GoTo ErrorHandler
    
    ' Create connection and command objects
128 Set cn = New ADODB.Connection
130 Set cmd = New ADODB.Command

    ' Set connection properties and open
136 cn.ConnectionString = GetConnString()
138 cn.CursorLocation = adUseClient
140 cn.Open

    ' Set command properties
146 With cmd
148     Set .ActiveConnection = cn
150     .CommandText = "dbo.usp_SelectTblRABC_IndCorrecao"
152     .CommandType = adCmdStoredProc
154     Set params = .Parameters
156 End With

    ' Define stored procedure params and append to command.
162 params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
164 params.Append cmd.CreateParameter("@qtElemento_1", adInteger, adParamInput, 0)
166 params.Append cmd.CreateParameter("@dataInicioAnuidade", adDBTimeStamp, adParamInput)

    ' Specify input parameter values
172 params("@qtElemento_1") = intElemento
174 params("@dataInicioAnuidade") = dtmDataInicioAnuidade

    ' Execute the command
180 Set rs = cmd.Execute


    ' Sproc Wizard Code Generation END -----------------------

190     Set rsSelectIndCorrecao = rs
192     iiSetComplete
194     Exit Function
    
198 ErrorHandler:
200     iiSetAbort
202     TrataErrRaise cstrCLASSE, "rsSelectIndCorrecao"
    
End Function





Public Function rsSelectAll() As Recordset
100     On Error GoTo SelectAllErr
    
104     Dim Conn As Connection
106     Dim rs As Recordset
108     Dim strSQL As String
    
112     strSQL = "dbo.usp_SelectAllTblRABC"
114     Set Conn = New Connection
116     Conn.Open GetConnString()
118     Set rs = New Recordset
120     rs.CursorLocation = adUseClient
122     rs.CursorType = adOpenKeyset
124     rs.Open strSQL, Conn
    
128     Set rsSelectAll = rs
    
132     iiSetComplete

136     Exit Function

140 SelectAllErr:
    
144     iiSetAbort
    
148     TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function








'retorna o mesmo que rsSelectAll mas substitui datasfim null pela maior data possivel
Public Function rsSelectAllMDP() As Recordset
100     On Error GoTo SelectAllErr
    
104     Dim Conn As Connection
106     Dim rs As Recordset
108     Dim strSQL As String
    
112     strSQL = "dbo.usp_SelectAllTblRABC_MDP"
114     Set Conn = New Connection
116     Conn.Open GetConnString()
118     Set rs = New Recordset
120     rs.CursorLocation = adUseClient
122     rs.CursorType = adOpenKeyset
124     rs.Open strSQL, Conn
    
128     Set rsSelectAllMDP = rs
    
132     iiSetComplete

136     Exit Function

140 SelectAllErr:
    
144     iiSetAbort
    
148     TrataErrRaise cstrCLASSE, "rsSelectAllMDP"
End Function


