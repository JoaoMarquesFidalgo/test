VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNTTRCB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "datNTTRCB"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property


'##################################################################################
'Função que selecciona um registo da Tabela tblTRRCB
'##################################################################################

Public Function rsSelect(ByVal dtmDtinicio As Date) As Recordset

102 Dim cn As ADODB.Connection
104 Dim cmd As ADODB.Command
106 Dim rs As ADODB.Recordset
108 Dim params As ADODB.Parameters
110 Dim param As ADODB.Parameter

114   On Error GoTo SelectTRCBErr
  
    ' Sproc Wizard Code Generation START ---------------------


    ' Create connection and command objects
126 Set cn = New ADODB.Connection
128 Set cmd = New ADODB.Command

    ' Set connection properties and open
134 cn.ConnectionString = GetConnString()
136 cn.CursorLocation = adUseClient
138 cn.Open

    ' Set command properties
144 With cmd
146     Set .ActiveConnection = cn
148     .CommandText = "dbo.usp_SelectTblTRCB"
150     .CommandType = adCmdStoredProc
152     Set params = .Parameters
154 End With

    ' Define stored procedure params and append to command.
160 params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
162 params.Append cmd.CreateParameter("@dateInt", adDBTimeStamp, adParamInput)

    ' Specify input parameter values
168 params("@dateInt") = dtmDtinicio

    ' Execute the command
174 Set rs = cmd.Execute
176 Set rsSelect = rs

    ' Sproc Wizard Code Generation END -----------------------
182   iiSetComplete
  
186   Exit Function
  
190 SelectTRCBErr:

194     iiSetAbort
196     TrataErrRaise cstrCLASSE, "rsSelect"
End Function

'##################################################################################
'Função que selecciona todos os registos da Tabela tblTRRCB
'##################################################################################

Public Function rsSelectAll() As Recordset
100   On Error GoTo SelectAllTRCBErr
102   Dim Conn As Connection
  
106   Set Conn = New Connection
108   Conn.Open GetConnString()
110   Set rsSelectAll = Conn.Execute("dbo.usp_SelectAllTblTRCB")
  
      
116   Exit Function
  
120 SelectAllTRCBErr:
      
124   TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function

