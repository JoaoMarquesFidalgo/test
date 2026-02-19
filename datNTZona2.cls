VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datNTZona"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "datNTZona"


Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property

Public Function rsSelect(strcdzona As String) As Recordset
100 Dim cn As ADODB.Connection
102 Dim cmd As ADODB.Command
104 Dim rs As ADODB.Recordset
106 Dim params As ADODB.Parameters
108 Dim param As ADODB.Parameter
110 Dim oContext As ObjectContext
112 On Error GoTo rsSelectErr
    '    Set oContext = GetObjectContext()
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
148     .CommandText = "dbo.usp_SelectTblZonaByKey"
150     .CommandType = adCmdStoredProc
152     Set params = .Parameters
154 End With

    ' Define stored procedure params and append to command.
160 params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
162 params.Append cmd.CreateParameter("@Zona", adVarChar, adParamInput, 6)

    ' Specify input parameter values
168 params("@Zona") = strcdzona

    ' Execute the command
174 Set rs = cmd.Execute


    ' Sproc Wizard Code Generation END -----------------------
182     Set rsSelect = rs
        
186     Exit Function
    
190 rsSelectErr:
        
194     TrataErrRaise cstrCLASSE, "rsSelect"
End Function

Public Function rsSelectAll() As Recordset
100   On Error GoTo SelectAllErr
102   Dim Conn As Connection
  
106   Set Conn = New Connection
108   Conn.Open GetConnString()
110   Set rsSelectAll = Conn.Execute("dbo.usp_SelectAllTblZona")
  
      
116   Exit Function
  
120 SelectAllErr:
      
124   TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function

