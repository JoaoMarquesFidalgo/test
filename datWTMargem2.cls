VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datWTMargem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'##################################################################################
'
'Classe Data da margem do Sistema
'
'Criada no dia 4/12/2000
'Por José Alves
'
'##################################################################################

Option Explicit

Private Const cstrCLASSE = "datWTMargem"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property



Public Function intUpdate(ByVal CdSistema As String, _
                          ByVal ValMinEuro As Double, _
                          ByVal ValMaxEuro As Double, _
                          ByVal strUserID As String) As Integer
                          
102   On Error GoTo UpdateMargemErr
'104   Dim strUsername As String
  
'108     strUsername = strGetUserNamebas()
  
          'Dim objectos
114     Dim adoConn As ADODB.Connection
116     Dim adoCmd As ADODB.Command
118     Dim adoPrm As ADODB.Parameter
        
        'Criar connection e command
124     Set adoConn = CreateObject("ADODB.Connection")
126     Set adoCmd = CreateObject("ADODB.Command")
    
        'Abrir connection
132     adoConn.Open GetConnString()
    
136     With adoCmd
    
140         Set .ActiveConnection = adoConn
        
144         .CommandType = adCmdStoredProc
146         .CommandText = "dbo.usp_EditTblSistema"

            'Parâmetros para a stored procedure
             'CdSistema
154         .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 32, CdSistema)
       
        
            'ValMaxEuro
172         Set adoPrm = .CreateParameter(, adDecimal, adParamInput, , ValMaxEuro)
174         adoPrm.Precision = 3
176         adoPrm.NumericScale = 2
178         .Parameters.Append adoPrm

            'ValMinEuro
160         Set adoPrm = .CreateParameter(, adDecimal, adParamInput, , ValMinEuro)
162         adoPrm.Precision = 3
164         adoPrm.NumericScale = 2
166         .Parameters.Append adoPrm
        
            'Campo chave do tipo char, varchar
184         .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 32, strUserID)
                
            'Executar a stored procedure
190         .Execute
        
194     End With
    
198   intUpdate = 0
200   iiSetComplete
202   Exit Function
  
206 UpdateMargemErr:
  
    '  iiSetAbort
212     TrataErrRaise cstrCLASSE, "intUpdate"
End Function

Public Function rsSelectMargem(ByVal CdSistema As String) As Recordset

102   On Error GoTo rsMargemDefaultErr
    '    Dim cn As ADODB.Connection
    '    Dim cmd As ADODB.Command
    '    Dim rs As ADODB.Recordset
    '    Dim params As ADODB.Parameters
    '    Dim param As ADODB.Parameter
    '
    '    ' Sproc Wizard Code Generation START ---------------------
    '
    '
    '    ' Create connection and command objects
    '    Set cn = New ADODB.Connection
    '    Set cmd = New ADODB.Command
    '
    '    ' Set connection properties and open
    '    cn.ConnectionString = GetConnString()
    '    cn.CursorLocation = adUseClient
    '    cn.Open
    '
    '    ' Set command properties
    '    With cmd
    '        Set .ActiveConnection = cn
    '        .CommandText = "dbo.usp_SelectTblSistemabyKey"
    '        .CommandType = adCmdStoredProc
    '        Set params = .Parameters
    '    End With
    '
    '    ' Define stored procedure params and append to command.
    '    params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
    '
    '    params.Append cmd.CreateParameter("@CdSist", adVarChar, adParamInput, 1)
    '
    '    ' Specify input parameter values
    '    params("@CdSist") = CdSistema

172   Dim Conn As Connection
174   Dim strSQL As String

178   strSQL = "dbo.usp_SelectTblSistemabyKey '" & CdSistema & "'"
180   Set Conn = New Connection
182   Conn.Open GetConnString()
184   Set rsSelectMargem = Conn.Execute(strSQL)
186   iiSetComplete
188   Exit Function

192 rsMargemDefaultErr:
194     iiSetAbort
196     TrataErrRaise cstrCLASSE, "rsSelectMargem"
End Function



Public Function rsSelectAll() As Recordset
100   On Error GoTo rsMargemDefaultErr
102   Dim Conn As Connection
  
106   Set Conn = New Connection
108   Conn.Open GetConnString()
110   Set rsSelectAll = Conn.Execute("dbo.usp_SelectAllTblSistema")

114   iiSetComplete
116   Exit Function

120 rsMargemDefaultErr:
122  iiSetAbort
124     TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function




