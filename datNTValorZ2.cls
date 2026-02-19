VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 2  'RequiresTransaction
END
Attribute VB_Name = "datNTValorZ"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "DatNTvalorZ"


Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property

'##################################################################################
'Função que verifica se o valor de Z está certo
'##################################################################################

Public Function booValorZ(ByVal dtmDataCeleb As Date, _
                          ByVal dblValorZ As Double) As Boolean

110   On Error GoTo booValorZErr
120     Dim adoConn As Connection
130     Dim adoCmd As ADODB.Command
140     Dim adoPrm As ADODB.Parameter
    
160     Set adoConn = New Connection
170     adoConn.Open GetConnString()
    
190     Set adoCmd = New ADODB.Command
    
210     With adoCmd
        
230         Set .ActiveConnection = adoConn
            
250         .CommandType = adCmdStoredProc
260         .CommandText = "dbo.usp_boovalorZ"
            
280         .Parameters.Append .CreateParameter("@dataContrato", adDBTimeStamp, adParamInput, 0)
        
300         Set adoPrm = .CreateParameter("@valorZ", adDecimal, adParamInput)
310             adoPrm.Precision = 5
320             adoPrm.NumericScale = 3
330         .Parameters.Append adoPrm
        
350         .Parameters.Append .CreateParameter("@resultado", adChar, adParamOutput, 1)
            
            
            
            .Parameters("@dataContrato") = dtmDataCeleb
            .Parameters("@valorZ") = dblValorZ
            
    
380         .Execute
    
400         If .Parameters("@resultado") = "S" Then
410             booValorZ = True
420         Else
430             booValorZ = False
440         End If
450     End With
    
        Set adoPrm = Nothing
        Set adoCmd = Nothing
        adoConn.Close
        Set adoConn = Nothing
        
    
470     iiSetComplete
480 Exit Function
  
500 booValorZErr:
510   iiSetAbort
520   TrataErrRaise cstrCLASSE, "booValorZ"
End Function

'##################################################################################
'Função que selecciona todos os registos da Tabela tblValorZ
'##################################################################################

Public Function rsSelectAll() As Recordset
100   On Error GoTo SelectAllValZErr
102   Dim Conn As Connection
  
106   Set Conn = New Connection
108   Conn.Open GetConnString()
110   Set rsSelectAll = Conn.Execute("dbo.usp_SelectAllTblValorZ")
  
      
116   Exit Function
  
120 SelectAllValZErr:
      
124   TrataErrRaise cstrCLASSE, "rsSelectAll"
End Function


