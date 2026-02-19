VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 2  'RequiresTransaction
END
Attribute VB_Name = "datWTDGITA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "datWTDGITA"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property


Public Function intInsert(ByVal strBanco As String, ByVal strBalcao As String, ByVal strContrato As String, _
                          ByVal intAnuidade As Integer, ByVal strCodPag As String, ByVal strMoeda As String, _
                          ByVal dblValor As Double, ByVal dtRecepcao As Date, ByVal intNseq As Integer, _
                          ByVal strStatus As String, ByVal strusername As String) As Integer
    ' Sproc Wizard Code Generation START ---------------------



180 On Error GoTo ErrorHandler


240 Dim cn As ADODB.Connection
260 Dim cmd As ADODB.Command
280 Dim params As ADODB.Parameters
300 Dim param As ADODB.Parameter

    
    ' Create connection and command objects
380 Set cn = New ADODB.Connection
400 Set cmd = New ADODB.Command

    ' Set connection properties and open
460 cn.ConnectionString = GetConnString()
480 cn.Open

    ' Set command properties
540 With cmd
560     Set .ActiveConnection = cn
580     .CommandText = "dbo.usp_InsertTblPagamento"
600     .CommandType = adCmdStoredProc
620     Set params = .Parameters
640 End With

    ' Define stored procedure params and append to command.
700 params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
720 params.Append cmd.CreateParameter("@cdBanco_1", adVarChar, adParamInput, 4)
740 params.Append cmd.CreateParameter("@cdBalcao_2", adVarChar, adParamInput, 4)
760 params.Append cmd.CreateParameter("@numContrato_3", adVarChar, adParamInput, 20)
780 params.Append cmd.CreateParameter("@periodo_4", adInteger, adParamInput, 0)
800 params.Append cmd.CreateParameter("@cdPag_5", adVarChar, adParamInput, 2)
820 params.Append cmd.CreateParameter("@cdmoeda_6", adVarChar, adParamInput, 3)
840 params.Append cmd.CreateParameter("@vlmovimento_7", adNumeric, adParamInput, 0)
860 params.Append cmd.CreateParameter("@dtrecepcao_8", adDBTimeStamp, adParamInput, 0)
880 params.Append cmd.CreateParameter("@numfichrecebido_9", adInteger, adParamInput, 0)
900 params.Append cmd.CreateParameter("@stpagamento_10", adVarChar, adParamInput, 1)
920 params.Append cmd.CreateParameter("@username_11", adVarChar, adParamInput, 32)

    ' Specify input parameter values
980 params("@cdBanco_1") = strBanco
1000 params("@cdBalcao_2") = strBalcao
1020 params("@numContrato_3") = strContrato
1040 params("@periodo_4") = intAnuidade
1060 params("@cdPag_5") = strCodPag
1080 params("@cdmoeda_6") = strMoeda
1100 params("@vlmovimento_7") = dblValor
1120 params("@dtrecepcao_8") = Format(dtRecepcao, "dd-mm-yyyy")
1140 params("@numfichrecebido_9") = intNseq
1160 params("@stpagamento_10") = strStatus
1180 params("@username_11") = strusername

     ' Execute the command
1240 cmd.Execute ', , adExecuteNoRecords

     ' Retrieve stored procedure return value and output parameters
1300 intInsert = params("RETURN_VALUE")

     ' Sproc Wizard Code Generation END -----------------------
1360     iiSetComplete
1380     Exit Function
    
1420 ErrorHandler:
1440     iiSetAbort

    
1500     TrataErrRaise cstrCLASSE, "intInsert"
End Function


Public Function booUpdateDgitaEnvio(ByVal dblIdSeq As Double, _
                                                        ByVal intNumFich As Integer, _
                                                        ByVal dtFichenvio As Date, _
                                                        ByVal dblIdContrato As Double, _
                                                        ByVal strusername As String) As Boolean

120 Dim cn As ADODB.Connection
140 Dim cmd As ADODB.Command
160 Dim params As ADODB.Parameters
180 Dim param As ADODB.Parameter

220 On Error GoTo ErrorHandler
        
260     booUpdateDgitaEnvio = False
    
        ' Create connection and command objects
320     Set cn = New ADODB.Connection
340     Set cmd = New ADODB.Command
    
        ' Set connection properties and open
400     cn.ConnectionString = GetConnString()
420     cn.Open
    
        ' Set command properties
480     With cmd
500         Set .ActiveConnection = cn
520         .CommandText = "dbo.usp_UpdateTblAgrDGITAEnvio"
540         .CommandType = adCmdStoredProc
560         Set params = .Parameters
580     End With
    
620     params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
640     params.Append cmd.CreateParameter("@intIdSeq", adDouble, adParamInput, 0)
660     params.Append cmd.CreateParameter("@intNumFich", adInteger, adParamInput, 0)
680     params.Append cmd.CreateParameter("@dtFich", adDBTimeStamp, adParamInput, 0)
700     params.Append cmd.CreateParameter("@IdContrato", adDouble, adParamInput, 0)
720     params.Append cmd.CreateParameter("@username", adVarChar, adParamInput, 32)
    
        ' Specify input parameter values
780     params("@intIdSeq") = dblIdSeq
800     params("@intNumFich") = intNumFich
820     params("@dtFich") = dtFichenvio
840     params("@IdContrato") = dblIdContrato
860     params("@username") = strusername
    
        ' Execute the command
920     cmd.Execute , , adExecuteNoRecords

960      booUpdateDgitaEnvio = True
980     iiSetComplete
1000     Exit Function
    
1040 ErrorHandler:
1060     iiSetAbort
    
1100     TrataErrRaise cstrCLASSE, "booUpdateDgitaEnvio"
       
End Function



Public Function booUpdateDgitaRecep(ByVal strCdbanco As String, _
                                                            ByVal strcdBalcao As String, _
                                                            ByVal intIdentContrato As Long, _
                                                            ByVal strNIF As String, _
                                                            ByVal intFichRec As Integer, _
                                                            ByVal dtFichRec As Date, _
                                                            ByVal strStatusNIF As String, _
                                                            ByVal in_userName As String) As Boolean
                                                            
120 Dim cn As ADODB.Connection
140 Dim cmd As ADODB.Command
160 Dim params As ADODB.Parameters
180 Dim param As ADODB.Parameter

220 On Error GoTo ErrorHandler
        
260     booUpdateDgitaRecep = False
    
300     Set cn = New ADODB.Connection
320     Set cmd = New ADODB.Command
    
360     cn.ConnectionString = GetConnString()
380     cn.Open
400     With cmd
420         Set .ActiveConnection = cn
440         .CommandText = "dbo.usp_UpdateTblAgrDGITARecep"
460         .CommandType = adCmdStoredProc
480         Set params = .Parameters
500     End With
    
540     params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
560     params.Append cmd.CreateParameter("@cdbanco", adVarChar, adParamInput, 4)
580     params.Append cmd.CreateParameter("@cdbalcao", adVarChar, adParamInput, 4)
600     params.Append cmd.CreateParameter("@nidentcontrato", adInteger, adParamInput, 0)
620     params.Append cmd.CreateParameter("@numfiscal", adVarChar, adParamInput, 9)
640     params.Append cmd.CreateParameter("@intNumFichRec", adInteger, adParamInput, 0)
660     params.Append cmd.CreateParameter("@dtFich", adDBTimeStamp, adParamInput, 0)
680     params.Append cmd.CreateParameter("@statusNIF", adVarChar, adParamInput, 50)
700     params.Append cmd.CreateParameter("@username", adVarChar, adParamInput, 32)
    
       
        ' Specify input parameter values
780     params("@cdbanco") = strCdbanco
800     params("@cdbalcao") = strcdBalcao
820     params("@nidentcontrato") = intIdentContrato
840     params("@numfiscal") = strNIF
860     params("@intNumFichRec") = intFichRec
880     params("@dtFich") = dtFichRec
900     params("@statusNIF") = strStatusNIF
920     params("@username") = in_userName
    
        ' Execute the command
980     cmd.Execute , , adExecuteNoRecords

1020      booUpdateDgitaRecep = True
1040     iiSetComplete
1060     Exit Function
    
1100 ErrorHandler:
1120     iiSetAbort
    
1160     TrataErrRaise cstrCLASSE, "booUpdateDgitaRecep"
       
End Function
