VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 2  'RequiresTransaction
END
Attribute VB_Name = "datWTLogFile"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "RVB_UniqueId" ,"3B16630302A5"
Option Explicit

Private Const cstrCLASSE = "datWTLogFile"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property


'##ModelId=3B1663030327
Public Function Insert(ByVal strFileType As String, _
                        ByVal iNSeqFile As Double, _
                        ByVal dtmDtIniPro As Date, _
                        ByVal dtmDtFimPro As Date, _
                        ByVal strSituacao As String, _
                        ByVal strUserID As String, _
               Optional ByVal dblChaveFicProc As Long = 0) As Long

120     On Error GoTo intInsertErr
    
   
        'Dim objectos
200     Dim adoConn As ADODB.Connection
220     Dim adoCmd As ADODB.Command
240     Dim adoPrm As ADODB.Parameter
        
        'Criar connection e command
300     Set adoConn = New ADODB.Connection
320     Set adoCmd = New ADODB.Command
    
        'Abrir connection
380     adoConn.Open GetConnString()
    
420     With adoCmd
    
460         Set .ActiveConnection = adoConn
        
500         .CommandType = adCmdStoredProc
520         .CommandText = "dbo.usp_InsertTblLogFile"

            'Parâmetros para a stored procedure
          
            '@ParametroChave
620         Set adoPrm = .CreateParameter(, adDecimal, adParamOutput)
640         adoPrm.Precision = 18
660         adoPrm.NumericScale = 0
680         .Parameters.Append adoPrm
        
            '@cdfile
740         .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 8, strFileType)
                
            '@nseqfile_2
800         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , iNSeqFile)

            '@dtinicioprocess_3
860         .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmDtIniPro)
        
            '@dtfimprocess_4
920         If dtmDtFimPro = VB_MENORDATAPOSSIVEL Then
940             .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , Null)
960         Else
980             .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmDtFimPro)
1000         End If
            
               '@situacao_5
1060         .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 1, strSituacao)
          
                'strUserID
1120         .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 32, strUserID)
                        
                'chaveFicProc
1180          If dblChaveFicProc = 0 Then
1200             .Parameters.Append .CreateParameter(, adInteger, adParamInput, , Null)
1220          Else
1240             .Parameters.Append .CreateParameter(, adInteger, adParamInput, , dblChaveFicProc)
1260          End If
                        
               'Executar a stored procedure
1320          .Execute
1340          Insert = .Parameters(0)

1380     End With

    
1440     iiSetComplete
1460     Exit Function

1500 intInsertErr:
    
1540     iiSetAbort

1580     TrataErrRaise cstrCLASSE, "Insert"
End Function




Public Function intUpdate(ByVal dblNumChaveAActualizar As Double, _
                          ByVal strFileType As String, _
                          ByVal iNSeqFile As Integer, _
                          ByVal dtmDtIniPro As Date, _
                          ByVal dtmDtFimPro As Date, _
                          ByVal strSituacao As String, _
                          ByVal strDtuser As String, _
                          ByVal dblNumChaveFicheiro As Double, _
                          ByVal lngContratosCertos As Long, _
                          ByVal lngContratosErrados As Long, _
                          ByVal lngUltNumProcessamento As Double, _
                          ByVal lngnumLinhasFicProcessado As Double) As Integer
                          
110    On Error GoTo intUpdateErr

  
          'Dim objectos
150  Dim adoConn As ADODB.Connection
160  Dim adoCmd As ADODB.Command
170  Dim adoPrm As ADODB.Parameter
        
        'Criar connection e command
200  Set adoConn = CreateObject("ADODB.Connection")
210  Set adoCmd = CreateObject("ADODB.Command")
    
        'Abrir connection
240  adoConn.Open GetConnString()
    
260  With adoCmd
    
280      Set .ActiveConnection = adoConn
        
300      .CommandType = adCmdStoredProc
310      .CommandText = "dbo.usp_UpdateTblLogFile"

            'Parâmetros para a stored procedure
            'dblNumChaveAActualizar
350      .Parameters.Append .CreateParameter(, adInteger, adParamInput, , dblNumChaveAActualizar)
        
            '@cdfile
380      .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 8, strFileType)
                
            '@nseqfile_2
410      .Parameters.Append .CreateParameter(, adInteger, adParamInput, , iNSeqFile)

            '@dtinicioprocess_3
440      .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmDtIniPro)
        
            '@dtfimprocess_4
470      .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmDtFimPro)
                
             ' @situacao_5
500      .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 1, strSituacao)
          
             ' strDtuser
530      .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 32, strDtuser)
            
            'chaveFicProc
560         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , dblNumChaveFicheiro)

            'contratosCertos
590      Set adoPrm = .CreateParameter(, adDecimal, adParamInput, , lngContratosCertos)
600      adoPrm.Precision = 18
610      adoPrm.NumericScale = 0
620      .Parameters.Append adoPrm

            'contratosErrados
650      Set adoPrm = .CreateParameter(, adDecimal, adParamInput, , lngContratosErrados)
660      adoPrm.Precision = 18
670      adoPrm.NumericScale = 0
680      .Parameters.Append adoPrm
         
         
          'UltNumProcessamento
720       .Parameters.Append .CreateParameter(, adInteger, adParamInput, , lngUltNumProcessamento)
         
         'lngnumLinhasFicProcessado
750       .Parameters.Append .CreateParameter(, adInteger, adParamInput, , lngnumLinhasFicProcessado)
        

            'Executar a stored procedure
790      .Execute
        
810  End With
    
830    intUpdate = 0
840    iiSetComplete
850    Exit Function
  
870 intUpdateErr:
  
    '  iiSetAbort
900  TrataErrRaise cstrCLASSE, "intUpdate"
End Function











'update na tabela ficheiro à última chave processada (da tabela temporaria)
Public Sub UpdateCertosErrados(ByVal lngChave As Long, _
                             ByVal lngNumContratosCertosAIncrementar As Long, _
                    Optional ByVal lngNumContratosErradosAIncrementar As Long = 0)
    
1010     On Error GoTo UpdateDtBulkErr

         'Dim objectos
1040     Dim adoConn As ADODB.Connection
1050     Dim adoCmd As ADODB.Command
1060     Dim adoPrm As ADODB.Parameter
        
         'Criar connection e command
1090     Set adoConn = CreateObject("ADODB.Connection")
1100     Set adoCmd = CreateObject("ADODB.Command")
    
         'Abrir connection
1130     adoConn.Open GetConnString()
    
1150     With adoCmd
    
1170         Set .ActiveConnection = adoConn
        
1190         .CommandType = adCmdStoredProc
1200         .CommandText = "dbo.usp_UpdateTblLogFileCertosErrados"

             'Parâmetros para a stored procedure
            
             'chave
1250         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , lngChave)
            
             'Incrementar o número de contratos certos
1380         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , lngNumContratosCertosAIncrementar)
            
             'Incrementar o número de contratos errados
1410         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , lngNumContratosErradosAIncrementar)
            
            
              'Executar a stored procedure
1450          .Execute

1470     End With


1500     iiSetComplete
    
1520     Exit Sub
    
1540 UpdateDtBulkErr:
1550     iiSetAbort
    
1570       TrataErrRaise cstrCLASSE, "UpdateCertosErrados"
End Sub









'update na tabela ficheiro à última chave processada (da tabela temporaria)
Public Sub UpdateUltChaveProcessadaDtBulk(ByVal lngChave As Long, _
                                          ByVal UltChaveProcessada As Long, _
                                          ByVal ultNumProcessamento As Double, _
                                          ByVal strUltContratoComErro As String, _
                                          ByVal lngNumContratosCertosAIncrementar As Long, _
                                 Optional ByVal lngNumContratosErradosAIncrementar As Long = 0)
    
1010     On Error GoTo UpdateDtBulkErr

         'Dim objectos
1040     Dim adoConn As ADODB.Connection
1050     Dim adoCmd As ADODB.Command
1060     Dim adoPrm As ADODB.Parameter
        
         'Criar connection e command
1090     Set adoConn = CreateObject("ADODB.Connection")
1100     Set adoCmd = CreateObject("ADODB.Command")
    
         'Abrir connection
1130     adoConn.Open GetConnString()
    
1150     With adoCmd
    
1170         Set .ActiveConnection = adoConn
        
1190         .CommandType = adCmdStoredProc
1200         .CommandText = "dbo.usp_UpdateTblLogFileUltChaveProcessada"

             'Parâmetros para a stored procedure
            
             'chave
1250         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , lngChave)
            
             'Ultima chave processada
1280         Set adoPrm = .CreateParameter(, adDecimal, adParamInput)
1290         adoPrm.Precision = 18
1300         adoPrm.NumericScale = 0
1310         adoPrm.Value = UltChaveProcessada
1320         .Parameters.Append adoPrm

             'UltNumtransaccao
1350         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , ultNumProcessamento)
            
             'UltContratoComErro
1360         .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 28, strUltContratoComErro)
            
             'Incrementar o número de contratos certos
1380         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , lngNumContratosCertosAIncrementar)
            
             'Incrementar o número de contratos errados
1410         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , lngNumContratosErradosAIncrementar)
            
            
              'Executar a stored procedure
1450          .Execute

1470     End With


1500     iiSetComplete
    
1520     Exit Sub
    
1540 UpdateDtBulkErr:
1550     iiSetAbort
    
1570       TrataErrRaise cstrCLASSE, "UpdateUltChaveProcessadaDtBulk"
End Sub



Public Function booUpdateLogfileSituacaoByChave(ByVal Chave As Long, _
                                                ByVal strSituacao As String) As Boolean

120 Dim cn As ADODB.Connection
140 Dim cmd As ADODB.Command
160 Dim params As ADODB.Parameters
180 Dim param As ADODB.Parameter

220 On Error GoTo ErrorHandler
        
260     booUpdateLogfileSituacaoByChave = False
    
        ' Create connection and command objects
320     Set cn = New ADODB.Connection
340     Set cmd = New ADODB.Command
    
        ' Set connection properties and open
400     cn.ConnectionString = GetConnString()
420     cn.Open
    
        ' Set command properties
480     With cmd
500         Set .ActiveConnection = cn
520         .CommandText = "usp_UpdateTblLogFileSituacaoByChave"
540         .CommandType = adCmdStoredProc
560         Set params = .Parameters
580     End With
    
620     params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
640     params.Append cmd.CreateParameter("@chaveAActualizar", adDouble, adParamInput, 0)
720     params.Append cmd.CreateParameter("@situacao", adVarChar, adParamInput, 1)
    
        ' Specify input parameter values
780     params("@chaveAActualizar") = Chave
800     params("@situacao") = strSituacao
    
        ' Execute the command
920     cmd.Execute , , adExecuteNoRecords

960      booUpdateLogfileSituacaoByChave = True
980     iiSetComplete
1000     Exit Function
    
1040 ErrorHandler:
1060     iiSetAbort
    
1100     TrataErrRaise cstrCLASSE, "booUpdateLogfileSituacaoByChave"
       
End Function

