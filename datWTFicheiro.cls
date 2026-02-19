VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 2  'RequiresTransaction
END
Attribute VB_Name = "datWTFicheiro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "RVB_UniqueId" ,"378BCE5C02C5"
Option Explicit

Private Const cstrCLASSE = "datWTFicheiro"

Public Property Let strConnectionString(ByVal vNewValue As String)
10     mstrConnectionString = vNewValue
End Property


'Insere na tabela de ficheiros um registo referente ao ficheiro processado
Public Function Insert(ByVal strCdFile As String, _
                          ByVal strCdbanco As String, _
                          ByVal dtmDtCria As Date, _
                          ByVal dtmDtProc As Date, _
                          ByVal strusername As String, _
                          ByVal intNumSequencia As Double, _
                          ByVal intAnoMes As Double, _
                          ByVal dtmDataRecepcao As Date, _
                 Optional ByVal strPath As String = "", _
                 Optional ByVal dtmIniValEst As Date = VB_MENORDATAPOSSIVEL, _
                 Optional ByVal dtmFimValEst As Date = VB_MENORDATAPOSSIVEL, _
                 Optional ByVal lngNumRegistos As Long = 0, _
                 Optional ByVal strEstOK As String = "", _
                 Optional ByVal dtmFimProcessamento As Date = VB_MENORDATAPOSSIVEL, _
                 Optional ByVal strSituacao As String = "") As Long
    
20     On Error GoTo intInsertErr

       'Dim objectos
50     Dim adoConn As ADODB.Connection
60     Dim adoCmd As ADODB.Command
70     Dim adoPrm As ADODB.Parameter
        
       'Criar connection e command
100     Set adoConn = CreateObject("ADODB.Connection")
110     Set adoCmd = CreateObject("ADODB.Command")
    
        'Abrir connection
140     adoConn.Open GetConnString()
    
160     With adoCmd
    
180         Set .ActiveConnection = adoConn
        
200         .CommandType = adCmdStoredProc
210         .CommandText = "dbo.usp_InsertTblFicheiro"

            'Parâmetros para a stored procedure
          
            '@ParametroChave
260         Set adoPrm = .CreateParameter(, adDecimal, adParamOutput)
270         adoPrm.Precision = 18
280         adoPrm.NumericScale = 0
290         .Parameters.Append adoPrm
        
            '@cdfile
320         .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 4, strCdFile)
                
            ' @cdbanco
350         .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 4, strCdbanco)
        
            '@dtprocIC
380         If dtmDtCria < VB_MENORDATAPOSSIVEL Then
390             dtmDtCria = VB_MENORDATAPOSSIVEL
400         End If
410         .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmDtCria)

        
            '@dtproc
450         .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmDtProc)
        
        
            '@dtrecepcao
490         .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmDataRecepcao)
           
            
            ' @username
530         .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 32, strusername)
        
            '@numseq
560         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , intNumSequencia)
       
           '@anomes
590         .Parameters.Append .CreateParameter(, adInteger, adParamInput, , intAnoMes)
       
           '@path
620         .Parameters.Append .CreateParameter(, adVarChar, adParamInput, 255, strPath)
 
            'dtmIniValEst
650         .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmIniValEst)
 
            'dtmFimValEst
680         .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmFimValEst)
             
            'lngNumRegistos
710         Set adoPrm = .CreateParameter(, adDecimal, adParamInput)
720         adoPrm.Precision = 18
730         adoPrm.NumericScale = 0
740         adoPrm.Value = lngNumRegistos
750         .Parameters.Append adoPrm

            'strEstOK
780         .Parameters.Append .CreateParameter(, adChar, adParamInput, 1, strEstOK)
            
            
            'dtmFimProcessamento
820         If dtmFimProcessamento = VB_MENORDATAPOSSIVEL Then
830             .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , Null)
840         Else
850             .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmFimProcessamento)
860         End If
            
            
            'strSituação
870         .Parameters.Append .CreateParameter(, adChar, adParamInput, 1, strSituacao)
                        
            'Executar a stored procedure
900          .Execute
910          Insert = .Parameters(0)

930     End With


960     iiSetComplete
    
980     Exit Function
    
1000 intInsertErr:
1010     iiSetAbort
    
1030       TrataErrRaise cstrCLASSE, "Insert"
End Function




'update às datas de inicio e fim de bulk
Public Sub UpdateDtBulk(ByVal lngChave As Long, _
                                ByVal dtmIniBulk As Date, _
                                ByVal dtmFimBulk As Date)
    
20     On Error GoTo UpdateDtBulkErr

       'Dim objectos
50     Dim adoConn As ADODB.Connection
60     Dim adoCmd As ADODB.Command
70     Dim adoPrm As ADODB.Parameter
        
       'Criar connection e command
100     Set adoConn = CreateObject("ADODB.Connection")
110     Set adoCmd = CreateObject("ADODB.Command")
    
        'Abrir connection
140     adoConn.Open GetConnString()
    
160     With adoCmd
    
180         Set .ActiveConnection = adoConn
        
200         .CommandType = adCmdStoredProc
210         .CommandText = "dbo.usp_UpdateTblFicheiroDtBulk"

            'Parâmetros para a stored procedure
            
            'chave
260         Set adoPrm = .CreateParameter(, adDecimal, adParamInput)
270         adoPrm.Precision = 18
280         adoPrm.NumericScale = 0
290         adoPrm.Value = lngChave
300         .Parameters.Append adoPrm

            
            
            'dtini
350         If dtmIniBulk = 0 Then
360             .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , Null)
370         Else
380             .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmIniBulk)
390         End If

            'dtFim
420         If dtmFimBulk = 0 Then
430             .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , Null)
440         Else
            
460             .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtmFimBulk)
470         End If

            
            'Executar a stored procedure
510          .Execute

530     End With


560     iiSetComplete
    
580     Exit Sub
    
600 UpdateDtBulkErr:
610     iiSetAbort
    
630       TrataErrRaise cstrCLASSE, "UpdateDtBulk"
End Sub







'update às datas de inicio e fim de bulk
Public Sub UpdateDtFimProcessamento(ByVal lngChave As Long, _
                                    ByVal dtFimProcessamento As Date)
    
20     On Error GoTo UpdateDtBulkErr

       'Dim objectos
50     Dim adoConn As ADODB.Connection
60     Dim adoCmd As ADODB.Command
70     Dim adoPrm As ADODB.Parameter
        
       'Criar connection e command
100     Set adoConn = CreateObject("ADODB.Connection")
110     Set adoCmd = CreateObject("ADODB.Command")
    
        'Abrir connection
140     adoConn.Open GetConnString()
    
160     With adoCmd
    
180         Set .ActiveConnection = adoConn
        
200         .CommandType = adCmdStoredProc
210         .CommandText = "dbo.usp_UpdateTblFicheiroDtFimProc"

            'Parâmetros para a stored procedure
            
            'chave
260         Set adoPrm = .CreateParameter(, adDecimal, adParamInput)
270         adoPrm.Precision = 18
280         adoPrm.NumericScale = 0
290         adoPrm.Value = lngChave
300         .Parameters.Append adoPrm
            
            'dtfim
330         .Parameters.Append .CreateParameter(, adDBTimeStamp, adParamInput, , dtFimProcessamento)


            
            'Executar a stored procedure
380          .Execute

400     End With


430     iiSetComplete
    
450     Exit Sub
    
470 UpdateDtBulkErr:
480     iiSetAbort
    
500       TrataErrRaise cstrCLASSE, "UpdateDtFimProcessamento"
End Sub



Public Function intUpdateSituacaoEnviadoDGITA(ByVal MaxChaveTblFicheiro As Long) As Integer
                          
20     On Error GoTo intUpdateErr

  
             'Dim objectos
60   Dim adoConn As ADODB.Connection
70   Dim adoCmd As ADODB.Command
80   Dim adoPrm As ADODB.Parameter
        
            'Criar connection e command
110   Set adoConn = CreateObject("ADODB.Connection")
120   Set adoCmd = CreateObject("ADODB.Command")
    
            'Abrir connection
150   adoConn.Open GetConnString()
    
170   With adoCmd
    
190       Set .ActiveConnection = adoConn
        
210       .CommandType = adCmdStoredProc
220       .CommandText = "dbo.usp_UpdateTblFicheiroSituacaoEnviadoDGITA"

                'Parâmetros para a stored procedure
           
          'chave maxima da tblFicheiro
270       .Parameters.Append .CreateParameter(, adInteger, adParamInput, , MaxChaveTblFicheiro)
          

320       .Execute
        
340   End With
    
360     intUpdateSituacaoEnviadoDGITA = 0
370     iiSetComplete
380     Exit Function
  
400 intUpdateErr:
  
        '  iiSetAbort
430   TrataErrRaise cstrCLASSE, "intUpdateSituacaoEnviadoDGITA"
End Function


Public Function booUpdatetblFicheiroSituacaoFIM(ByVal Chave As Long) As Boolean

120 Dim cn As ADODB.Connection
140 Dim cmd As ADODB.Command
160 Dim params As ADODB.Parameters
180 Dim param As ADODB.Parameter

220 On Error GoTo ErrorHandler
        
260     booUpdatetblFicheiroSituacaoFIM = False
    
        ' Create connection and command objects
320     Set cn = New ADODB.Connection
340     Set cmd = New ADODB.Command
    
        ' Set connection properties and open
400     cn.ConnectionString = GetConnString()
420     cn.Open
    
        ' Set command properties
480     With cmd
500         Set .ActiveConnection = cn
520         .CommandText = "dbo.usp_UpdateTblFicheiroSituacaoFim"
540         .CommandType = adCmdStoredProc
560         Set params = .Parameters
580     End With
    
620     params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
640     params.Append cmd.CreateParameter("@chave", adDouble, adParamInput, 0)
    
        ' Specify input parameter values
780     params("@chave") = Chave
    
        ' Execute the command
920     cmd.Execute , , adExecuteNoRecords

960      booUpdatetblFicheiroSituacaoFIM = True
980     iiSetComplete
1000     Exit Function
    
1040 ErrorHandler:
1060     iiSetAbort
    
1100     TrataErrRaise cstrCLASSE, "booUpdatetblFicheiroSituacaoFIM"
       
End Function




Public Function booUpdatetblFicheiroSituacao(ByVal Chave As Long, _
                                             ByVal strSituacao As String) As Boolean

120 Dim cn As ADODB.Connection
140 Dim cmd As ADODB.Command
160 Dim params As ADODB.Parameters
180 Dim param As ADODB.Parameter

220 On Error GoTo ErrorHandler
        
260     booUpdatetblFicheiroSituacao = False
    
        ' Create connection and command objects
320     Set cn = New ADODB.Connection
340     Set cmd = New ADODB.Command
    
        ' Set connection properties and open
400     cn.ConnectionString = GetConnString()
420     cn.Open
    
        ' Set command properties
480     With cmd
500         Set .ActiveConnection = cn
520         .CommandText = "usp_UpdateTblFicheiroSituacao"
540         .CommandType = adCmdStoredProc
560         Set params = .Parameters
580     End With
    
620     params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
640     params.Append cmd.CreateParameter("@chave", adDouble, adParamInput, 0)
720     params.Append cmd.CreateParameter("@Situacao", adVarChar, adParamInput, 1)
    
        ' Specify input parameter values
780     params("@chave") = Chave
800     params("@Situacao") = strSituacao
    
        ' Execute the command
920     cmd.Execute , , adExecuteNoRecords

960      booUpdatetblFicheiroSituacao = True
980     iiSetComplete
1000     Exit Function
    
1040 ErrorHandler:
1060     iiSetAbort
    
1100     TrataErrRaise cstrCLASSE, "booUpdatetblFicheiroSituacao"
       
End Function

'Dando a chave de um CBCB, vai actualizar todos os registos na tbFicheiro respeitantes
'aos TDAG que foram no CBCB
Public Function booUpdateTblFicheiroTratadoByCBCB(ByVal ChaveCBCB As Long) As Boolean
                                                
1010 Dim cn As ADODB.Connection
1020 Dim cmd As ADODB.Command
1030 Dim params As ADODB.Parameters
1040 Dim param As ADODB.Parameter

1080 On Error GoTo ErrorHandler
    
    
     ' Sproc Wizard Code Generation START ---------------------


     ' Create connection and command objects
1150 Set cn = New ADODB.Connection
1160 Set cmd = New ADODB.Command

     ' Set connection properties and open
1190 cn.ConnectionString = GetConnString()
1200 cn.Open

     ' Set command properties
1230 With cmd
1240     Set .ActiveConnection = cn
1250     .CommandText = "dbo.usp_UpdateTblFicheiroTratadoByCBCB"
1260     .CommandType = adCmdStoredProc
1270     Set params = .Parameters
1280 End With

     ' Define stored procedure params and append to command.
1310 params.Append cmd.CreateParameter("@chave", adInteger, adParamInput, , ChaveCBCB)

        
     ' Specify input parameter values
     ' Execute the command
1380 cmd.Execute , , adExecuteNoRecords


        
     ' Sproc Wizard Code Generation END -----------------------

1440     iiSetComplete
1450     booUpdateTblFicheiroTratadoByCBCB = True
    
1470     Exit Function
    
1490 ErrorHandler:

1510     booUpdateTblFicheiroTratadoByCBCB = False
1520     iiSetAbort
    
1540     TrataErrRaise cstrCLASSE, "booUpdateTblFicheiroTratadoByCBCB"
End Function

Public Function dblSelectContadoresNextFileNumber(ByVal strTipoFicheiro As String) As Double

100     On Error GoTo intSelectLastFileErr

106     Dim Conn As Connection
108     Dim Comm As Command

112     Set Conn = New Connection
114     Set Comm = New Command

118     Conn.Open GetConnString()

122     Set Comm.ActiveConnection = Conn
124     Comm.CommandText = "dbo.usp_SelectTblContadoresNextNumber"
126     Comm.CommandType = adCmdStoredProc
128     Comm.Parameters.Append Comm.CreateParameter("NumeroSequencial", adInteger, adParamOutput)
132     Comm.Parameters.Append Comm.CreateParameter("strTipoFicheiro", adVarChar, adParamInput, 20, strTipoFicheiro)
134     Comm.Execute

138     dblSelectContadoresNextFileNumber = Comm("NumeroSequencial")

        iiSetComplete
        
146     Exit Function

150 intSelectLastFileErr:

            iiSetAbort

158       TrataErrRaise cstrCLASSE, "dblSelectContadoresNextFileNumber"
End Function


