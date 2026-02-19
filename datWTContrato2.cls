VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 2  'RequiresTransaction
END
Attribute VB_Name = "datWTContrato"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const cstrCLASSE = "datWTContrato"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property


Public Function booInsertContrato(ByVal strBanco As String, ByVal strBalcao As String, _
                                  ByVal strContrato As String, ByVal strFase As String, _
                                  ByVal strFinalidade As String, ByVal dtDataForma As Date, _
                                  ByVal dblMontante As Double, ByVal strZona As String, _
                                  ByVal strStatus As String, _
                                  ByVal strSistema As String, ByVal strRegime As String, _
                                  ByVal strClasse As String, ByVal dtFim As Date, _
                                  ByVal strPeriodicidade As String, ByVal dtValJust As Date, _
                                  ByVal strBanco_ant As String, ByVal strBalcao_ant As String, _
                                  ByVal strContrato_ant As String, ByVal dtFormaInicial As Date, _
                                  ByVal dtFormaCorrigida As Date, _
                                  ByVal strusername As String, ByVal bytCdFaseCalculo, _
                                  ByVal dblNumProcessamento As Double, _
                                  ByVal dtEntradaSistema As Date, ByVal strSituacao As String, _
                                  ByVal intAnuidadePassagemV As Integer, _
                                  ByVal dblValorZ As Double, _
                                  ByVal intAnuidadeCorrente As Double, _
                                  ByVal strPenalizacao50Anos As String, _
                                  ByVal bytSituacaoEmprego As Byte, _
                                  ByRef objXMLContrato As schXML.schxmlContrato)

1010 Dim cn As ADODB.Connection
1020 Dim cmd As ADODB.Command
1030 Dim params As ADODB.Parameters
1040 Dim param As New ADODB.Parameter

1060 On Error GoTo ErrorHandler

     ' Sproc Wizard Code Generation START ---------------------
     ' Create connection and command objects
1100 Set cn = New ADODB.Connection
1110 Set cmd = New ADODB.Command


     ' Set connection properties and open
1150 cn.ConnectionString = GetConnString()
1160 cn.Open

     ' Set command properties
1190 With cmd
1200     Set .ActiveConnection = cn
1210     .CommandText = "dbo.usp_insertTblContrato"
1220     .CommandType = adCmdStoredProc
1230     Set params = .Parameters
1240 End With
     '

     ' Define stored procedure params and append to command.
     'params.Append cmd.CreateParameter("@RETURN_VALUE", adInteger, adParamReturnValue, 0)
1290 With params
1300     .Append cmd.CreateParameter("@cdBanco_1", adVarChar, adParamInput, 4)
1310     .Append cmd.CreateParameter("@cdBalcao_2", adVarChar, adParamInput, 4)
1320     .Append cmd.CreateParameter("@numContrato_3", adVarChar, adParamInput, 20)
1330     .Append cmd.CreateParameter("@cdfinalidade_4", adVarChar, adParamInput, 2)
1340     .Append cmd.CreateParameter("@dtforma_actual_5", adDBTimeStamp, adParamInput, 0)
         '.Append cmd.CreateParameter("@vlemprestimo_6", adNumeric, adParamInput, 0)
         'Parâmetro do tipo decimal
1370     Set param = cmd.CreateParameter("@vlemprestimo_6", adDecimal, adParamInput)
1380         param.Precision = 17
1390         param.NumericScale = 2
1400     .Append param
1410     .Append cmd.CreateParameter("@cdzona_7", adVarChar, adParamInput, 2)
1420     .Append cmd.CreateParameter("@cdBanco_ant_8", adVarChar, adParamInput, 4)
1430     .Append cmd.CreateParameter("@cdBalcao_ant_9", adVarChar, adParamInput, 4)
1440     .Append cmd.CreateParameter("@numContrato_ant_10", adVarChar, adParamInput, 20)
1450     .Append cmd.CreateParameter("@dtforma_inicial_11", adDBTimeStamp, adParamInput, 0)
1460     .Append cmd.CreateParameter("@dtformacorrigida", adDBTimeStamp, adParamInput, 0)
1470     .Append cmd.CreateParameter("@cdfasecalculo_12", adTinyInt, adParamInput, 0)
1480     .Append cmd.CreateParameter("@dtfim_13", adDBTimeStamp, adParamInput, 0)
1490     .Append cmd.CreateParameter("@dtvaljust_14", adDBTimeStamp, adParamInput, 0)
1500     .Append cmd.CreateParameter("@cdregime_15", adTinyInt, adParamInput, 0)
1510     .Append cmd.CreateParameter("@clbonifica_16", adTinyInt, adParamInput, 0)
1520     .Append cmd.CreateParameter("@cdsistema_17", adTinyInt, adParamInput, 0)
1530     .Append cmd.CreateParameter("@periodicidade_18", adVarChar, adParamInput, 1)
1540     .Append cmd.CreateParameter("@stcontrato_19", adVarChar, adParamInput, 255)
1550     .Append cmd.CreateParameter("@tcdfase_22", adTinyInt, adParamInput, 0)
1560     .Append cmd.CreateParameter("@numProcessamento_31", adInteger, adParamInput, 0)
1570     .Append cmd.CreateParameter("@username_32", adVarChar, adParamInput, 10)
1580     .Append cmd.CreateParameter("@dtEntradaSistema", adDBTimeStamp, adParamInput, 0)
1590     .Append cmd.CreateParameter("@Situacao", adVarChar, adParamInput, 1)
1600     .Append cmd.CreateParameter("@anuidadeV", adTinyInt, adParamInput, 0)
1610     Set param = cmd.CreateParameter("@valorZ", adDecimal, adParamInput)
1620             param.Precision = 5
1630             param.NumericScale = 3
1640     .Append param
1650     .Append cmd.CreateParameter("@intAnuidadeCorrente", adInteger, adParamInput, 0)
1660     .Append cmd.CreateParameter("@penalizacao50anos", adChar, adParamInput, 1)
1665     .Append cmd.CreateParameter("@situacaoEmprego", adTinyInt, adParamInput, 1)

1670 End With

     ' Specify input parameter values
1700 params("@cdBanco_1") = strBanco
1710 params("@cdBalcao_2") = strBalcao
1720 params("@numContrato_3") = strContrato
1730 params("@cdfinalidade_4") = strFinalidade
1740 params("@dtforma_actual_5") = dtDataForma
1750 params("@vlemprestimo_6") = dblMontante
1760 params("@cdzona_7") = strZona
1770 params("@cdBanco_ant_8") = strBanco_ant
1780 params("@cdBalcao_ant_9") = strBalcao_ant
1790 params("@numContrato_ant_10") = strContrato_ant
1800 params("@dtforma_inicial_11") = dtFormaInicial
1810 params("@dtformacorrigida") = dtFormaCorrigida
1820 params("@cdfasecalculo_12") = bytCdFaseCalculo
1830 params("@dtfim_13") = dtFim
1840 params("@dtvaljust_14") = dtValJust
1850 params("@cdregime_15") = strRegime
1860 If Trim(strClasse) = "" Or Not (IsNumeric(strClasse)) Then
1870     params("@clbonifica_16") = 0
1880 Else
1890     params("@clbonifica_16") = strClasse
1900 End If
1910 params("@cdsistema_17") = strSistema
1920 params("@periodicidade_18") = strPeriodicidade
1930 params("@stcontrato_19") = strStatus
1940 params("@tcdfase_22") = strFase
1950 params("@numProcessamento_31") = dblNumProcessamento
1960 params("@username_32") = strusername
1970 params("@dtEntradaSistema") = dtEntradaSistema
1980 params("@Situacao") = strSituacao
1990 params("@anuidadeV") = intAnuidadePassagemV
2000 params("@valorZ") = dblValorZ
2010 params("@intAnuidadeCorrente") = intAnuidadeCorrente
2020 params("@penalizacao50anos") = strPenalizacao50Anos
2030 params("@situacaoEmprego") = bytSituacaoEmprego

     ' Execute the command
2040 cmd.Execute , , adExecuteNoRecords
        
        
2550     booInsertContrato = True
2560     iiSetComplete


2590 cn.Close

2610 Set param = Nothing
2620 Set params = Nothing
2630 Set cmd = Nothing
2640 Set cn = Nothing

2660     Exit Function
    
2680 ErrorHandler:
2690   booInsertContrato = False
2700     iiSetAbort
    
    
2730     TrataErrRaise cstrCLASSE, "booInsertContrato"
End Function


Public Function booUpdateAlteraveis(ByVal strBanco As String, _
                                    ByVal strBalcao As String, _
                                    ByVal strContrato As String, _
                                    ByVal strRegime As String, _
                                    ByVal dtmDtTermo As Date, _
                                    ByVal strPeriodicidade As String, _
                                    ByVal strClasse As String, _
                                    ByVal strSistema As String, _
                                    ByVal strFase As String, _
                                    ByVal strusername As String, _
                                    ByVal dblCapitalCalcIni As Double, _
                                    ByVal dblBonifAcumCalcIni As Double, _
                                    ByVal dtmDataCalcIni As Date, _
                                    ByVal dblBonifIniIC As Double, _
                                    ByVal intAnuidadePassagemV As Integer, _
                                    ByVal dblValorZ As Double, _
                                    ByVal strStatus As String, _
                                    ByVal intAnuidadeCorrente As Double, _
                                    ByVal strPenalizacao50Anos As String, _
                                    ByVal bytSituacaoEmprego As Byte, _
                                    ByRef objXMLContrato As schXML.schxmlContrato) As Boolean


104 Dim cn As ADODB.Connection
106 Dim cmd As ADODB.Command
108 Dim params As ADODB.Parameters
110 Dim param As ADODB.Parameter

114 On Error GoTo ErrorHandler
    
    ' Sproc Wizard Code Generation START ---------------------

122 booUpdateAlteraveis = False

    ' Create connection and command objects
128 Set cn = New ADODB.Connection
130 Set cmd = New ADODB.Command

    ' Set connection properties and open
136 cn.ConnectionString = GetConnString()
138 cn.Open

    ' Set command properties
144 With cmd
146     Set .ActiveConnection = cn
148     .CommandText = "dbo.usp_UpdateTblContratoAlteraveis"
150     .CommandType = adCmdStoredProc
152     Set params = .Parameters
154 End With

158 params.Append cmd.CreateParameter("@RETURN_VALUE", adInteger, adParamReturnValue, 0)
160 params.Append cmd.CreateParameter("@cdBanco", adVarChar, adParamInput, 4)
162 params.Append cmd.CreateParameter("@cdBalcao", adVarChar, adParamInput, 4)
164 params.Append cmd.CreateParameter("@numContrato", adVarChar, adParamInput, 20)
166 params.Append cmd.CreateParameter("@cdregime", adUnsignedTinyInt, adParamInput, 0)
168 params.Append cmd.CreateParameter("@dttermo", adDBTimeStamp, adParamInput)
170 params.Append cmd.CreateParameter("@periodicidade", adVarChar, adParamInput, 1)
172 params.Append cmd.CreateParameter("@clbonifica", adUnsignedTinyInt, adParamInput, 0)
174 params.Append cmd.CreateParameter("@cdsistema", adUnsignedTinyInt, adParamInput, 0)
176 params.Append cmd.CreateParameter("@tcdfase", adUnsignedTinyInt, adParamInput, 0)
178 params.Append cmd.CreateParameter("@username", adVarChar, adParamInput, 10)
180 params.Append cmd.CreateParameter("@CapitalCalcIni", adDouble, adParamInput, 0)
182 params.Append cmd.CreateParameter("@BonifAcumCalcIni", adDouble, adParamInput, 0)
184 params.Append cmd.CreateParameter("@DataCalcIni", adDBTimeStamp, adParamInput)
186 params.Append cmd.CreateParameter("@BonifIniIC", adDouble, adParamInput, 0)
188 params.Append cmd.CreateParameter("@anuidadeV", adTinyInt, adParamInput, 0)
189 params.Append cmd.CreateParameter("@valorZ", adDouble, adParamInput, 0)
190 params.Append cmd.CreateParameter("@stcontrato", adVarChar, adParamInput, 255)
195 params.Append cmd.CreateParameter("@MotivoHistorico", adSmallInt, adParamInput)
196 params.Append cmd.CreateParameter("@numProcessamento", adInteger, adParamInput, 0)
197 params.Append cmd.CreateParameter("@intAnuidadeCorrente", adInteger, adParamInput, 0)
198 params.Append cmd.CreateParameter("@penalizacao50Anos", adChar, adParamInput, 1)
199 params.Append cmd.CreateParameter("@situacaoEmprego", adTinyInt, adParamInput, 1)
200 params.Append cmd.CreateParameter("@DataDeInicioDeAnuidadeActiva", adDBTimeStamp, adParamInput)
201 params.Append cmd.CreateParameter("@numeroDeMesesDeMoratoriaNoFimDaUltimaAnuidade", adTinyInt, adParamInput, 1)

    ' Specify input parameter values
202 params("@cdBanco") = strBanco
204 params("@cdBalcao") = strBalcao
206 params("@numContrato") = strContrato
208 params("@cdregime") = strRegime
210 params("@dttermo") = dtmDtTermo
212 params("@periodicidade") = strPeriodicidade
214 params("@clbonifica") = strClasse
216 params("@cdsistema") = strSistema
218 params("@tcdfase") = strFase
220 params("@username") = strusername
222 params("@CapitalCalcIni") = dblCapitalCalcIni
224 params("@BonifAcumCalcIni") = dblBonifAcumCalcIni
226 params("@DataCalcIni") = dtmDataCalcIni
228 params("@BonifIniIC") = dblBonifIniIC
230 params("@anuidadeV") = intAnuidadePassagemV
231 params("@valorZ") = dblValorZ
232 params("@stcontrato") = strStatus
234 params("@MotivoHistorico") = VB_HIST_MUDA_DADOSALTERAVEIS
235 params("@numProcessamento") = objXMLContrato.Comum_numTransaccao
237 params("@intAnuidadeCorrente") = intAnuidadeCorrente
238 params("@penalizacao50Anos") = strPenalizacao50Anos
239 params("@situacaoEmprego") = bytSituacaoEmprego
240 params("@DataDeInicioDeAnuidadeActiva") = objXMLContrato.dtmDataInicioAnuidadeActiva
241 params("@numeroDeMesesDeMoratoriaNoFimDaUltimaAnuidade") = objXMLContrato.BD_numeroDePrestacoesDeMoratoriaNoFimDaUltimaAnuidade



    ' Execute the command
244 cmd.Execute , , adExecuteNoRecords

        

288     booUpdateAlteraveis = True
290     iiSetComplete

        cn.Close
    
        Set param = Nothing
        Set params = Nothing
        Set cmd = Nothing
        Set cn = Nothing
    


295     Exit Function
    
298 ErrorHandler:
299     iiSetAbort
    
    
300     TrataErrRaise cstrCLASSE, "booUpdateAlteraveis"
End Function





Public Function booUpdateJustificativo(ByVal strBanco As String, _
                                ByVal strBalcao As String, _
                                ByVal strContrato As String, _
                                ByVal dtmDtJust As Date, _
                                ByVal strClasse As String, _
                                ByVal strusername As String) As Boolean
                                    



108 On Error GoTo ErrorHandler
    
    ' Sproc Wizard Code Generation START ---------------------

116 Dim cn As ADODB.Connection
118 Dim cmd As ADODB.Command
120 Dim params As ADODB.Parameters
122 Dim param As ADODB.Parameter

    ' Create connection and command objects
128 Set cn = New ADODB.Connection
130 Set cmd = New ADODB.Command

    ' Set connection properties and open
136 cn.ConnectionString = GetConnString()
138 cn.Open

    ' Set command properties
144 With cmd
146     Set .ActiveConnection = cn
148     .CommandText = "dbo.usp_UpdateTblContratoDtJust"
150     .CommandType = adCmdStoredProc
152     Set params = .Parameters
154 End With

    ' Define stored procedure params and append to command.
160 params.Append cmd.CreateParameter("@RETURN_VALUE", adInteger, adParamReturnValue, 0)
162 params.Append cmd.CreateParameter("@cdBanco_1", adVarChar, adParamInput, 4)
164 params.Append cmd.CreateParameter("@cdBalcao_2", adVarChar, adParamInput, 4)
166 params.Append cmd.CreateParameter("@numContrato_3", adVarChar, adParamInput, 20)
168 params.Append cmd.CreateParameter("@dtvaljust_4", adDBTimeStamp, adParamInput, 0)
170 params.Append cmd.CreateParameter("@clbonifica_5", adVarChar, adParamInput, 1)
172 params.Append cmd.CreateParameter("@username_6", adVarChar, adParamInput, 32)

    ' Specify input parameter values
178 params("@cdBanco_1") = strBanco
180 params("@cdBalcao_2") = strBalcao
182 params("@numContrato_3") = strContrato
184 params("@dtvaljust_4") = dtmDtJust
186 params("@clbonifica_5") = strClasse
188 params("@username_6") = strusername

    ' Execute the command
194 cmd.Execute , , adExecuteNoRecords

    'TASK: verificar se é necessário actualizar os dados do contrato
    ' Sproc Wizard Code Generation END -----------------------

    
206     booUpdateJustificativo = True
208     Exit Function
        
212 ErrorHandler:
214     booUpdateJustificativo = False
216     iiSetAbort
    
220     TrataErrRaise cstrCLASSE, "booUpdateJustificativo"
End Function

Public Function booDeleteContrato(ByVal strBanco As String, _
                                                       ByVal strBalcao As String, _
                                                       ByVal strContrato As String _
                                                       ) As Boolean
100 Dim cn As ADODB.Connection
102 Dim cmd As ADODB.Command
104 Dim params As ADODB.Parameters
106 Dim param As ADODB.Parameter

110 On Error GoTo ErrorHandler
    
    ' Sproc Wizard Code Generation START ---------------------

118 booDeleteContrato = False

    ' Create connection and command objects
124 Set cn = New ADODB.Connection
126 Set cmd = New ADODB.Command

    ' Set connection properties and open
132 cn.ConnectionString = GetConnString()
134 cn.Open

    ' Set command properties
140 With cmd
142     Set .ActiveConnection = cn
144     .CommandText = "dbo.usp_DeletetblContratoByKey"
146     .CommandType = adCmdStoredProc
148     Set params = .Parameters
150 End With

154 params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
156 params.Append cmd.CreateParameter("@cdBanco", adVarChar, adParamInput, 4)
158 params.Append cmd.CreateParameter("@cdBalcao", adVarChar, adParamInput, 4)
160 params.Append cmd.CreateParameter("@numContrato", adVarChar, adParamInput, 20)

    ' Specify input parameter values
166 params("@cdBanco") = strBanco
168 params("@cdBalcao") = strBalcao
170 params("@numContrato") = strContrato

    ' Execute the command
176 cmd.Execute , , adExecuteNoRecords

    ' Retrieve stored procedure return value and output parameters
    'MyVariable = params("RETURN_VALUE")

    ' Sproc Wizard Code Generation END -----------------------

190     booDeleteContrato = True
192     iiSetComplete
194     Exit Function
    
198 ErrorHandler:
200     iiSetAbort
    
204     TrataErrRaise cstrCLASSE, "booDeleteContrato"
End Function

Public Function booReporHistorico(ByVal strBanco As String, _
                                     ByVal strBalcao As String, _
                                     ByVal strContrato As String, _
                                     ByVal strusername As String, _
                            Optional ByVal dblNumSeqMinimo As Double = 0, _
                            Optional ByVal dtmDataCalcIni As Date = VB_MAIORDATAPOSSIVEL, _
                            Optional ByVal dblHid As Double = 0) As Boolean

100 Dim cn As ADODB.Connection
102 Dim cmd As ADODB.Command
104 Dim params As ADODB.Parameters
106 Dim param As ADODB.Parameter

110 On Error GoTo ErrorHandler
    
    ' Sproc Wizard Code Generation START ---------------------

118 booReporHistorico = False

    ' Create connection and command objects
124 Set cn = New ADODB.Connection
126 Set cmd = New ADODB.Command

    ' Set connection properties and open
132 cn.ConnectionString = GetConnString()
134 cn.Open

    ' Set command properties
140 With cmd
142     Set .ActiveConnection = cn
144     .CommandText = "dbo.usp_UpdateTblContratoFromHistorico"
146     .CommandType = adCmdStoredProc
148     Set params = .Parameters
150 End With

154 params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
156 params.Append cmd.CreateParameter("@cdBanco", adVarChar, adParamInput, 4)
158 params.Append cmd.CreateParameter("@cdBalcao", adVarChar, adParamInput, 4)
160 params.Append cmd.CreateParameter("@numContrato", adVarChar, adParamInput, 20)
162 params.Append cmd.CreateParameter("@username", adVarChar, adParamInput, 20)

166 Set param = cmd.CreateParameter("@numseq", adDecimal, adParamInput)
168 param.Precision = 9
170 param.NumericScale = 0
171 cmd.Parameters.Append param

172 params.Append cmd.CreateParameter("@DataCalcIni", adDBTimeStamp, adParamInput)

173 Set param = cmd.CreateParameter("@Hid", adDecimal, adParamInput)
174 param.Precision = 9
175 param.NumericScale = 0
176 cmd.Parameters.Append param

' Specify input parameter values
178 params("@cdBanco") = strBanco
180 params("@cdBalcao") = strBalcao
182 params("@numContrato") = strContrato
184 params("@username") = strusername
186 params("@numseq") = dblNumSeqMinimo
188 params("@DataCalcIni") = dtmDataCalcIni
189 params("@Hid") = dblHid

    ' Execute the command
192 cmd.Execute , , adExecuteNoRecords

198     booReporHistorico = True
200     iiSetComplete

        cn.Close
    
        Set param = Nothing
        Set params = Nothing
        Set cmd = Nothing
        Set cn = Nothing

202     Exit Function
    
206 ErrorHandler:
208     iiSetAbort
    
212     TrataErrRaise cstrCLASSE, "booReporHistorico"
End Function






'No caso de não existirem movimento em mora, actualiza a situacao do contrato
'para regular. Retorna true se o contrato está regular.
Public Function booUpdateSituacaoContrato(ByVal strBanco As String, _
                                          ByVal strBalcao As String, _
                                          ByVal strContrato As String) As Boolean
100 Dim cn As ADODB.Connection
102 Dim cmd As ADODB.Command
104 Dim params As ADODB.Parameters
106 Dim param As ADODB.Parameter
    Dim dblNumREgistosMora As Double

110 On Error GoTo ErrorHandler
    
    ' Sproc Wizard Code Generation START ---------------------

118 booUpdateSituacaoContrato = False

    ' Create connection and command objects
124 Set cn = New ADODB.Connection
126 Set cmd = New ADODB.Command

    ' Set connection properties and open
132 cn.ConnectionString = GetConnString()
134 cn.Open

    ' Set command properties
140 With cmd
142     Set .ActiveConnection = cn
144     .CommandText = "dbo.usp_UpdateTblContratoSituacaoContrato"
146     .CommandType = adCmdStoredProc
148     Set params = .Parameters
150 End With

154 params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
156 params.Append cmd.CreateParameter("@cdBanco", adVarChar, adParamInput, 4)
158 params.Append cmd.CreateParameter("@cdBalcao", adVarChar, adParamInput, 4)
160 params.Append cmd.CreateParameter("@numContrato", adVarChar, adParamInput, 20)
161 params.Append cmd.CreateParameter("@numRegistosMora", adDouble, adParamOutput)
    ' Specify input parameter values
164 params("@cdBanco") = strBanco
166 params("@cdBalcao") = strBalcao
168 params("@numContrato") = strContrato

    ' Execute the command
174 cmd.Execute , , adExecuteNoRecords

 
175        dblNumREgistosMora = params("@numRegistosMora")
        
 
176        If dblNumREgistosMora = 0 Then

180         booUpdateSituacaoContrato = True
        Else
            booUpdateSituacaoContrato = False
        End If
182     iiSetComplete

        cn.Close
    
        Set param = Nothing
        Set params = Nothing
        Set cmd = Nothing
        Set cn = Nothing
    


184     Exit Function
    
188 ErrorHandler:
190     iiSetAbort
   
   
    
198     TrataErrRaise cstrCLASSE, "booUpdateSituacaoContrato"
End Function







Public Function booDeleteContratoStatus(ByVal strBanco As String, _
                                                                ByVal strBalcao As String, _
                                                                ByVal strContrato As String, _
                                                                ByVal strStatusAEliminar As String, _
                                                                ByVal intAnuidade As Integer _
                                                                ) As Boolean
100 Dim cn As ADODB.Connection
102 Dim cmd As ADODB.Command
104 Dim params As ADODB.Parameters
106 Dim param As ADODB.Parameter

110 On Error GoTo ErrorHandler

118 booDeleteContratoStatus = False
    ' Create connection and command objects
124 Set cn = New ADODB.Connection
126 Set cmd = New ADODB.Command
    ' Set connection properties and open
132 cn.ConnectionString = GetConnString()
134 cn.Open
    ' Set command properties
140 With cmd
142     Set .ActiveConnection = cn
144     .CommandText = "dbo.usp_DeleteStatusContrato"
146     .CommandType = adCmdStoredProc
148     Set params = .Parameters
150 End With

154 params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
156 params.Append cmd.CreateParameter("@cdBanco", adVarChar, adParamInput, 4)
158 params.Append cmd.CreateParameter("@cdBalcao", adVarChar, adParamInput, 4)
160 params.Append cmd.CreateParameter("@numContrato", adVarChar, adParamInput, 20)
162 params.Append cmd.CreateParameter("@status", adVarChar, adParamInput, 50)
164 params.Append cmd.CreateParameter("@anuidade", adInteger, adParamInput, 0)

    ' Specify input parameter values
166 params("@cdBanco") = strBanco
168 params("@cdBalcao") = strBalcao
170 params("@numContrato") = strContrato
172 params("@status") = strStatusAEliminar
174 params("@anuidade") = intAnuidade

    ' Execute the command
176 cmd.Execute , , adExecuteNoRecords

190     booDeleteContratoStatus = True
192     iiSetComplete
194     Exit Function
    
198 ErrorHandler:
200     iiSetAbort
    
204     TrataErrRaise cstrCLASSE, "booDeleteContratoStatus"
End Function


Public Function booInsertStContrato(ByVal strBanco As String, _
                                                            ByVal strBalcao As String, _
                                                            ByVal strContrato As String, _
                                                            ByVal strStContrato As String, _
                                                            Optional ByVal strTipo As String = "C", _
                                                            Optional ByVal intAnuidade As Integer = 99) As Boolean
100 Dim cn As ADODB.Connection
102 Dim cmd As ADODB.Command
104 Dim params As ADODB.Parameters
106 Dim param As ADODB.Parameter

110 On Error GoTo ErrorHandler
    
    ' Sproc Wizard Code Generation START ---------------------

124 booInsertStContrato = False

    ' Create connection and command objects
130 Set cn = New ADODB.Connection
132 Set cmd = New ADODB.Command

    ' Set connection properties and open
138 cn.ConnectionString = GetConnString()
140 cn.Open

    ' Set command properties
146 With cmd
148     Set .ActiveConnection = cn
150     .CommandText = "dbo.usp_InsertStatusContrato"
152     .CommandType = adCmdStoredProc
154     Set params = .Parameters
156 End With

160 params.Append cmd.CreateParameter("RETURN_VALUE", adInteger, adParamReturnValue, 0)
162 params.Append cmd.CreateParameter("@cdBanco", adVarChar, adParamInput, 4)
164 params.Append cmd.CreateParameter("@cdBalcao", adVarChar, adParamInput, 4)
166 params.Append cmd.CreateParameter("@numContrato", adVarChar, adParamInput, 20)
168 params.Append cmd.CreateParameter("@status", adVarChar, adParamInput, 50)
170 params.Append cmd.CreateParameter("@tipo", adVarChar, adParamInput, 1)
172 params.Append cmd.CreateParameter("@anuidade", adInteger, adParamInput, 0)

    ' Specify input parameter values
176 params("@cdBanco") = strBanco
178 params("@cdBalcao") = strBalcao
180 params("@numContrato") = strContrato
182 params("@status") = strStContrato
184 params("@tipo") = strTipo
186 params("@anuidade") = intAnuidade

    ' Execute the command
192 cmd.Execute , , adExecuteNoRecords
206     booInsertStContrato = True
208     iiSetComplete

        cn.Close
    
        Set param = Nothing
        Set params = Nothing
        Set cmd = Nothing
        Set cn = Nothing
210     Exit Function
    
214 ErrorHandler:
216     iiSetAbort
    
222     TrataErrRaise cstrCLASSE, "booInsertStContrato"
End Function





'Esta função retorna os dados do contrato existentes à altura do movimento indicado
Public Function intNumMesesMoratoriaByDataVencimento(ByVal strBanco As String, _
                                                      ByVal strBalcao As String, _
                                                      ByVal strContrato As String, _
                                                      ByVal dtmDataVencimento As Date, _
                                             Optional ByVal IncluirOMovimentoAtual As Boolean = True) As Integer
                                 
                                 
1010 Dim cn As ADODB.Connection
1020 Dim cmd As ADODB.Command
1030 Dim rs As ADODB.Recordset
1040 Dim params As ADODB.Parameters
1050 Dim param As ADODB.Parameter
1060 On Error GoTo ErrorHandler


         ' Create connection and command objects
1100     Set cn = New ADODB.Connection
1110     Set cmd = New ADODB.Command
    
         ' Set connection properties and open
1140     cn.ConnectionString = GetConnString()
1150     cn.CursorLocation = adUseClient
1160     cn.Open
    
         ' Set command properties
1190     With cmd
1200     Set .ActiveConnection = cn
1210     .CommandText = "dbo.usp_GetNumeroDePrestacoesDeMoratoria"
1220     .CommandType = adCmdStoredProc
         .CommandTimeout = 10
1230     Set params = .Parameters
1240     End With
      
1260     params.Append cmd.CreateParameter("@cdBanco", adVarChar, adParamInput, 4)
1270     params.Append cmd.CreateParameter("@cdBalcao", adVarChar, adParamInput, 4)
1280     params.Append cmd.CreateParameter("@numContrato", adVarChar, adParamInput, 20)
         params.Append cmd.CreateParameter("@numseq", adInteger, adParamInput)
1290     params.Append cmd.CreateParameter("@dtmDataVencimento", adDBTimeStamp, adParamInput)
         params.Append cmd.CreateParameter("@ContaMoratoriasIncluindoAPrestacaoEmCausa", adInteger, adParamInput)

    
         ' Specify input parameter values
1350     params("@cdBanco") = strBanco
1360     params("@cdBalcao") = strBalcao
1370     params("@numContrato") = strContrato
1375     params("@numseq") = VB_MAIOR_SQLINTEGER
1380     params("@dtmDataVencimento") = dtmDataVencimento
1390     params("@ContaMoratoriasIncluindoAPrestacaoEmCausa") = IncluirOMovimentoAtual
    
         ' Execute the command
1410     Set rs = cmd.Execute
    
         
         
1450     intNumMesesMoratoriaByDataVencimento = rs(0)
         
         rs.Close
         Set rs = Nothing
        
         

1470     Exit Function
1480 ErrorHandler:
        iiSetAbort
1500     TrataErrRaise cstrCLASSE, "intNumMesesMoratoriaByDataVencimento"
End Function


'Esta função retorna os dados do contrato existentes à altura do movimento indicado
Public Function rsSelectDadosContratoByDataVencimento(ByVal strBanco As String, _
                                                      ByVal strBalcao As String, _
                                                      ByVal strContrato As String, _
                                                      ByVal dtmDataVencimento As Date) As Recordset
                                 
1010 Dim cn As ADODB.Connection
1020 Dim cmd As ADODB.Command
1030 Dim rs As ADODB.Recordset
1040 Dim params As ADODB.Parameters
1050 Dim param As ADODB.Parameter
1060 On Error GoTo ErrorHandler


         ' Create connection and command objects
1100     Set cn = New ADODB.Connection
1110     Set cmd = New ADODB.Command
    
         ' Set connection properties and open
1140     cn.ConnectionString = GetConnString()
1150     cn.CursorLocation = adUseClient
1160     cn.Open
    
         ' Set command properties
1190     With cmd
1200     Set .ActiveConnection = cn
1210     .CommandText = "dbo.usp_SelectTblContratoByDataVencimento"
1220     .CommandType = adCmdStoredProc
         .CommandTimeout = 180
1230     Set params = .Parameters
1240     End With
      
1260     params.Append cmd.CreateParameter("@cdBanco", adVarChar, adParamInput, 4)
1270     params.Append cmd.CreateParameter("@cdBalcao", adVarChar, adParamInput, 4)
1280     params.Append cmd.CreateParameter("@numContrato", adVarChar, adParamInput, 20)
1290     params.Append cmd.CreateParameter("@dtmDataVencimento", adDBTimeStamp, adParamInput)
    
         ' Specify input parameter values
1350     params("@cdBanco") = strBanco
1360     params("@cdBalcao") = strBalcao
1370     params("@numContrato") = strContrato
1380     params("@dtmDataVencimento") = dtmDataVencimento
    
         ' Execute the command
1410     Set rs = cmd.Execute
    
         ' Sproc Wizard Code Generation END -----------------------
    
1450     Set rsSelectDadosContratoByDataVencimento = rs


1470     Exit Function
1480 ErrorHandler:
        iiSetAbort
1500     TrataErrRaise cstrCLASSE, "rsSelectDadosContratoByDataVencimento"
End Function
