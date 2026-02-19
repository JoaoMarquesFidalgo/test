VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 2  'RequiresTransaction
END
Attribute VB_Name = "busFileDataDgita"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit
Private Const cstrCLASSE = "busfileDataDgita"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property


'Validação de linha de header do ficheiro

Public Function strValidarHeader(ByVal strLinha As String, _
                                    ByVal strFilename As String, _
                                    ByVal in_dtmDataSistema As Date, _
                           Optional ByVal strXmlTabelaBanco As String = "") As String

110 Dim strErro As String
120 Dim strArr() As String
130 Dim oCls As schBUS.busDGITA

160 On Error GoTo ErrorHandler
    
    
190     strErro = ""
    
    
220     Set oCls = iiCreateObject(CbusDGITA)
    
240     strArr = Split(strLinha, "|")
    
260     If blnValFieldSize(strErro, _
                           strLinha, _
                           strSizeHeaderDgita, _
                           strIniErroHeader) Then
                     
            'Validação numero ficheiro de envio
               
330         strErro = strComposeErro(strErro, _
            oCls.strValNumFichEnvio(strArr(4)))
            'Validação Nº sequência
360         strErro = strComposeErro(strErro, _
            strValNumSeqFicheiro(strArr(3), Left(Right(strFilename, 8), 4)))
            'Validação Data e Hora e Ano Mês
390         strErro = strComposeErro(strErro, _
            strValDataHora(strArr(1), in_dtmDataSistema))
            'Validação do tipo de ficheiro
420         strErro = strComposeErro(strErro, _
            strValTipoFile(Left(strArr(2), 4)))
440     End If
    
460     strValidarHeader = strErro
    
480     iiSetComplete
490     Exit Function
    
510 ErrorHandler:
520     iiSetAbort
    
    
    
560     TrataErrRaise cstrCLASSE, "strValidarHeader"
End Function

Public Function strValidarTrailler(ByVal strLinha As String, _
                                   ByRef lngValorObtido() As Long, _
                                   ByVal strCodBanco As String, _
                                   ByVal strNumSeq As String, _
                          Optional ByVal strXmlTabelaBanco As String = "") As String

110 Dim strErro As String
120 Dim strArr() As String

150 Dim i As Integer
160 On Error GoTo ErrorHandler
    
180     strErro = ""
    
        
220     strArr = Split(strLinha, "|")
        'Validar o nº de campos

250     If blnValFieldSize(strErro, _
                            ByVal strLinha, _
                            strSizeTrailerDgita, _
                            strIniErroTrailer) Then
     
        
310         For i = 0 To 3
            
                'Validar se o total indicado no trailer é igual ao total que foi obtido ao longo
                'do processamento
350             strErro = strComposeErro(strErro, _
                                         strValTotal(strArr(i + 1), _
                                                     lngValorObtido(i), _
                                                     50 + i + 5)) ' Os códigos de erro começam por 55, 56, 57, 58, 59
390         Next
400     End If
    
420     strValidarTrailler = strErro
    
440     Exit Function
    
460 ErrorHandler:
    
480     TrataErrRaise cstrCLASSE, "strValidarTrailler"
End Function


'Validar se o valor em strValor é igual ao valor de lngValorObtido
            
Private Function strValTotal(ByVal strValor As String, _
                             ByVal lngValorObtido As Long, _
                             ByVal intErroInicial As Integer) As String
100     On Error GoTo ErrorHandler
    
120     Dim strInicio As String
130     strInicio = Format(intErroInicial, "00")
140     If schCDbl(strValor) <> lngValorObtido Then
150         strValTotal = strInicio & "04"
160     Else
170         strValTotal = ""
180     End If

    ' CSErrorHandler begin - please do not modify or remove this line
210 Exit Function
220 ErrorHandler:
230     iiSetAbort
    
250     TrataErrRaise cstrCLASSE, "strValTotal"
End Function

Private Function strValNumSeqFicheiro(ByVal strNumero As String, _
                                      ByVal strNumExternoFicheiro As String) As String
100 Dim strErro As String



140 On Error GoTo ErrorHandler
150     strErro = ""
    
    
        'O nº sequencial deve estar preenchido, ...
190     If strNumero & "" = "" Or strNumExternoFicheiro & "" = "" Then
200         strErro = "3001"
210     Else
220         If schIsNumeric(strNumero) = False Or schIsNumeric(strNumExternoFicheiro) = False Then  ' ... deve ser um número,  ...
230             strErro = "3002"
240         Else
                'A validação que verifica se este nº sequencial de ficheiro é o que estamos à espera,
                'foi efectuada na função booVAlNomeFicheiro do módulo tratarficheiro.bas
270             If strNumExternoFicheiro <> strNumero Then ' ... mas podemos verificar se é igual ao nº externo.
280                 strErro = "3004"
290             End If
300         End If
310     End If
320     strValNumSeqFicheiro = strErro
330     iiSetComplete
340     Exit Function


370 ErrorHandler:
380     iiSetAbort
    

410     TrataErrRaise cstrCLASSE, "strValNumSeqFicheiro"
End Function

Private Function strValDataHora(ByVal strDataHoraCriacaoFicheiro As String, _
                                ByVal in_dtmDataSistema As Date) As String
100 Dim strErro As String

130 Dim booErro As Boolean
140 Dim dblAno As Double
150 Dim dblMes As Double


180 On Error GoTo ErrorHandler
190     strErro = ""
200     booErro = False
    
    
230     If strDataHoraCriacaoFicheiro & "" = "" Then
240         strErro = "4001"
250     Else
260         If schIsDateTime(strDataHoraCriacaoFicheiro) = False Then
270             strErro = "4002"
280         Else
290             If schCDateTime(strDataHoraCriacaoFicheiro) > in_dtmDataSistema Then
300                 strErro = "4004"
310             End If
320         End If
330     End If
    
350     booErro = (IsNull(strErro))
 
690     strValDataHora = strErro
700     iiSetComplete
710     Exit Function


740 ErrorHandler:
750     iiSetAbort
    

780     TrataErrRaise cstrCLASSE, "strValDataHora"
End Function


Private Function strValTipoFile(ByVal strTipo As String) As String
100 Dim strErro As String


140 On Error GoTo ErrorHandler
150     strErro = ""
    
170     If strTipo & "" = "" Then
180         strErro = "1301"
190     Else
200         If UCase(strTipo) <> "DGCI" Then
210             strErro = "1304"
220         End If
230     End If
240     strValTipoFile = strErro
250     iiSetComplete
260     Exit Function


290 ErrorHandler:
300     iiSetAbort
    

330     TrataErrRaise cstrCLASSE, "strValTipoFile"
End Function



'Valida os dados referente ao tipo de registo
Private Function blnValTipoReg(ByRef strErro As String, _
                               ByVal strValor As String) As Boolean




140 Dim strErroLocal As String


170 On Error GoTo ErrorHandler
    
190     strErroLocal = ""
200     If strValor & "" = "" Then
210         strErroLocal = "1301"
220     Else
230         If schIsNumeric(strValor) = False Then
240             strErroLocal = "1302"
250         Else
260             If (strValor < "1" And strValor > "3") Then
270                 strErroLocal = "1303"
280             End If
290         End If
300     End If
    
320     blnValTipoReg = blnTrataErro(strErro, strErroLocal)
    
340     iiSetComplete
350     Exit Function
    
370 ErrorHandler:
380     blnValTipoReg = blnTrataErro(strErro, strErroLocal)
390     iiSetAbort
    
410     TrataErrRaise cstrCLASSE, "blnValTipoReg"
End Function


Public Function blnValNumSeqReg(ByRef strLinhaErro As String, _
                                 ByVal strValor As String, _
                        Optional ByVal lngNumSequencia As Long = -9999) As Boolean


120 Dim strErro As String
130 On Error GoTo ErrorHandler
    
150     strErro = ""
    
170     If strValor & "" = "" Then
180         strErro = "1201"
190     Else
200         If schIsNumeric(strValor) = False Then
210             strErro = "1202"
220         Else
230             If (strValor < "1" And strValor > "4") Then
240                 strErro = "1203"
250             End If
260         End If
270     End If
    
290     If lngNumSequencia <> -9999 And strErro = "" Then
300         If Val(lngNumSequencia) <> Val(strValor) Then
310             strErro = "1204"
320         End If
330     End If
    
350     blnValNumSeqReg = blnTrataErro(strLinhaErro, strErro)
360     iiSetComplete
370     Exit Function
    
390 ErrorHandler:
400     blnValNumSeqReg = blnTrataErro(strLinhaErro, strErro)
410     iiSetAbort
    
430     TrataErrRaise cstrCLASSE, "blnValNumSeqReg"
End Function


'Dada uma determinada strLinha com os vários campos
'e strSize com a indicação do tamanho dos campos,
'e strInitErro com o código incial de erro a dar,
'verifica se os campos em strLinha estão correctos.
Private Function blnValFieldSize(ByRef strLinhaErro As String, _
                                 ByVal strLinha As String, _
                                 ByVal strSize As String, _
                                 ByVal strVariosInitErro As String) As Boolean


120 Dim arrFields() As String
130 Dim arrSize() As String
140 Dim arrInicioErro() As String
150 Dim arrTamanhoInteiroDecimal() As String 'Na primeira posição guarda o tamanho máximo da parte inteira de um número
                                             'Na segunda posição guarda o tamanho máximo da parte decimal de um número

180 Dim strInteiro As String
190 Dim strDecimal As String
200 Dim strTipoDados As String
210 Dim strInitErro As String

230 Dim strErro As String
240 Dim i As Integer

260 On Error GoTo ErrorHandler

    
    
300     strErro = ""
310     arrSize = Split(strSize, ",")
320     arrFields = Split(strLinha, "|")
330     arrInicioErro = Split(strVariosInitErro, ",")
    
        'Verificar se tem o número de campos definido
360     If UBound(arrFields) <> UBound(arrSize) Then
370         strErro = strComposeErro(strErro, "7003")
380     Else
390         For i = 0 To UBound(arrFields)
            
410             strTipoDados = Left(arrSize(i), 1)
            
430             strInitErro = schFormatNumber(arrInicioErro(i), "00")
            
450             blnValFieldSize = True
            
            
                'Se o campo é obrigatório, verifica se está preenchido
490             If strTipoDados = "N" _
                Or strTipoDados = "X" _
                Or strTipoDados = "D" _
                Or strTipoDados = "H" Then
            
                    'Se erro, ...
550                 If arrFields(i) = "" Then
560                     strErro = strComposeErro(strErro, _
                                                 strInitErro & "01")
580                     blnValFieldSize = False
590                 End If
600             End If
            
                'Se for numérico o tamanho é mais complicado de ver pois temos de ter
                'em conta a parte inteira e a parte decimal
640             If blnValFieldSize Then
650                 If UCase(strTipoDados) = "N" Then 'Numérico
                    
670                     If Not (strTipoDados = "n" And Len(Trim(arrFields(i))) = 0) Then
                        
690                         If schIsNumeric(arrFields(i)) Then
700                             arrTamanhoInteiroDecimal = Split(Mid(arrSize(i), 2), ".")
                            
720                             Dim bytPosicaoDaVirgula As Byte
730                             bytPosicaoDaVirgula = InStr(1, arrFields(i), ",")
                            
750                             If bytPosicaoDaVirgula = 0 Then
760                                 strInteiro = arrFields(i)
770                                 strDecimal = ""
780                             Else
790                                 strInteiro = Left(arrFields(i), bytPosicaoDaVirgula - 1)
800                                 strDecimal = Mid(arrFields(i), bytPosicaoDaVirgula + 1)
810                             End If
                            
                                'Verificar o tamanho da parte inteira  ...
840                             If Len(Trim(strInteiro)) > arrTamanhoInteiroDecimal(0) Then
850                                 blnValFieldSize = False
860                             Else ' ... e da parte decimal
870                                 If Len(Trim(strDecimal)) > arrTamanhoInteiroDecimal(1) Then
880                                     blnValFieldSize = False
890                                 End If
900                             End If
910                         End If
920                     Else
930                         blnValFieldSize = True
940                     End If
950                 Else 'Todos os tamanhos de campos que não sejam numéricos
                        'Verifica se o tamanho de cada campo não é superior ao definido
970                     If (Len(Trim(arrFields(i))) > Val(Mid(arrSize(i), 2))) Then
980                         blnValFieldSize = False
990                     End If
1000                 End If
                
                     'Em caso de erro
1030                 If Not blnValFieldSize Then
1040                     strErro = strComposeErro(strErro, _
                         strInitErro & "03")
1060                 End If
1070             End If
            
1090             If blnValFieldSize Then
                     'Valida o tipo de dados
1110                 If arrFields(i) <> "" Then
1120                     Select Case UCase(strTipoDados)
                         Case "N" 'Numérico
1140                             If schIsNumeric(arrFields(i)) Then
1150                                 If arrFields(i) < 0 Then
1160                                     blnValFieldSize = False
1170                                 End If
1180                             Else
1190                                 blnValFieldSize = False
1200                             End If
1210                     Case "D" 'Data no formato YYYY/MM/DD
1220                             If schIsDate(arrFields(i)) Then
1230                                 If Not ((Mid(arrFields(i), 5, 1) = "/" And Mid(arrFields(i), 8, 1) = "/") _
                                     Or (Mid(arrFields(i), 5, 1) = "-" And Mid(arrFields(i), 8, 1) = "-")) Then
                                    
1260                                     blnValFieldSize = False
1270                                 End If
1280                             Else
1290                                 blnValFieldSize = False
1300                             End If
1310                     Case "H"
1320                         If schIsDateTime(arrFields(i)) Then
1330                             If Not ((Mid(arrFields(i), 5, 1) = "/" And Mid(arrFields(i), 8, 1) = "/") _
                                 Or (Mid(arrFields(i), 5, 1) = "-" And Mid(arrFields(i), 8, 1) = "-")) Then
                                
1360                                 blnValFieldSize = False
1370                             Else
1380                                 If Not (Mid(arrFields(i), 14, 1) = ":" And Mid(arrFields(i), 17, 1) = ":") Then
1390                                     blnValFieldSize = False
1400                                 End If
1410                             End If
1420                         Else
1430                             blnValFieldSize = False
1440                         End If
1450                     End Select
                        
                         'Em caso de erro
1480                     If Not blnValFieldSize Then
1490                         strErro = strComposeErro(strErro, _
                             strInitErro & "02")
1510                     End If
1520                 End If
1530             End If
1540         Next
1550     End If
    
1570     If strErro = "" Then
1580         blnValFieldSize = True
1590     Else
1600         blnValFieldSize = False
1610     End If
    
1630     strLinhaErro = strErro
    
1650     iiSetComplete
1660     Exit Function
1670 ErrorHandler:
1680     iiSetAbort
    
    
1710     TrataErrRaise cstrCLASSE, "blnValFieldSize"
End Function
            
'Verificar se os campos do ficheiro estão correctamente preenchidos
'(tamanho, tipo de dados, preenchimento de campos obrigatórios),
'bem como da validação do banco, balcão e contrato

Public Function strValidarDetalhe(ByVal strLinha As String, _
                                  ByVal lngNumSeq As Long, _
                                  ByVal intNumFichEnvio As Integer, _
                         Optional ByRef strXmlTabelaBalcao As String = "") As String

100     On Error GoTo ErrorHandler

120     Dim oCls As schBUS.busDGITA

130     Dim strErro As String
140     Dim arrFields() As String
150     Dim strSizeRegisto  As String
160     Dim strIniErro As String
170     Dim intCompMin As Integer
180     Dim nSeqArray As Integer
190     Dim nTotArray As Integer
    
210     arrFields = Split(strLinha, "|")
    
230     If arrFields(0) = 2 Or arrFields(0) = 3 Then
240         intCompMin = UBound(arrFields)
250     Else
260         intCompMin = 4
    
280     End If
        
300     If UBound(arrFields) < intCompMin Then
310         strErro = "7003"
320     Else
            'Validação do tipo de registo
340         If blnValTipoReg(strErro, arrFields(0)) Then
                'Validações específicas, em função do tipo de registo
360             If arrFields(0) = 1 Then  'Dados do Identificador do Contrato
370                 strSizeRegisto = strSizeIdentCont
380                 strIniErro = strIniErroFixos
                
400                 If blnValFieldSize(strErro, _
                                   strLinha, _
                                   strSizeRegisto, _
                                   strIniErro) Then
                               
450                         Set oCls = iiCreateObject(CbusDGITA)
460                         strErro = strComposeErro(strErro, _
                                                                    oCls.strValIdContrato(Left(arrFields(1), 4), Mid(arrFields(1), 5, 4), Right(arrFields(1), 8)))
480                         Set oCls = Nothing
490                End If
500             End If
510             nSeqArray = UBound(arrFields)
520             nTotArray = 0
740         End If
750     End If
    
    
780     strValidarDetalhe = strErro
  
    ' CSErrorHandler begin - please do not modify or remove this line
810 Exit Function
820 ErrorHandler:
830     iiSetAbort
    
850     TrataErrRaise cstrCLASSE, "strValidarDetalhe"
End Function




Public Function booTrataFicheiro(ByVal strFilename As String, _
                                    ByVal dtmDtProc As Date, _
                                    ByRef lngAnoMes As Long, _
                                    ByVal strXMLTabelas As String, _
                                    ByVal in_User As String, _
                                    ByRef TError As TextStream, _
                                    ByRef lngErrosTipo1 As Long) As Boolean
    
    ' Variaveis para manipulacao do ficheiro
120 Dim oFSO As FileSystemObject
130 Dim oFile As File
140 Dim TStream As TextStream

160 Dim objWtDgita As schdatwt.datWTDGITA
170 Dim objDgita As schBUS.busDGITA

190 Dim strLinha As String
200 Dim lngFileSize As Long
210 Dim lngSizeRead As Long
220 Dim lngNumLinha As Long

240 Dim i As Integer
250 Dim arrFields() As String  'Array que recebe cada um dos campos de uma linha do ficheiro
260 Dim arrErrosDgita() As String
270 Dim lngArrTotal(4) As Long 'Array com total de registos do ficheiro
                           
290 Dim strErro As String

320 Dim intNumFichEnvio As Integer

340 Dim strBanco As String
350 Dim strBalcao As String
360 Dim lngNumIdentificador As Long
370 Dim strNIF As String
380 Dim strStatusTemp As String


410 Dim booActualizaFichEnvio As Boolean

430 On Error GoTo ErrorHandler


460     Set oFSO = New FileSystemObject
470     Set oFile = oFSO.GetFile(strFilename)
480     Set TStream = oFile.OpenAsTextStream(ForReading)

        'Por defeito assumimos que não há erros
510     booTrataFicheiro = True

530     lngFileSize = oFile.size

550     lngSizeRead = 0
  
610     lngNumLinha = 0
        'Validar cada linha do ficheiro
    
640     While (TStream.AtEndOfStream <> True)
650         lngNumLinha = lngNumLinha + 1

670         strErro = ""
680         strLinha = RTrim(TStream.ReadLine)

            'Passar cada um dos campos para o array
710         arrFields = Split(strLinha, "|")

730         lngSizeRead = lngSizeRead + Len(strLinha)
        
750         Select Case arrFields(0)

                Case "0" 'Header e Trailer do ficheiro

790                 intNumFichEnvio = arrFields(3)
810                 booActualizaFichEnvio = False

830             Case "1" ' Registo do Identificador do contrato
840                 strBanco = Left(arrFields(1), 4)
850                 strBalcao = Mid(arrFields(1), 5, 4)
860                 lngNumIdentificador = Right(arrFields(1), 8)
870                 strStatusTemp = ""
880                 strNIF = ""

900                 If Trim(arrFields(4)) = "S" Then
910                     booActualizaFichEnvio = True
920                 Else
930                     booActualizaFichEnvio = False
940                 End If

960             Case "2" ' Registo dos Erros referentes ao Contrato
965                 Set objDgita = iiCreateObject(CbusDGITA)
970                 strStatusTemp = objDgita.strGetStatusEnvDGITA(strBanco, _
                                                                  strBalcao, _
                                                                  lngNumIdentificador, _
                                                                  strNIF)
975                  Set objDgita = Nothing

1010                 For i = 1 To UBound(arrFields)
1030                     strStatusTemp = strStatusTemp & Trim(arrFields(i)) & "|"
1040                 Next
1050                 booActualizaFichEnvio = True

1060             Case "3" ' Registo dos Erros referentes aos NIF's do contrato
1070                 strNIF = Trim(arrFields(1))
1075                 Set objDgita = iiCreateObject(CbusDGITA)
1080                 strStatusTemp = objDgita.strGetStatusEnvDGITA(strBanco, _
                                                                   strBalcao, _
                                                                   lngNumIdentificador, _
                                                                   strNIF)
                     Set objDgita = Nothing
1120                 For i = 2 To UBound(arrFields)
1130                     strStatusTemp = strStatusTemp & Trim(arrFields(i)) & "|"
1140                 Next
1150                 booActualizaFichEnvio = True
1160             Case Else
1170                 booActualizaFichEnvio = False

1190         End Select

1200         If booActualizaFichEnvio = True Then
1205             Set objWtDgita = iiCreateObject(CdatWTDGITA)
1210             booActualizaFichEnvio = objWtDgita.booUpdateDgitaRecep(strBanco, _
                                                                          strBalcao, _
                                                                          lngNumIdentificador, _
                                                                          strNIF, _
                                                                          intNumFichEnvio, _
                                                                          DateSerial(Year(dtmDtProc), Month(dtmDtProc), Day(dtmDtProc)), _
                                                                          strStatusTemp, _
                                                                          in_User)
1215             Set objWtDgita = Nothing
1290             If booActualizaFichEnvio = False Then GoTo ErrorHandler
1300         End If

1320         blnTrataEscritaErros TError, _
                                   lngNumLinha, _
                                   strErro, _
                                   strLinha, _
                                   lngErrosTipo1


1380         If strErro <> "" Then
1390             booTrataFicheiro = False
1400         End If
1410     Wend


    
1450     TStream.Close

1470     If booTrataFicheiro Then
1480         iiSetComplete
1490     Else
1500         iiSetAbort
1510     End If
1520     Exit Function

1540 ErrorHandler:
1550     iiSetAbort

1570     TrataErrRaise cstrCLASSE, "booTrataFicheiro"
    
End Function


Public Function blnTrataEscritaErros(ByRef TError As TextStream, _
                                      ByVal lngNumLinhaErro As Long, _
                                      ByVal strNumErros As String, _
                                      ByVal strLinhaErro As String, _
                                      ByRef lngErrosTipo1 As Long)

110     If Len(Trim(strNumErros)) <> 0 Then
120         TError.WriteLine "Erro a processar ficheiro enviado pela DGITA: " & strNumErros
            
160         lngErrosTipo1 = lngErrosTipo1 + 1
                    
190         blnTrataEscritaErros = False
200     Else
210         blnTrataEscritaErros = True
220     End If
    
End Function


