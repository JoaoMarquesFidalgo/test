VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 3  'UsesTransaction
END
Attribute VB_Name = "datWTBULK"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit


Private Const cstrCLASSE = "datWtBULK"

Public Property Let strConnectionString(ByVal vNewValue As String)
100     mstrConnectionString = vNewValue
End Property


Public Sub EfectuarBULK(ByVal in_strConnection As String, _
                             ByVal in_strNomeTabelaFicheiro As String, _
                             ByVal in_strNomeFicheiroINPUT As String, _
                             ByVal in_strFicheiroFMT As String, _
                    Optional ByVal in_lngTimeoutEmSegundosDoBULK As Long = 2700)
On Error GoTo ErrorHandler

Dim cn As ADODB.Connection
Dim cmd As ADODB.Command
Dim strSQL As String



    strSQL = "BULK INSERT " & in_strNomeTabelaFicheiro & " FROM '" & in_strNomeFicheiroINPUT & "'  WITH ( FORMATFILE ='" & in_strFicheiroFMT & "')"
      
    ' Create connection and command objects
    Set cn = New ADODB.Connection
    Set cmd = New ADODB.Command
    
    ' Set connection properties and open
    cn.ConnectionString = in_strConnection
    cn.Open
    
    ' Set command properties
    With cmd
        Set .ActiveConnection = cn
        .CommandText = strSQL
        .CommandTimeout = in_lngTimeoutEmSegundosDoBULK
    End With
    
    
   ' Execute the command
    cmd.Execute , , adExecuteNoRecords
    Exit Sub
ErrorHandler:

    TrataErrRaise cstrCLASSE, "EfectuarBULK", strSQL
End Sub


'Usado para criar as tabelas temporarias TDCH e TECH
Public Function CreateTableTCH(ByVal strNomeTabela As String) As Boolean

On Error GoTo ErrorHandler

Dim cn As ADODB.Connection
Dim cmd As ADODB.Command
Dim params As ADODB.Parameters
Dim param As ADODB.Parameter
Dim ultNumSeq As Double
Dim strSQL As String

    
 

    ' Create connection and command objects
    Set cn = New ADODB.Connection
    Set cmd = New ADODB.Command
    
    ' Set connection properties and open
    cn.ConnectionString = GetConnString
    cn.Open
    
    ' Set command properties
    With cmd
        Set .ActiveConnection = cn
        
        strSQL = "if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[" & strNomeTabela & "]') and OBJECTPROPERTY(id, N'IsUserTable') = 1) "
        strSQL = strSQL & " drop table [dbo].[" & strNomeTabela & "] " & vbNewLine
    
        .CommandText = strSQL
        .Execute , , adExecuteNoRecords
        
        
        strSQL = "CREATE TABLE [dbo].[" & strNomeTabela & "] ("
        strSQL = strSQL & "[chave] [numeric](18, 0) IDENTITY (1, 1) NOT NULL , "
        strSQL = strSQL & "[linha] [varchar] (200) NOT NULL "
        strSQL = strSQL & ") ON [PRIMARY] " & vbNewLine
       
        .CommandText = strSQL
        .Execute , , adExecuteNoRecords
        
        strSQL = "ALTER TABLE [dbo].[" & strNomeTabela & "] WITH NOCHECK ADD "
        strSQL = strSQL & "CONSTRAINT [PK_" & strNomeTabela & "] PRIMARY KEY  CLUSTERED "
        strSQL = strSQL & "    (        [chave]    ) WITH  FILLFACTOR = 90  ON [PRIMARY] " & vbNewLine
        
        .CommandText = strSQL
        .Execute , , adExecuteNoRecords
        
        
       
        
        
    End With
    
    Exit Function
ErrorHandler:

    TrataErrRaise cstrCLASSE, "CreateTableTCH", strSQL
End Function

'Usado para criar as tabelas temporarias TDCH e TECH
Public Function InsertTableTCH(ByVal strNomeTabela As String, _
                               ByVal strLinha As String) As Boolean

100     On Error GoTo ErrorHandler
  
104   Dim Conn As Connection
106   Dim strSQL As String

118   strSQL = "insert into " & strNomeTabela & "(linha) values ('" & Left(Replace(strLinha, "'", ""), 200) & "')"
120   Set Conn = New Connection
122   Conn.Open GetConnString()
124   Conn.Execute strSQL
  
128   InsertTableTCH = 0
130   iiSetComplete
 
134 Exit Function
136 ErrorHandler:
138  iiSetAbort
    
142     TrataErrRaise cstrCLASSE, "InsertTableTCH", strSQL
End Function

'Usado para efectuar o drop das tabelas temporarias TDCH e TECH
Public Function DropTableTCH(ByVal strNomeTabela As String) As Boolean

On Error GoTo ErrorHandler

Dim cn As ADODB.Connection
Dim cmd As ADODB.Command
Dim params As ADODB.Parameters
Dim param As ADODB.Parameter
Dim ultNumSeq As Double
Dim strSQL As String

    
 

    ' Create connection and command objects
    Set cn = New ADODB.Connection
    Set cmd = New ADODB.Command
    
    ' Set connection properties and open
    cn.ConnectionString = GetConnString
    cn.Open
    
    ' Set command properties
    With cmd
        Set .ActiveConnection = cn
        
        strSQL = "if exists (select * from dbo.sysobjects where id = object_id(N'[dbo].[" & strNomeTabela & "]') and OBJECTPROPERTY(id, N'IsUserTable') = 1) "
        strSQL = strSQL & " drop table [dbo].[" & strNomeTabela & "] " & vbNewLine
    
        .CommandText = strSQL
        .Execute , , adExecuteNoRecords
        
        
    End With
    
    Exit Function
ErrorHandler:

    TrataErrRaise cstrCLASSE, "DropTableTCH", strSQL
End Function

'Usado para efectuar o drop das tabelas temporarias TDCH e TECH
Public Function UpdateBancoBalcaoContrato(ByVal strNomeTabela As String) As Boolean

On Error GoTo ErrorHandler

Dim cn As ADODB.Connection
Dim cmd As ADODB.Command
Dim params As ADODB.Parameters
Dim param As ADODB.Parameter
Dim ultNumSeq As Double
Dim strSQL As String

    
 

    ' Create connection and command objects
    Set cn = New ADODB.Connection
    Set cmd = New ADODB.Command
    
    ' Set connection properties and open
    cn.ConnectionString = GetConnString
    cn.Open
    
    ' Set command properties
    With cmd
        Set .ActiveConnection = cn
        .CommandTimeout = 3600

        strSQL = "Insert Into tblFicContrato (cdbanco, cdbalcao, numcontrato, numseq, ficheiro)"
        strSQL = strSQL & " select distinct substring(linha,3,4), substring(linha,8,4),  substring(linha,13,CHARINDEX('|', linha,13) -13), " & Right(strNomeTabela, 3) & ",'" & strNomeTabela & "'"
        strSQL = strSQL & " From " & strNomeTabela
        strSQL = strSQL & " where chave <> 1 and chave not in ( select max(chave) from " & strNomeTabela & ")"

        .CommandText = strSQL
        .Execute , , adExecuteNoRecords
        
        
    End With
    
    Exit Function
ErrorHandler:

    TrataErrRaise cstrCLASSE, "UpdateBancoBalcaoContrato", strSQL
End Function




Public Function rsSelectTudo(ByVal strSqlString As String) As Recordset
100     On Error GoTo rsSelectTRAGErr
    
104     Dim Conn As Connection
106     Dim rs As Recordset
107     Dim strMensagemAdicional As String
    
110     Set Conn = New Connection
112     Set rs = New Recordset
    

113     Conn.CommandTimeout = 600
116     Conn.Open GetConnString()
        
120     rs.CursorLocation = adUseClient


121     strMensagemAdicional = "Erro ao executar o select: " & strSqlString
122     rs.Open strSqlString, Conn, adOpenStatic, adLockReadOnly
          
128     Set rsSelectTudo = rs
    
        iiSetComplete
    
136     Exit Function
    
140 rsSelectTRAGErr:
    
        iiSetAbort
146     TrataErrRaise cstrCLASSE, "rsSelectTudo", strMensagemAdicional
End Function







Public Function lngContaRegistos(ByVal strNomeTabela As String) As Long
1000     On Error GoTo rsSelectTRAGErr
    
1020     Dim Conn As Connection
1030     Dim rs As Recordset
1040     Dim strMensagemAdicional As String
1050     Dim strSqlString As String
    
1060     Set Conn = New Connection
1070     Set rs = New Recordset
    
1090     Conn.Open GetConnString()
1095     Conn.CommandTimeout = 120  '120 segundos para fazer o count(*)
    
1110     rs.CursorLocation = adUseClient
    

1130     strSqlString = "select count(*) from " & strNomeTabela
1140     strMensagemAdicional = "Erro ao executar o select: " & strSqlString


1170     rs.Open strSqlString, Conn, adOpenStatic, adLockReadOnly
    
1190     lngContaRegistos = rs(0)
1200     rs.Close
    
1220     Set rs = Nothing
1230     iiSetComplete
    
1250     Exit Function
    
1270 rsSelectTRAGErr:
    
1290     iiSetAbort
1300     TrataErrRaise cstrCLASSE, "lngContaRegistos", strMensagemAdicional
End Function

