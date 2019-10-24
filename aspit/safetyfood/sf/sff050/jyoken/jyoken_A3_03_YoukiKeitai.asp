<!-- Rev 13.9.26 jyoken_A3_03_YoukiKeitai.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_YoukiKeitai

'容器形態情報保持配列
' 列0 : ID
' 列1 : 名称
Dim apintYoukiKeitaiCnt
Dim aparrYoukiKeitaiTbl()

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_YoukiKeitai()
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_YoukiKeitai = False
	'初期値をセット
	xstrInitJyoken_YoukiKeitai = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_YoukiKeitai = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOUKIKEITAI, 0)
	End If
	'容器形態情報取得
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [コード]"
	xSql = xSql & ",[名称]"
	xSql = xSql & " FROM [MNT_DFSマスタコードリスト] WITH(NOLOCK)"
	xSql = xSql & " WHERE [システム識別] = ?"
	xSql = xSql & " AND [項目番号] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [表示順]"
	xSql = xSql & ",[コード]"
	Call xParameterList.AddVarchar("F", 1)			'システム識別:Varchar(1)
	Call xParameterList.AddNumeric(26, 4, 0)		'項目番号:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintYoukiKeitaiCnt, aparrYoukiKeitaiTbl, "afInitialize_Jyoken_YoukiKeitai(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_YoukiKeitai = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_YoukiKeitai()
	Dim xIdx
%>
<select name="selYoukiKeitai" id="selYoukiKeitai" style="width:150px;">
	<option value="" selected></option>
	<% Call csMakeTblList(aparrYoukiKeitaiTbl, apintYoukiKeitaiCnt, 0, 1, "") %>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_YoukiKeitai()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_YoukiKeitai() {
	$("#selYoukiKeitai").val("<%= xstrInitJyoken_YoukiKeitai%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_YoukiKeitai() {
	$("#hidYoukiKeitai").val( $("#selYoukiKeitai").val() );
	apInputJyokenCount += (($("#hidYoukiKeitai").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_YoukiKeitai()
%>
, hidYoukiKeitai : $("#hidYoukiKeitai").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_YoukiKeitai()
%>
<input type="hidden" id="hidYoukiKeitai" name="hidYoukiKeitai" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_YoukiKeitai()
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_YoukiKeitai(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		xParameterList.Clear
		xSql = ""
		xSql = xSql & "SELECT"
		xSql = xSql & " [名称]"
		xSql = xSql & " FROM [MNT_DFSマスタコードリスト] WITH(NOLOCK)"
		xSql = xSql & " WHERE [システム識別] = ?"
		xSql = xSql & " AND [項目番号] = ?"
		xSql = xSql & " AND [コード] = ?"
		Call xParameterList.AddVarchar("F", 1)															'システム識別:Varchar(1)
		Call xParameterList.AddNumeric(26, 4, 0)														'項目番号:Numeric(4, 0)
		Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOUKIKEITAI, xIdx), 10)	'コード:Varchar(10)
		'SQL実行
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_YoukiKeitai(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Exit Sub
			Case SQL_SUCCESS
				Call asCreateHtml_JyokenDisplay_Common("容器形態", xTempTbl(0, 0))
		End Select
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_YoukiKeitaiに差し替え)
Function afCreateSQL_Where_YoukiKeitai(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_YoukiKeitai = ""
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOUKIKEITAI, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.内容物容器形態コード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOUKIKEITAI, 0) & "'"
	End If
	afCreateSQL_Where_YoukiKeitai = xSql
End Function

Sub asCreateSQL_Where_YoukiKeitai(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOUKIKEITAI, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.内容物容器形態コード = ?")
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_YOUKIKEITAI, vintWorkIndex), 2)	'内容量:Varchar(2)
	End If
	
End Sub
%>
