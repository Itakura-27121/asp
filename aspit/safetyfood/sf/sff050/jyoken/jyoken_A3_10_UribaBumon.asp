<!-- Rev 13.9.26 jyoken_A3_10_UribaBumon.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_UribaBumon

'売場部門情報保持配列
' 列0 : 売場部門
' 列1 : 売場部門名
Dim apintUribaBumonCnt
Dim aparrUribaBumonTbl()
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_UribaBumon()
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_UribaBumon = False
	'初期値をセット
	xstrInitJyoken_UribaBumon = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_UribaBumon = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_URIBA_BUMON, 0)
	End If
	'売場部門情報取得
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
	Call xParameterList.AddVarchar("J", 1)			'システム識別:Varchar(1)
	Call xParameterList.AddNumeric(35, 4, 0)		'項目番号:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintUribaBumonCnt, aparrUribaBumonTbl, "afInitialize_Jyoken_UribaBumon(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_UribaBumon = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_UribaBumon()
	Dim xIdx
%>
<select name="selUribaBumon" id="selUribaBumon" style="width:200px;">
	<option value="" selected></option>
	<% Call csMakeTblList(aparrUribaBumonTbl, apintUribaBumonCnt, 0, 1, "") %>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_UribaBumon()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_UribaBumon() {
	$("#selUribaBumon").val("<%= xstrInitJyoken_UribaBumon%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_UribaBumon() {
	if ($("#selUribaBumon").length != 0) {
		$("#hidUribaBumon").val( $("#selUribaBumon").val() );
		apInputJyokenCount += (($("#hidUribaBumon").val()=="") ? 0 : 1);
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_UribaBumon()
%>
, hidUribaBumon : $("#hidUribaBumon").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_UribaBumon()
%>
<input type="hidden" id="hidUribaBumon" name="hidUribaBumon" value="<%= Trim(CStr(Request("hidUribaBumon")))%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_UribaBumon()
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_UribaBumon(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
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
		Call xParameterList.AddVarchar("J", 1)															'システム識別:Varchar(1)
		Call xParameterList.AddNumeric(35, 4, 0)														'項目番号:Numeric(4, 0)
		Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_URIBA_BUMON, xIdx), 10)	'コード:Varchar(10)
		'SQL実行
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_UribaBumon(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Exit Sub
			Case SQL_SUCCESS
				Call asCreateHtml_JyokenDisplay_Common("売場部門", xTempTbl(0, 0))
		End Select
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_UribaBumonに差し替え)
Function afCreateSQL_Where_UribaBumon(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_URIBA_BUMON, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.売場部門 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_URIBA_BUMON, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_UribaBumon = xSql
End Function

Sub asCreateSQL_Where_UribaBumon(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_URIBA_BUMON, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.売場部門 = ?")
		Call rSqlControlInfo.AddCommonVarchar(Right("00" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_URIBA_BUMON, vintWorkIndex), 2), 2)	'売場部門:Varchar(2)
	End If
	
End Sub
%>
