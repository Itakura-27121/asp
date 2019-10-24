<!-- Rev 13.9.26 jyoken_C3_01_RiceTraceability.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_RiceTraceability

'米トレーサビリティ情報保持配列
' 列0 : ID
' 列1 : 名称
Dim apintRiceTraceabilityCnt
Dim aparrRiceTraceabilityTbl()

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_RiceTraceability()
	Dim xSql
	afInitialize_Jyoken_RiceTraceability = False
	'初期値をセット
	xstrInitJyoken_RiceTraceability = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_RiceTraceability = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICETRACEABILITY, 0)
	End If
	'米トレーサビリティ情報取得
	xSql = ""
	xSql = xSql & "SELECT コード"
	xSql = xSql & "     , 名称"
	xSql = xSql & "  FROM MNT_DFSマスタコードリスト"
	xSql = xSql & " WHERE システム識別 = 'F'"
	xSql = xSql & "   AND 項目番号 = 377"
	xSql = xSql & "   AND 識別CD = 0"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       表示順"
	xSql = xSql & "     , コード"
	'SQL実行
	Select Case cfMkArraySearchDataSecond(xSql, apintRiceTraceabilityCnt, aparrRiceTraceabilityTbl, False)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Jyoken_RiceTraceability(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			afInitialize_Jyoken_RiceTraceability = True
			Exit Function
	End Select
	'正常終了
	afInitialize_Jyoken_RiceTraceability = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_RiceTraceability()
	Dim xIdx
%>
<select name="selRiceTraceability" id="selRiceTraceability" style="width:100px;">
	<option value="" selected></option>
	<%
	If apintRiceTraceabilityCnt > 0 Then
		For xIdx = 0 To UBound(aparrRiceTraceabilityTbl, 2)
		%>
		<option value="<%= aparrRiceTraceabilityTbl(0, xIdx)%>"><%= aparrRiceTraceabilityTbl(1, xIdx)%></option>
		<%
		Next
	End If
	%>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_RiceTraceability()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_RiceTraceability() {
	$("#selRiceTraceability").val("<%= xstrInitJyoken_RiceTraceability%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_RiceTraceability() {
	$("#hidRiceTraceability").val( $("#selRiceTraceability").val() );
	apInputJyokenCount += (($("#hidRiceTraceability").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_RiceTraceability()
%>
, hidRiceTraceability : $("#hidRiceTraceability").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_RiceTraceability()
%>
<input type="hidden" id="hidRiceTraceability" name="hidRiceTraceability" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_RiceTraceability()
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_RiceTraceability(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If
	Set xParameterList = New ParameterList
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICETRACEABILITY, xIdx) <> "" Then
			xParameterList.Clear
			xSql = ""
			xSql = xSql & "SELECT"
			xSql = xSql & " [名称]"
			xSql = xSql & " FROM [MNT_DFSマスタコードリスト] WITH(NOLOCK)"
			xSql = xSql & " WHERE [システム識別] = ?"
			xSql = xSql & " AND [項目番号] = ?"
			xSql = xSql & " AND [コード] = ?"
			Call xParameterList.AddVarchar("F", 1)																'システム識別:Varchar(1)
			Call xParameterList.AddNumeric(377, 4, 0)															'項目番号:Numeric(4, 0)
			Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICETRACEABILITY, xIdx), 10)	'コード:Varchar(10)
			'SQL実行
			Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_RiceTraceability(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
				Case SQL_NG
					Set xParameterList = Nothing
					Call cfCloseDatabase
					Exit Sub
				Case SQL_SUCCESS
					Call asCreateHtml_JyokenDisplay_Common("米ﾄﾚｰｻﾋﾞﾘﾃｨ", xTempTbl(0, 0))
			End Select
		End If
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_RiceTraceabilityに差し替え)
Function afCreateSQL_Where_RiceTraceability(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_RiceTraceability = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICETRACEABILITY, xWorkIndex) <> "" Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICETRACEABILITY, xWorkIndex) = "0" Then
			'未入力の場合
			xSql = xSql & " AND (IsNull(TBL_検索対象.米トレーサビリティ対象区分, '') = '' OR TBL_検索対象.米トレーサビリティ対象区分 = '0')"
		Else
			'未入力以外の場合
			xSql = xSql & " AND TBL_検索対象.米トレーサビリティ対象区分 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICETRACEABILITY, xWorkIndex) & "'"
		End If
	End If
	
	afCreateSQL_Where_RiceTraceability = xSql
End Function

Sub asCreateSQL_Where_RiceTraceability(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICETRACEABILITY, vintWorkIndex) <> "" Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICETRACEABILITY, vintWorkIndex) = "0" Then
			'未入力の場合
			Call rSqlControlInfo.AddCommonSql(" AND (IsNull(TBL_検索対象.米トレーサビリティ対象区分, '') = '' OR TBL_検索対象.米トレーサビリティ対象区分 = '0')")
		Else
			'未入力以外の場合
			Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.米トレーサビリティ対象区分 = ?")
			Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICETRACEABILITY, vintWorkIndex), 1)	'米トレーサビリティ対象区分:Varchar(1)
		End If
	End If
	
End Sub
%>
