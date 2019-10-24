<!-- Rev 13.9.26 jyoken_A5_01_ShuruiTaste.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ShuruiTaste

'酒類　味情報保持配列
' 列0 : 酒類　味
' 列1 : 酒類　味名
Dim apintShuruiTasteCnt
Dim aparrShuruiTasteTbl()
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ShuruiTaste()
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_ShuruiTaste = False
	'初期値をセット
	xstrInitJyoken_ShuruiTaste = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_ShuruiTaste = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TASTE, 0)
	End If
	'酒類　味情報取得
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [コード]"
	xSql = xSql & ",[名称]"
	xSql = xSql & " FROM [MNT_DFSマスタコードリスト] WITH(NOLOCK)"
	xSql = xSql & " WHERE [システム識別] = ?"
	xSql = xSql & " AND [識別CD] = ?"
	xSql = xSql & " AND [項目番号] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [コード]"
	Call xParameterList.AddVarchar("K", 1)			'システム識別:Varchar(1)
	Call xParameterList.AddNumeric(0, 1, 0)			'識別CD:Numeric(1, 0)
	Call xParameterList.AddNumeric(101, 4, 0)		'項目番号:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintShuruiTasteCnt, aparrShuruiTasteTbl, "afInitialize_Jyoken_ShuruiTaste(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Jyoken_ShuruiTaste(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			afInitialize_Jyoken_ShuruiTaste = True
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_ShuruiTaste = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ShuruiTaste()
	Dim xIdx
%>
<select name="selShuruiTaste" id="selShuruiTaste" style="width:200px;">
	<option value="" selected></option>
	<% Call csMakeTblList(aparrShuruiTasteTbl, apintShuruiTasteCnt, 0, 1, "") %>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ShuruiTaste()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ShuruiTaste() {
	$("#selShuruiTaste").val("<%= xstrInitJyoken_ShuruiTaste%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ShuruiTaste() {
	if ($("#selShuruiTaste").length != 0) {
		$("#hidShuruiTaste").val( $("#selShuruiTaste").val() );
		apInputJyokenCount += (($("#hidShuruiTaste").val()=="") ? 0 : 1);
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_ShuruiTaste()
%>
, hidShuruiTaste : $("#hidShuruiTaste").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ShuruiTaste()
%>
<input type="hidden" id="hidShuruiTaste" name="hidShuruiTaste" value="<%= Trim(CStr(Request("hidShuruiTaste")))%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ShuruiTaste()
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_ShuruiTaste(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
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
		xSql = xSql & " AND [識別CD] = ?"
		xSql = xSql & " AND [項目番号] = ?"
		xSql = xSql & " AND [コード] = ?"
		Call xParameterList.AddVarchar("K", 1)															'システム識別:Varchar(1)
		Call xParameterList.AddNumeric(0, 1, 0)															'識別CD:Numeric(1, 0)
		Call xParameterList.AddNumeric(101, 4, 0)														'項目番号:Numeric(4, 0)
		Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TASTE, xIdx), 10)	'コード:Varchar(10)
		'SQL実行
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_ShuruiTaste(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Exit Sub
			Case SQL_SUCCESS
				Call asCreateHtml_JyokenDisplay_Common("酒類味", xTempTbl(0, 0))
		End Select
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_ShuruiTasteに差し替え)
Function afCreateSQL_Where_ShuruiTaste(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TASTE, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.酒類分類コード大 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TASTE, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_ShuruiTaste = xSql
End Function

Sub asCreateSQL_Where_ShuruiTaste(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TASTE, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.酒類分類コード大 = ?")
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TASTE, vintWorkIndex), 2)	'酒類分類コード大:Varchar(2)
	End If
	
End Sub
%>
