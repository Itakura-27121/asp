<!-- Rev 13.9.26 jyoken_A5_03_ShuruiType1.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ShuruiType1

'酒類タイプⅠ情報保持配列
' 列0 : 酒類タイプⅠ
' 列1 : 酒類タイプⅠ名
Dim apintShuruiType1Cnt
Dim aparrShuruiType1Tbl()
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ShuruiType1()
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_ShuruiType1 = False
	'初期値をセット
	xstrInitJyoken_ShuruiType1 = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_ShuruiType1 = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TYPE1, 0)
	End If
	'酒類タイプⅠ情報取得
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
	Call xParameterList.AddNumeric(102, 4, 0)		'項目番号:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintShuruiType1Cnt, aparrShuruiType1Tbl, "afInitialize_Jyoken_ShuruiType1(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Jyoken_ShuruiType1(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Exit Function
		Case SQL_DATA_NONE
			afInitialize_Jyoken_ShuruiType1 = True
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_ShuruiType1 = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ShuruiType1()
	Dim xIdx
%>
<select name="selShuruiType1" id="selShuruiType1" style="width:200px;">
	<option value="" selected></option>
	<% Call csMakeTblList(aparrShuruiType1Tbl, apintShuruiType1Cnt, 0, 1, "") %>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ShuruiType1()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ShuruiType1() {
	$("#selShuruiType1").val("<%= xstrInitJyoken_ShuruiType1%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ShuruiType1() {
	if ($("#selShuruiType1").length != 0) {
		$("#hidShuruiType1").val( $("#selShuruiType1").val() );
		apInputJyokenCount += (($("#hidShuruiType1").val()=="") ? 0 : 1);
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_ShuruiType1()
%>
, hidShuruiType1 : $("#hidShuruiType1").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ShuruiType1()
%>
<input type="hidden" id="hidShuruiType1" name="hidShuruiType1" value="<%= Trim(CStr(Request("hidShuruiType1")))%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ShuruiType1()
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_ShuruiType1(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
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
		Call xParameterList.AddNumeric(102, 4, 0)														'項目番号:Numeric(4, 0)
		Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TYPE1, xIdx), 10)	'コード:Varchar(10)
		'SQL実行
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_ShuruiType1(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Exit Sub
			Case SQL_SUCCESS
				Call asCreateHtml_JyokenDisplay_Common("酒類タイプⅠ", xTempTbl(0, 0))
		End Select
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_ShuruiType1に差し替え)
Function afCreateSQL_Where_ShuruiType1(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TYPE1, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.酒類分類コード中 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TYPE1, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_ShuruiType1 = xSql
End Function

Sub asCreateSQL_Where_ShuruiType1(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TYPE1, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.酒類分類コード中 = ?")
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHURUI_TYPE1, vintWorkIndex), 2)	'酒類分類コード中:Varchar(2)
	End If
	
End Sub
%>
