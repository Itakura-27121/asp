<!-- Rev 13.9.26 jyoken_A5_04_JiiShuruiBunrui.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_JiiShuruiBunrui

'ＪＩＩ酒類分類情報保持配列
' 列0 : ＪＩＩ酒類分類
' 列1 : ＪＩＩ酒類分類名
Dim apintJiiShuruiBunruiCnt
Dim aparrJiiShuruiBunruiTbl()
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_JiiShuruiBunrui()
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_JiiShuruiBunrui = False
	'初期値をセット
	xstrInitJyoken_JiiShuruiBunrui = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_JiiShuruiBunrui = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JII_SHURUI_BUNRUI, 0)
	End If
	'ＪＩＩ酒類分類情報取得
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [コード]"
	xSql = xSql & ",[名称]"
	xSql = xSql & " FROM [MNT_DFSマスタコードリスト] WITH(NOLOCK)"
	xSql = xSql & " WHERE [システム識別] = ?"
	xSql = xSql & " AND [項目番号] = ?"
	xSql = xSql & " ORDER BY"
	xSql = xSql & " [コード]"
	Call xParameterList.AddVarchar("F", 1)			'システム識別:Varchar(1)
	Call xParameterList.AddNumeric(111, 4, 0)		'項目番号:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintJiiShuruiBunruiCnt, aparrJiiShuruiBunruiTbl, _
		"afInitialize_Jyoken_JiiShuruiBunrui(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_JiiShuruiBunrui = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_JiiShuruiBunrui()
	Dim xIdx
%>
<select name="selJiiShuruiBunrui" id="selJiiShuruiBunrui" style="width:250px;">
	<option value="" selected></option>
	<% Call csMakeTblList(aparrJiiShuruiBunruiTbl, apintJiiShuruiBunruiCnt, 0, 1, "") %>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_JiiShuruiBunrui()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_JiiShuruiBunrui() {
	$("#selJiiShuruiBunrui").val("<%= xstrInitJyoken_JiiShuruiBunrui%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_JiiShuruiBunrui() {
	if ($("#selJiiShuruiBunrui").length != 0) {
		$("#hidJiiShuruiBunrui").val( $("#selJiiShuruiBunrui").val() );
		apInputJyokenCount += (($("#hidJiiShuruiBunrui").val()=="") ? 0 : 1);
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_JiiShuruiBunrui()
%>
, hidJiiShuruiBunrui : $("#hidJiiShuruiBunrui").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_JiiShuruiBunrui()
%>
<input type="hidden" id="hidJiiShuruiBunrui" name="hidJiiShuruiBunrui" value="<%= Trim(CStr(Request("hidJiiShuruiBunrui")))%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_JiiShuruiBunrui()
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xTempTbl()
	Dim xTempCnt
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_JiiShuruiBunrui(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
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
		Call xParameterList.AddVarchar("F", 1)																'システム識別:Varchar(1)
		Call xParameterList.AddNumeric(111, 4, 0)															'項目番号:Numeric(4, 0)
		Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JII_SHURUI_BUNRUI, xIdx), 10)	'コード:Varchar(10)
		'SQL実行
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_JiiShuruiBunrui(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Exit Sub
			Case SQL_SUCCESS
				Call asCreateHtml_JyokenDisplay_Common("ＪＩＩ酒類分類", xTempTbl(0, 0))
		End Select
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_JiiShuruiBunruiに差し替え)
Function afCreateSQL_Where_JiiShuruiBunrui(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	xSql = ""
	
	If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JII_SHURUI_BUNRUI, xWorkIndex) <> "") Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT 'X'"
		xSql = xSql & " FROM M_DFS商品情報_酒類_調理_価格"
		xSql = xSql & " WHERE M_DFS商品情報_酒類_調理_価格.酒類分類 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JII_SHURUI_BUNRUI, xWorkIndex) & "'"
		xSql = xSql & " AND TBL_検索対象.JIコード = M_DFS商品情報_酒類_調理_価格.JIコード"
		xSql = xSql & ")"
	End If
	
	afCreateSQL_Where_JiiShuruiBunrui = xSql
End Function

Sub asCreateSQL_Where_JiiShuruiBunrui(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JII_SHURUI_BUNRUI, vintWorkIndex) <> "") Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM M_DFS商品情報_酒類_調理_価格 WITH(NOWAIT)"
		xSql = xSql & "  WHERE M_DFS商品情報_酒類_調理_価格.酒類分類 = ?"
		xSql = xSql & "    AND M_DFS商品情報_酒類_調理_価格.JIコード = TBL_検索対象.JIコード"
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JII_SHURUI_BUNRUI, vintWorkIndex), 4)	'酒類分類:Varchar(4)
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
