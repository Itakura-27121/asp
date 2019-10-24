<!-- Rev 13.9.26 jyoken_A5_02_ShubetsuDosu.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ShubetsuDosu

'種別度数情報保持配列
' 列0 : 種別度数
' 列1 : 種別度数名
Dim apintShubetsuDosuCnt
Dim aparrShubetsuDosuTbl()
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ShubetsuDosu()
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_ShubetsuDosu = False
	'初期値をセット
	xstrInitJyoken_ShubetsuDosu = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_ShubetsuDosu = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHUBETSU_DOSU, 0)
	End If
	'種別度数情報取得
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
	Call xParameterList.AddNumeric(111, 4, 0)		'項目番号:Numeric(4, 0)
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintShubetsuDosuCnt, aparrShubetsuDosuTbl, "afInitialize_Jyoken_ShubetsuDosu(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Set xParameterList = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_ShubetsuDosu = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ShubetsuDosu()
	Dim xIdx
%>
<select name="selShubetsuDosu" id="selShubetsuDosu" style="width:250px;">
	<option value="" selected></option>
	<% Call csMakeTblList(aparrShubetsuDosuTbl, apintShubetsuDosuCnt, 0, 1, "") %>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ShubetsuDosu()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ShubetsuDosu() {
	$("#selShubetsuDosu").val("<%= xstrInitJyoken_ShubetsuDosu%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ShubetsuDosu() {
	if ($("#selShubetsuDosu").length != 0) {
		$("#hidShubetsuDosu").val( $("#selShubetsuDosu").val() );
		apInputJyokenCount += (($("#hidShubetsuDosu").val()=="") ? 0 : 1);
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_ShubetsuDosu()
%>
, hidShubetsuDosu : $("#hidShubetsuDosu").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ShubetsuDosu()
%>
<input type="hidden" id="hidShubetsuDosu" name="hidShubetsuDosu" value="<%= Trim(CStr(Request("hidShubetsuDosu")))%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ShubetsuDosu()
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
		Call xParameterList.AddNumeric(111, 4, 0)														'項目番号:Numeric(4, 0)
		Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHUBETSU_DOSU, xIdx), 10)	'コード:Varchar(10)
		'SQL実行
		Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_ShuruiTaste(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
			Case SQL_NG
				Set xParameterList = Nothing
				Call cfCloseDatabase
				Exit Sub
			Case SQL_SUCCESS
				Call asCreateHtml_JyokenDisplay_Common("種別度数", xTempTbl(0, 0))
		End Select
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_ShubetsuDosuに差し替え)
Function afCreateSQL_Where_ShubetsuDosu(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	xSql = ""
	
	If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHUBETSU_DOSU, xWorkIndex) <> "") Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT 'X'"
		xSql = xSql & " FROM UM_K商品マスタ基本属性部"
		xSql = xSql & " WHERE UM_K商品マスタ基本属性部.仕入先CD = " & Session("wk_ComCd")
		xSql = xSql & " AND UM_K商品マスタ基本属性部.酒類種別コード = '" & Left(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHUBETSU_DOSU, xWorkIndex),2) & "'"
		xSql = xSql & " AND UM_K商品マスタ基本属性部.酒類度数コード = '" & Right(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHUBETSU_DOSU, xWorkIndex),1) & "'"
		xSql = xSql & " AND TBL_検索対象.JIコード = UM_K商品マスタ基本属性部.JIコード"
		xSql = xSql & ")"
	End If
	
	afCreateSQL_Where_ShubetsuDosu = xSql
End Function

Sub asCreateSQL_Where_ShubetsuDosu(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHUBETSU_DOSU, vintWorkIndex) <> "") Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM UM_K商品マスタ基本属性部 WITH(NOWAIT)"
		xSql = xSql & "  WHERE UM_K商品マスタ基本属性部.仕入先CD = ?"
		xSql = xSql & "    AND UM_K商品マスタ基本属性部.酒類種別コード = ?"
		xSql = xSql & "    AND UM_K商品マスタ基本属性部.酒類度数コード = ?"
		xSql = xSql & "    AND UM_K商品マスタ基本属性部.JIコード = TBL_検索対象.JIコード"
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)														'仕入先CD:Numeric(8, 0)
		Call rSqlControlInfo.AddCommonVarchar(Left(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHUBETSU_DOSU, vintWorkIndex), 2), 2)	'酒類種別コード:Varchar(2)
		Call rSqlControlInfo.AddCommonVarchar(Right(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHUBETSU_DOSU, vintWorkIndex),1), 1)	'酒類度数コード:Varchar(1)
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
