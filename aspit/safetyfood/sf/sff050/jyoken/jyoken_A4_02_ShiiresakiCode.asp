<!-- Rev 16.11.16 jyoken_A4_02_ShiiresakiCode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ShiiresakiCode
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ShiiresakiCode()
	afInitialize_Jyoken_ShiiresakiCode = False
	'初期値をセット
	xstrInitJyoken_ShiiresakiCode  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_ShiiresakiCode = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKICODE, 0)
	End If
	'正常終了
	afInitialize_Jyoken_ShiiresakiCode = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ShiiresakiCode()
%>
<input type="text" name="txtShiiresakiCode" id="txtShiiresakiCode" maxlength="6" class="txtNum13 txt_left">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ShiiresakiCode()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ShiiresakiCode() {
	$("#txtShiiresakiCode").val("<%= xstrInitJyoken_ShiiresakiCode%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ShiiresakiCode() {
	if ($("#txtShiiresakiCode").length != 0) {
		//if (csFuncIsCode($("#txtShiiresakiCode")[0]) == false) { return false; }
		if (csFuncChkLength($("#txtShiiresakiCode")[0], 6) == false) { return false; }
		$("#hidShiiresakiCode").val( $("#txtShiiresakiCode").val() );
		apInputJyokenCount += (($("#hidShiiresakiCode").val()=="") ? 0 : 1);
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_ShiiresakiCode()
%>
, hidShiiresakiCode : $("#hidShiiresakiCode").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ShiiresakiCode()
%>
<input type="hidden" id="hidShiiresakiCode" name="hidShiiresakiCode" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ShiiresakiCode()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("仕入先ｺｰﾄﾞ", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKICODE, xIdx))
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_ShiiresakiCodeに差し替え)
Function afCreateSQL_Where_ShiiresakiCode(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_ShiiresakiCode = ""
	
	'検索対象が"自会計"以外の場合は検索条件としない ←2012/11/01 コメントアウト
	'If Trim(CStr(Request("hidSearchTarget"))) <> "1" Then Exit Function
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKICODE, xWorkIndex) <> "" Then
		xSql = xSql & " AND EXISTS (SELECT 'X'"
		xSql = xSql & "               FROM UM_K商品マスタ仕入先別属性部"
		xSql = xSql & "              WHERE UM_K商品マスタ仕入先別属性部.仕入先CD = " & Session("wk_ComCd")
		xSql = xSql & "                AND (   (    UM_K商品マスタ仕入先別属性部.旧_仕入先コード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKICODE, xWorkIndex) & "'"
		xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.旧_適用開始日  <= '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
		xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.新_適用開始日   > '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
		xSql = xSql & "                        )"
		xSql = xSql & "                     OR (    UM_K商品マスタ仕入先別属性部.新_仕入先コード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKICODE, xWorkIndex) & "'"
		xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.新_適用開始日  <= '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
		xSql = xSql & "                        )"
		xSql = xSql & "                    )"
		xSql = xSql & "                AND UM_K商品マスタ仕入先別属性部.会計単位 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, xWorkIndex) & "'"
		xSql = xSql & "                AND TBL_検索対象.JIコード = UM_K商品マスタ仕入先別属性部.JIコード"
		xSql = xSql & "            )"
	End If
	
	afCreateSQL_Where_ShiiresakiCode = xSql
End Function

Sub asCreateSQL_Where_ShiiresakiCode(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKICODE, vintWorkIndex) <> "" Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM UM_K商品マスタ仕入先別属性部 WITH(NOLOCK)"
		xSql = xSql & "  WHERE UM_K商品マスタ仕入先別属性部.仕入先CD = ?"
		xSql = xSql & "    AND"
		xSql = xSql & " ("
		xSql = xSql & "   (    UM_K商品マスタ仕入先別属性部.旧_仕入先コード = ?"
		xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.旧_適用開始日  <= ?"
		xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.新_適用開始日   > ?"
		xSql = xSql & "   )"
		xSql = xSql & " OR "
		xSql = xSql & "   (    UM_K商品マスタ仕入先別属性部.新_仕入先コード = ?"
		xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.新_適用開始日  <= ?"
		xSql = xSql & "   )"
		xSql = xSql & " )"
		xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.会計単位 = ?"
		xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.JIコード = TBL_検索対象.JIコード"
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)																'仕入先CD:Numeric(8, 0)
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKICODE, vintWorkIndex), 8)					'旧_仕入先コード:Varchar(8)
		Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'旧_適用開始日:Varchar(8)
		Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKICODE, vintWorkIndex), 8)					'新_仕入先コード:Varchar(8)
		Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, vintWorkIndex), 2)					'会計単位:Varchar(2)
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
