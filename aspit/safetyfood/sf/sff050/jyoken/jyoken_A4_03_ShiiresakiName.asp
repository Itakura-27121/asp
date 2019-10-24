<!-- Rev 13.9.26 jyoken_A4_03_ShiiresakiName.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ShiiresakiName
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ShiiresakiName()
	afInitialize_Jyoken_ShiiresakiName = False
	'初期値をセット
	xstrInitJyoken_ShiiresakiName  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_ShiiresakiName = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, 0)
	End If
	'正常終了
	afInitialize_Jyoken_ShiiresakiName = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ShiiresakiName()
%>
<input type="text" name="txtShiiresakiName" id="txtShiiresakiName" maxlength="50" style="width:200px;">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ShiiresakiName()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ShiiresakiName() {
	$("#txtShiiresakiName").val("<%= xstrInitJyoken_ShiiresakiName%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ShiiresakiName() {
	if ($("#txtShiiresakiName").length != 0) {
		if (csFuncChkLength($("#txtShiiresakiName")[0], 50) == false) { return false; }
		$("#hidShiiresakiName").val( $("#txtShiiresakiName").val() );
		apInputJyokenCount += (($("#hidShiiresakiName").val()=="") ? 0 : 1);
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_ShiiresakiName()
%>
, hidShiiresakiName : afAjaxSearch_EscapeSJIS($("#hidShiiresakiName").val())
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ShiiresakiName()
%>
<input type="hidden" id="hidShiiresakiName"    name="hidShiiresakiName"    value="">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ShiiresakiName()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("仕入先名", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, xIdx))
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_ShiiresakiNameに差し替え)
Function afCreateSQL_Where_ShiiresakiName(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_ShiiresakiName = ""
	
	'検索対象が"自会計"以外の場合は検索条件としない ←2012/11/01 コメントアウト
	'If Trim(CStr(Request("hidSearchTarget"))) <> "1" Then Exit Function
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, xWorkIndex) <> "" Then
		xSql = xSql & " AND EXISTS (SELECT 'X'"
		xSql = xSql & "               FROM UM_K商品マスタ仕入先別属性部"
		xSql = xSql & "              WHERE UM_K商品マスタ仕入先別属性部.仕入先CD = " & Session("wk_ComCd")
		xSql = xSql & "                AND (   (    EXISTS (SELECT 'X'"
		xSql = xSql & "                                       FROM UM_K仕入先マスタ"
		xSql = xSql & "                                      WHERE UM_K仕入先マスタ.仕入先CD = " & Session("wk_ComCd")
		xSql = xSql & "                                        AND UM_K仕入先マスタ.会計単位 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, xWorkIndex) & "'"
		xSql = xSql & "                                        AND UM_K仕入先マスタ.仕入先名_検索用 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, xWorkIndex) & "'"
		xSql = xSql & "                                        AND UM_K商品マスタ仕入先別属性部.旧_仕入先コード = UM_K仕入先マスタ.仕入先コード"
		xSql = xSql & "                                    )"
		xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.旧_適用開始日 <= '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
		xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.新_適用開始日  > '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
		xSql = xSql & "                        )"
		xSql = xSql & "                     OR (    EXISTS (SELECT 'X'"
		xSql = xSql & "                                       FROM UM_K仕入先マスタ"
		xSql = xSql & "                                      WHERE UM_K仕入先マスタ.仕入先CD = " & Session("wk_ComCd")
		xSql = xSql & "                                        AND UM_K仕入先マスタ.会計単位 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, xWorkIndex) & "'"
		xSql = xSql & "                                        AND UM_K仕入先マスタ.仕入先名_検索用 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, xWorkIndex) & "'"
		xSql = xSql & "                                        AND UM_K商品マスタ仕入先別属性部.新_仕入先コード = UM_K仕入先マスタ.仕入先コード"
		xSql = xSql & "                                    )"
		xSql = xSql & "                         AND UM_K商品マスタ仕入先別属性部.新_適用開始日 <= '" & Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, xWorkIndex), "/", "") & "'"
		xSql = xSql & "                        )"
		xSql = xSql & "                    )"
		xSql = xSql & "                AND UM_K商品マスタ仕入先別属性部.会計単位 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, xWorkIndex) & "'"
		xSql = xSql & "                AND TBL_検索対象.JIコード = UM_K商品マスタ仕入先別属性部.JIコード"
		xSql = xSql & "            )"
	End If
	
	afCreateSQL_Where_ShiiresakiName = xSql
End Function

Sub asCreateSQL_Where_ShiiresakiName(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, vintWorkIndex) <> "" Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM UM_K商品マスタ仕入先別属性部 WITH(NOLOCK)"
		xSql = xSql & "  WHERE UM_K商品マスタ仕入先別属性部.仕入先CD = ?"
		xSql = xSql & "    AND"
		xSql = xSql & " ("
		xSql = xSql & "   (EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM UM_K仕入先マスタ WITH(NOLOCK)"
		xSql = xSql & "  WHERE UM_K仕入先マスタ.仕入先CD = ?"
		xSql = xSql & "    AND UM_K仕入先マスタ.会計単位 = ?"
		xSql = xSql & "    AND UM_K仕入先マスタ.仕入先名_検索用 Like ?"
		xSql = xSql & "    AND UM_K仕入先マスタ.仕入先コード = UM_K商品マスタ仕入先別属性部.旧_仕入先コード"
		xSql = xSql & ")"
		xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.旧_適用開始日 <= ?"
		xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.新_適用開始日  > ?"
		xSql = xSql & "   )"
		xSql = xSql & " OR "
		xSql = xSql & "   (EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM UM_K仕入先マスタ WITH(NOLOCK)"
		xSql = xSql & "  WHERE UM_K仕入先マスタ.仕入先CD = ?"
		xSql = xSql & "    AND UM_K仕入先マスタ.会計単位 = ?"
		xSql = xSql & "    AND UM_K仕入先マスタ.仕入先名_検索用 Like ?"
		xSql = xSql & "    AND UM_K仕入先マスタ.仕入先コード = UM_K商品マスタ仕入先別属性部.新_仕入先コード"
		xSql = xSql & ")"
		xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.新_適用開始日 <= ?"
		xSql = xSql & "   )"
		xSql = xSql & " )"
		xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.会計単位 = ?"
		xSql = xSql & "    AND UM_K商品マスタ仕入先別属性部.JIコード = TBL_検索対象.JIコード"
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)																'仕入先CD:Numeric(8, 0)
		Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)																'仕入先CD:Numeric(8, 0)
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, vintWorkIndex), 2)					'会計単位:Varchar(2)
		Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, vintWorkIndex) & "%", 77)	'仕入先名_検索用:Varchar(76)
		Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'旧_適用開始日:Varchar(8)
		Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
		Call rSqlControlInfo.AddCommonNumeric(Session("wk_ComCD"), 8, 0)																'仕入先CD:Numeric(8, 0)
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, vintWorkIndex), 2)					'会計単位:Varchar(2)
		Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKINAME, vintWorkIndex) & "%", 77)	'仕入先名_検索用:Varchar(76)
		Call rSqlControlInfo.AddCommonVarchar(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIJYUNDATE, vintWorkIndex), "/", ""), 8)	'新_適用開始日:Varchar(8)
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KAIKEITANNI, vintWorkIndex), 2)					'会計単位:Varchar(2)
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
