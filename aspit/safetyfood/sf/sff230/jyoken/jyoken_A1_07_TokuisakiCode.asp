<!-- Rev12.11.6 jyoken_A1_07_TokuisakiCode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_TokuisakiCode
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_TokuisakiCode()
	afInitialize_Jyoken_TokuisakiCode = False
	'初期値をセット
	xstrInitJyoken_TokuisakiCode  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_TokuisakiCode = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOKUISAKI_CODE, 0)
	End If
	'正常終了
	afInitialize_Jyoken_TokuisakiCode = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_TokuisakiCode()
%>
<input type="text" name="txtTokuisakiCode" id="txtTokuisakiCode" value="" maxlength="8" class="txtNum13">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_TokuisakiCode()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_TokuisakiCode() {
	$("#txtTokuisakiCode").val("<%= xstrInitJyoken_TokuisakiCode%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_TokuisakiCode() {
	if (cfValidateHankakuLength_ById("txtTokuisakiCode", 8)       == false) { return false; }
	if (cfValidateIsSyokuzaiCd_ById("txtTokuisakiCode", "", true) == false) { return false; }
	$("#hidTokuisakiCode").val( $("#txtTokuisakiCode").val() );
	apInputJyokenCount += (($("#hidTokuisakiCode").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_TokuisakiCode()
%>
, hidTokuisakiCode : $("#hidTokuisakiCode").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_TokuisakiCode()
%>
<input type="hidden" id="hidTokuisakiCode" name="hidTokuisakiCode" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_TokuisakiCode()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("得意先ｺｰﾄﾞ", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOKUISAKI_CODE, xIdx))
	Next
End Sub
%>

<%
'SQLの条件文を作成する
Function afCreateSQL_Where_TokuisakiCode(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_TokuisakiCode = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOKUISAKI_CODE, xWorkIndex) <> "" Then
		xSql = ""
		xSql = xSql & " AND TBL_検索対象_H.見積先 = 1 "
		xSql = xSql & " AND TBL_検索対象_H.得意先コード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOKUISAKI_CODE, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_TokuisakiCode = xSql
End Function
%>
