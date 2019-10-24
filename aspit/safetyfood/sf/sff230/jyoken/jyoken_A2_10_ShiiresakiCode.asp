<!-- Rev12.11.6 jyoken_A2_10_ShiiresakiCode.asp -->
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
<input type="text" name="txtShiiresakiCode" id="txtShiiresakiCode" maxlength="6" class="txtNum13">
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
		if (cfValidateHankakuLength_ById("txtShiiresakiCode", 6)       == false) { return false; }
		if (cfValidateIsSyokuzaiCd_ById("txtShiiresakiCode", "", true) == false) { return false; }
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
'SQLの条件文を作成する
Function afCreateSQL_Where_ShiiresakiCode(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_ShiiresakiCode = ""

	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKICODE, xWorkIndex) <> "" Then
		xSql = xSql & " AND TBL_検索対象_M.仕入先コード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHIIRESAKICODE, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_ShiiresakiCode = xSql
End Function
%>
