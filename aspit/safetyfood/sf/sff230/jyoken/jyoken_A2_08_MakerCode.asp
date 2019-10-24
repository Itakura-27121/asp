<!-- Rev12.11.6 jyoken_A2_08_MakerCode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_MakerCode
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_MakerCode()
	afInitialize_Jyoken_MakerCode = False
	'初期値をセット
	xstrInitJyoken_MakerCode  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_MakerCode = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKCODE, 0)
	End If
	'正常終了
	afInitialize_Jyoken_MakerCode = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_MakerCode()
%>
<input type="text" name="txtMakerCode" id="txtMakerCode" value="" maxlength="5" class="txtNum13">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_MakerCode()
%>
<script type="text/javascript">
<!--
// 入力チェック、値セット処理
function afCheckAndSetJyoken_MakerCode() {
	if ($("#txtMakerCode").length != 0) {
		if (cfValidateHankakuLength_ById("txtMakerCode", 5)       == false) { return false; }
		if (cfValidateIsSyokuzaiCd_ById("txtMakerCode", "", true) == false) { return false; }
		$("#hidMakerCode").val( $("#txtMakerCode").val() );
		apInputJyokenCount += (($("#hidMakerCode").val()=="") ? 0 : 1);
	}
}
// 初期表示処理
function asInitDispJyoken_MakerCode() {
	$("#txtMakerCode").val("<%= xstrInitJyoken_MakerCode%>");
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_MakerCode()
%>
, hidMakerCode : $("#hidMakerCode").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_MakerCode()
%>
<input type="hidden" id="hidMakerCode" name="hidMakerCode" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_MakerCode()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("ﾒｰｶｰｺｰﾄﾞ", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKCODE, xIdx))
	Next
End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_MakerCode(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_MakerCode = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKCODE, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象_M.メーカーコード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKCODE, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_MakerCode = xSql
End Function
%>
