<!-- Rev12.11.6 jyoken_A2_06_JanMakerCode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_JanMakerCode
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_JanMakerCode()
	afInitialize_Jyoken_JanMakerCode = False
	'初期値をセット
	xstrInitJyoken_JanMakerCode  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_JanMakerCode = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKCODE, 0)
	End If
	'正常終了
	afInitialize_Jyoken_JanMakerCode = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_JanMakerCode()
%>
<input type="text" name="txtJanMakerCode" id="txtJanMakerCode" value="" maxlength="9" class="txtNum13">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_JanMakerCode()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_JanMakerCode() {
	$("#txtJanMakerCode").val("<%= xstrInitJyoken_JanMakerCode%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_JanMakerCode() {
	if (cfValidateHankakuLength_ById("txtJanMakerCode", 9)       == false) { return false; }
	if (cfValidateIsSyokuzaiCd_ById("txtJanMakerCode", "", true) == false) { return false; }
	$("#hidJanMakerCode").val( $("#txtJanMakerCode").val() );
	apInputJyokenCount += (($("#hidJanMakerCode").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_JanMakerCode()
%>
, hidJanMakerCode : $("#hidJanMakerCode").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_JanMakerCode()
%>
<input type="hidden" id="hidJanMakerCode" name="hidJanMakerCode" value="">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_JanMakerCode()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("JANﾒｰｶｰｺｰﾄﾞ", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKCODE, xIdx))
	Next
End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_JanMakerCode(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_JanMakerCode = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKCODE, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象_S.JANメーカーコード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_JANMKCODE, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_JanMakerCode = xSql
End Function
%>
