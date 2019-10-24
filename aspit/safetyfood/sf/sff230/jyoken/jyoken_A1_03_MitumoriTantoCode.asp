<!-- Rev12.11.6 jyoken_A1_03_MitumoriTantoCode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_MitumoriTantoCode
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_MitumoriTantoCode()
	afInitialize_Jyoken_MitumoriTantoCode = False
	'初期値をセット
	xstrInitJyoken_MitumoriTantoCode  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_MitumoriTantoCode = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_CODE, 0)
	End If
	'正常終了
	afInitialize_Jyoken_MitumoriTantoCode = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_MitumoriTantoCode()
%>
<input type="text" name="txtMitumoriTantoCode" id="txtMitumoriTantoCode" value="" maxlength="7" class="txtNum13">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_MitumoriTantoCode()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_MitumoriTantoCode() {
	$("#txtMitumoriTantoCode").val("<%= xstrInitJyoken_MitumoriTantoCode%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_MitumoriTantoCode() {

	if ($("#chkIncMitumoriTantoChk").attr("checked")==false){
		if (cfValidateHankakuLength_ById("txtMitumoriTantoCode", 7)       == false) { return false; }
		if (cfValidateIsSyokuzaiCd_ById("txtMitumoriTantoCode", "", true) == false) { return false; }
		$("#hidMitumoriTantoCode").val( $("#txtMitumoriTantoCode").val() );
		apInputJyokenCount += (($("#hidMitumoriTantoCode").val()=="") ? 0 : 1);
	}else{
		$("#hidMitumoriTantoCode").val("");
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_MitumoriTantoCode()
%>
, hidMitumoriTantoCode : $("#hidMitumoriTantoCode").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_MitumoriTantoCode()
%>
<input type="hidden" id="hidMitumoriTantoCode" name="hidMitumoriTantoCode" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_MitumoriTantoCode()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("見積書担当者ｺｰﾄﾞ", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_CODE, xIdx))
	Next
End Sub
%>

<%
'SQLの条件文を作成する
Function afCreateSQL_Where_MitumoriTantoCode(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_MitumoriTantoCode = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_CODE, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象_H.見積ユーザID = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MITUMORITANTO_CODE, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_MitumoriTantoCode = xSql
End Function
%>
