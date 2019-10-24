<!-- Rev 13.9.26 jyoken_C3_02_RiceDenGimu.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_RiceDenGimu
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_RiceDenGimu()
	afInitialize_Jyoken_RiceDenGimu = False
	'初期値をセット
	xstrInitJyoken_RiceDenGimu  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_RiceDenGimu = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICEDENGIMU, 0)
	End If
	'正常終了
	afInitialize_Jyoken_RiceDenGimu = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_RiceDenGimu()
%>
<input type="text" name="txtRiceDenGimu" id="txtRiceDenGimu" style="width:400px;">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_RiceDenGimu()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_RiceDenGimu() {
	$("#txtRiceDenGimu").val("<%= xstrInitJyoken_RiceDenGimu%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_RiceDenGimu() {
	$("#hidRiceDenGimu").val( $("#txtRiceDenGimu").val() );
	apInputJyokenCount += (($("#hidRiceDenGimu").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_RiceDenGimu()
%>
, hidRiceDenGimu : afAjaxSearch_EscapeSJIS($("#hidRiceDenGimu").val())
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_RiceDenGimu()
%>
<input type="hidden" id="hidRiceDenGimu" name="hidRiceDenGimu" value="">
	
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_RiceDenGimu()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("伝達義務対象原材料名", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICEDENGIMU, xIdx))
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_RiceDenGimuに差し替え)
Function afCreateSQL_Where_RiceDenGimu(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_RiceDenGimu = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICEDENGIMU, xWorkIndex) <> "" Then
		xSql = xSql & " AND TBL_検索対象.伝達義務対象原材料名 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICEDENGIMU, xWorkIndex) & "%'"
	End If
	
	afCreateSQL_Where_RiceDenGimu = xSql
End Function

Sub asCreateSQL_Where_RiceDenGimu(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICEDENGIMU, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.伝達義務対象原材料名 Like ?")
		Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICEDENGIMU, vintWorkIndex) & "%", 202)	'伝達義務対象原材料名:Varchar(200)
	End If
	
End Sub
%>
