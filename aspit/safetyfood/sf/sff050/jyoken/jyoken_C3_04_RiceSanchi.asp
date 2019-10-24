<!-- Rev 13.9.26 jyoken_C3_04_RiceSanchi.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_RiceSanchi
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_RiceSanchi()
	afInitialize_Jyoken_RiceSanchi = False
	'初期値をセット
	xstrInitJyoken_RiceSanchi  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_RiceSanchi = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHI, 0)
	End If
	'正常終了
	afInitialize_Jyoken_RiceSanchi = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_RiceSanchi()
%>
<input type="text" name="txtRiceSanchi" id="txtRiceSanchi" style="width:400px;">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_RiceSanchi()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_RiceSanchi() {
	$("#txtRiceSanchi").val("<%= xstrInitJyoken_RiceSanchi%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_RiceSanchi() {
	$("#hidRiceSanchi").val( $("#txtRiceSanchi").val() );
	apInputJyokenCount += (($("#hidRiceSanchi").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_RiceSanchi()
%>
, hidRiceSanchi : afAjaxSearch_EscapeSJIS($("#hidRiceSanchi").val())
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_RiceSanchi()
%>
<input type="hidden" id="hidRiceSanchi" name="hidRiceSanchi" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_RiceSanchi()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("米原料産地情報", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHI, xIdx))
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_RiceSanchiに差し替え)
Function afCreateSQL_Where_RiceSanchi(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_RiceSanchi = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHI, xWorkIndex) <> "" Then
		xSql = xSql & " AND TBL_検索対象.米原料産地情報 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHI, xWorkIndex) & "%'"
	End If
	
	afCreateSQL_Where_RiceSanchi = xSql
End Function

Sub asCreateSQL_Where_RiceSanchi(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHI, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.米原料産地情報 Like ?")
		Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_RICESANCHI, vintWorkIndex) & "%", 202)	'米原料産地情報:Varchar(200)
	End If
	
End Sub
%>
