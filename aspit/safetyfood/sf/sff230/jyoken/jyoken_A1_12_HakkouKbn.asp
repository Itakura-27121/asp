<!-- Rev12.11.6 jyoken_A1_12_HakkouKbn.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xintInitJyoken_HakkouKbn

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_HakkouKbn()
	afInitialize_Jyoken_HakkouKbn = False
	'初期値をセット
	xintInitJyoken_HakkouKbn = 1
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_HakkouKbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HAKKOU_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_HakkouKbn = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_HakkouKbn()
%>
<input type="radio" name="rdoHakkouKbn" id="rdoHakkouKbn_1" value="1" checked><label for="rdoHakkouKbn_1">全て</label>
<input type="radio" name="rdoHakkouKbn" id="rdoHakkouKbn_2" value="2"        ><label for="rdoHakkouKbn_2">発行済のみ</label>
<input type="radio" name="rdoHakkouKbn" id="rdoHakkouKbn_3" value="3"        ><label for="rdoHakkouKbn_3">未発行のみ</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_HakkouKbn()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_HakkouKbn() {
	$("#rdoHakkouKbn_<%= xintInitJyoken_HakkouKbn%>").attr("checked", true);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_HakkouKbn() {
	$("#hidHakkouKbn").val( $("input[name=rdoHakkouKbn]:checked").val() );
	apInputJyokenCount += (($("#hidHakkouKbn").val()=="1") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_HakkouKbn()
%>
, hidHakkouKbn : $("#hidHakkouKbn").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_HakkouKbn()
%>
<input type="hidden" id="hidHakkouKbn"  name="hidHakkouKbn"  value="1">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_HakkouKbn()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Select Case aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HAKKOU_KUBUN, xIdx)
			Case "2" : Call asCreateHtml_JyokenDisplay_Common("発行区分", "発行済のみ")
			Case "3" : Call asCreateHtml_JyokenDisplay_Common("発行区分", "未発行のみ")
		End Select
	Next
End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_HakkouKbn(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_HakkouKbn = ""
	
	xSql = ""
	Select Case aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HAKKOU_KUBUN, xWorkIndex)
		Case "2"
			'発行済
			xSql = " AND TBL_検索対象_H.発行区分 = 1 "
		Case "3"
			'未発行
			xSql = " AND TBL_検索対象_H.発行区分 = 0 "
	End Select
	
	afCreateSQL_Where_HakkouKbn = xSql
End Function
%>
