<!-- Rev12.11.6 jyoken_A2_13_Saiyo.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xintInitJyoken_Saiyo

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_Saiyo()
	afInitialize_Jyoken_Saiyo = False
	'初期値をセット
	xintInitJyoken_Saiyo = 1
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_Saiyo = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SAIYO, 0))
	End If
	'正常終了
	afInitialize_Jyoken_Saiyo = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_Saiyo()
%>
<input type="radio" name="rdoSaiyo" id="rdoSaiyo_1" value="1" checked><label for="rdoSaiyo_1">全て</label>
<input type="radio" name="rdoSaiyo" id="rdoSaiyo_2" value="2"        ><label for="rdoSaiyo_2">採用</label>
<input type="radio" name="rdoSaiyo" id="rdoSaiyo_3" value="3"        ><label for="rdoSaiyo_3">不採用</label>
<input type="radio" name="rdoSaiyo" id="rdoSaiyo_4" value="4"        ><label for="rdoSaiyo_4">未入力</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_Saiyo()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_Saiyo() {
	$("#rdoSaiyo_<%= xintInitJyoken_Saiyo%>").attr("checked", true);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_Saiyo() {
	$("#hidSaiyo").val( $("input[name=rdoSaiyo]:checked").val() );
	apInputJyokenCount += (($("#hidSaiyo").val()=="1") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_Saiyo()
%>
, hidSaiyo : $("#hidSaiyo").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_Saiyo()
%>
<input type="hidden" id="hidSaiyo"  name="hidSaiyo"  value="1">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_Saiyo()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Select Case aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SAIYO, xIdx)
			Case "2" : Call asCreateHtml_JyokenDisplay_Common("採用情報", "採用")
			Case "3" : Call asCreateHtml_JyokenDisplay_Common("採用情報", "不採用")
			Case "4" : Call asCreateHtml_JyokenDisplay_Common("採用情報", "未入力")
		End Select
	Next
End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_Saiyo(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_Saiyo = ""
	
	xSql = ""
	Select Case aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SAIYO, xWorkIndex)
		Case "2"
			'採用
			xSql = " AND TBL_検索対象_M.採用情報 = 1 "
		Case "3"
			'不採用
			xSql = " AND TBL_検索対象_M.採用情報 = 2 "
		Case "4"
			'未入力
			xSql = " AND TBL_検索対象_M.採用情報 = 0 "
	End Select
	
	afCreateSQL_Where_Saiyo = xSql
End Function
%>
