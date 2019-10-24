<!-- Rev 13.9.26 jyoken_A3_06_Huteikan.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xintInitJyoken_Huteikan

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_Huteikan()
	afInitialize_Jyoken_Huteikan = False
	'初期値をセット
	xintInitJyoken_Huteikan = 1
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xintInitJyoken_Huteikan = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HUTEIKAN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_Huteikan = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_Huteikan()
%>
<input type="radio" name="rdoHuteikan" id="rdoHuteikan_1" value="1" checked><label for="rdoHuteikan_1">不定貫含む</label>
<input type="radio" name="rdoHuteikan" id="rdoHuteikan_2" value="2"        ><label for="rdoHuteikan_2">不定貫のみ</label>
<input type="radio" name="rdoHuteikan" id="rdoHuteikan_3" value="3"        ><label for="rdoHuteikan_3">不定貫除く</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_Huteikan()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_Huteikan() {
	$("#rdoHuteikan_<%= xintInitJyoken_Huteikan%>").attr("checked", true);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_Huteikan() {
	$("#hidHuteikan").val( $("input[name=rdoHuteikan]:checked").val() );
	apInputJyokenCount += (($("#hidHuteikan").val()=="1") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_Huteikan()
%>
, hidHuteikan : $("#hidHuteikan").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_Huteikan()
%>
<input type="hidden" id="hidHuteikan"  name="hidHuteikan"  value="1">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_Huteikan()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Select Case aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HUTEIKAN, xIdx)
			Case "2" : Call asCreateHtml_JyokenDisplay_Common("不定貫", "不定貫のみ")
			Case "3" : Call asCreateHtml_JyokenDisplay_Common("不定貫", "不定貫除く")
		End Select
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_Huteikanに差し替え)
Function afCreateSQL_Where_Huteikan(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_Huteikan = ""
	
	xSql = ""
	Select Case aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HUTEIKAN, xWorkIndex)
		Case "2"
			xSql = " AND TBL_検索対象.不定貫 IN (1, 5)"
		Case "3"
			xSql = " AND TBL_検索対象.不定貫 NOT IN (1, 5)"
	End Select
	
	afCreateSQL_Where_Huteikan = xSql
End Function

Sub asCreateSQL_Where_Huteikan(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	Select Case aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_HUTEIKAN, vintWorkIndex)
		Case "2"
			Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.不定貫 IN (1, 5)")
		Case "3"
			Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.不定貫 NOT IN (1, 5)")
	End Select
	
End Sub
%>
