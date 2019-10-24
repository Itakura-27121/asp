<!-- Rev 13.9.26 jyoken_A2_01_ShohinBumon.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ShohinBumon
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ShohinBumon()
	afInitialize_Jyoken_ShohinBumon = False
	'初期値をセット
	xstrInitJyoken_ShohinBumon = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_ShohinBumon = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHOHINBUMON, 0)
	End If
	'正常終了
	afInitialize_Jyoken_ShohinBumon = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ShohinBumon()
%>
<select name="selShohinBumon" id="selShohinBumon" style="width:100px;">
	<option value="" selected></option>
	<option value="0">容器</option>
	<option value="2">加食</option>
	<option value="3">酒類</option>
	<option value="4">麦酒</option>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ShohinBumon()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ShohinBumon() {
	$("#selShohinBumon").val("<%= xstrInitJyoken_ShohinBumon%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ShohinBumon() {
	if ($("#selShohinBumon").length != 0) {
		$("#hidShohinBumon").val( $("#selShohinBumon").val() );
		apInputJyokenCount += (($("#hidShohinBumon").val()=="") ? 0 : 1);
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_ShohinBumon()
%>
, hidShohinBumon : $("#hidShohinBumon").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ShohinBumon()
%>
<input type="hidden" id="hidShohinBumon" name="hidShohinBumon" value="">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ShohinBumon()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Select Case Trim(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHOHINBUMON, xIdx))
			Case "0" : Call asCreateHtml_JyokenDisplay_Common("商品部門", "容器")
			Case "2" : Call asCreateHtml_JyokenDisplay_Common("商品部門", "加食")
			Case "3" : Call asCreateHtml_JyokenDisplay_Common("商品部門", "酒類")
			Case "4" : Call asCreateHtml_JyokenDisplay_Common("商品部門", "麦酒")
		End Select
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_ShohinBumonに差し替え)
Function afCreateSQL_Where_ShohinBumon(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_ShohinBumon = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHOHINBUMON, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.商品部門 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHOHINBUMON, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_ShohinBumon = xSql
End Function

Sub asCreateSQL_Where_ShohinBumon(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHOHINBUMON, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.商品部門 = ?")
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHOHINBUMON, vintWorkIndex), 1)	'商品部門:Varchar(1)
	End If
	
End Sub
%>
