<!-- Rev 13.9.26 jyoken_A2_08_GyoumuyoKubun.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_GyoumuyoKubun
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_GyoumuyoKubun()
	afInitialize_Jyoken_GyoumuyoKubun = False
	'初期値をセット
	xstrInitJyoken_GyoumuyoKubun = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_GyoumuyoKubun = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GYOMUYO_KUBUN, 0)
	End If
	'正常終了
	afInitialize_Jyoken_GyoumuyoKubun = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_GyoumuyoKubun()
%>
<select name="selGyoumuyoKubun" id="selGyoumuyoKubun" style="width:100px;">
	<option value="" selected></option>
	<option value="1">家庭用</option>
	<option value="2">業務用</option>
	<option value="3">業務用小売</option>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_GyoumuyoKubun()
%>
<script type="text/javascript">
<!--
// 入力チェック、値セット処理
function afCheckAndSetJyoken_GyoumuyoKubun() {
	$("#hidGyoumuyoKubun").val( $("#selGyoumuyoKubun").val() );
	apInputJyokenCount += (($("#hidGyoumuyoKubun").val()=="") ? 0 : 1);
}
// 初期表示処理
function asInitDispJyoken_GyoumuyoKubun() {
	$("#selGyoumuyoKubun").val("<%= xstrInitJyoken_GyoumuyoKubun%>");
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_GyoumuyoKubun()
%>
, hidGyoumuyoKubun : $("#hidGyoumuyoKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_GyoumuyoKubun()
%>
<input type="hidden" id="hidGyoumuyoKubun" name="hidGyoumuyoKubun" value="">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_GyoumuyoKubun()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Select Case Trim(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GYOMUYO_KUBUN, xIdx))
			Case "1" : Call asCreateHtml_JyokenDisplay_Common("業務用区分", "家庭用")
			Case "2" : Call asCreateHtml_JyokenDisplay_Common("業務用区分", "業務用")
			Case "3" : Call asCreateHtml_JyokenDisplay_Common("業務用区分", "業務用小売")
		End Select
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_GyoumuyoKubunに差し替え)
Function afCreateSQL_Where_GyoumuyoKubun(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_GyoumuyoKubun = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GYOMUYO_KUBUN, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.業務用区分 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GYOMUYO_KUBUN, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_GyoumuyoKubun = xSql
End Function

Sub asCreateSQL_Where_GyoumuyoKubun(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GYOMUYO_KUBUN, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.業務用区分 = ?")
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GYOMUYO_KUBUN, vintWorkIndex), 1)	'業務用区分:Varchar(1)
	End If
	
End Sub
%>
