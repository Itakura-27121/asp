<!-- Rev 16.11.16 jyoken_A2_07_ToukeiCode.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ToukeiCode
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ToukeiCode()
	afInitialize_Jyoken_ToukeiCode = False
	'初期値をセット
	xstrInitJyoken_ToukeiCode  = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_ToukeiCode = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEICODE, 0)
	End If
	'正常終了
	afInitialize_Jyoken_ToukeiCode = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ToukeiCode()
%>
<input type="text" name="txtToukeiCode" id="txtToukeiCode" maxlength="7" class="txtNum13 txt_left">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ToukeiCode()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ToukeiCode() {
	$("#txtToukeiCode").val("<%= xstrInitJyoken_ToukeiCode%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ToukeiCode() {
	if ($("#txtToukeiCode").length != 0) {
		//if (csFuncIsCode($("#txtToukeiCode")[0]) == false) { return false; }
		if (csFuncChkLength($("#txtToukeiCode")[0], 7) == false) { return false; }
		$("#hidToukeiCode").val( $("#txtToukeiCode").val() );
		apInputJyokenCount += (($("#hidToukeiCode").val()=="") ? 0 : 1);
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_ToukeiCode()
%>
, hidToukeiCode : $("#hidToukeiCode").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ToukeiCode()
%>
<input type="hidden" id="hidToukeiCode" name="hidToukeiCode" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ToukeiCode()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("統計ｺｰﾄ", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEICODE, xIdx))
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_ToukeiCodeに差し替え)
Function afCreateSQL_Where_ToukeiCode(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_ToukeiCode = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEICODE, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.統計コード = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEICODE, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_ToukeiCode = xSql
End Function

Sub asCreateSQL_Where_ToukeiCode(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEICODE, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.統計コード = ?")
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOUKEICODE, vintWorkIndex), 7)	'統計コード:Varchar(7)
	End If
	
End Sub
%>
