<!-- Rev12.11.6 jyoken_A2_12_MKeyWord.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_MKeyWord
Dim xintInitJyoken_MKeyWordKbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_MKeyWord()
	afInitialize_Jyoken_MKeyWord = False
	'初期値をセット
	xstrInitJyoken_MKeyWord    = ""
	xintInitJyoken_MKeyWordKbn = P_CON_SEARCH_KUBUN_TEXT_AND
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_MKeyWord    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_M_KEYWORD_NAME, 0)
		xintInitJyoken_MKeyWordKbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_M_KEYWORD_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_MKeyWord = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_MKeyWord()
%>
<input type="text"  name="txtMKeyWord"      id="txtMKeyWord"        value="" maxlength="100" style="width:200px;">
<input type="radio" name="rdoMKeyWordKubun" id="rdoMKeyWordKubun_1" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>" checked><label for="rdoMKeyWordKubun_1">AND</label>
<input type="radio" name="rdoMKeyWordKubun" id="rdoMKeyWordKubun_2" value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"         ><label for="rdoMKeyWordKubun_2">OR</label>
<input type="radio" name="rdoMKeyWordKubun" id="rdoMKeyWordKubun_3" value="<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>"       ><label for="rdoMKeyWordKubun_3">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_MKeyWord()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_MKeyWord() {
	$("#txtMKeyWord").val("<%= xstrInitJyoken_MKeyWord%>");
	$("#rdoMKeyWordKubun_<%= xintInitJyoken_MKeyWordKbn%>").attr("checked", true);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_MKeyWord() {
	if (cfValidateZenkakuLength_ById("txtMKeyWord", 100) == false) { return false; }
	$("#hidMKeyWord"     ).val( $("#txtMKeyWord").val() );
	$("#hidMKeyWordKubun").val( $("input[name=rdoMKeyWordKubun]:checked").val() );
	apInputJyokenCount += (($("#hidMKeyWord").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_MKeyWord()
%>
, hidMKeyWord      : afAjaxSearch_EscapeSJIS($("#hidMKeyWord").val())
, hidMKeyWordKubun : $("#hidMKeyWordKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_MKeyWord()
%>
<input type="hidden" id="hidMKeyWord"      name="hidMKeyWord"      value="">
<input type="hidden" id="hidMKeyWordKubun" name="hidMKeyWordKubun" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_MKeyWord()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_M_KEYWORD_NAME, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_M_KEYWORD_NAME, xIdx)
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_M_KEYWORD_KUBUN, xIdx))
				Case P_CON_SEARCH_KUBUN_TEXT_AND  : xStr = xStr & " (AND)"
				Case P_CON_SEARCH_KUBUN_TEXT_OR   : xStr = xStr & " (OR)"
				Case P_CON_SEARCH_KUBUN_TEXT_NONE : xStr = xStr & " (含まない)"
			End Select
			Call asCreateHtml_JyokenDisplay_Common("ｷｰﾜｰﾄﾞ", xStr)
		End If
	Next
End Sub
%>

<%
'SQLの条件文を作成する
Function afCreateSQL_Where_MKeyWord(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	Dim xIdx
	Dim xstrTemp
	Dim xarrTemp
	afCreateSQL_Where_MKeyWord = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_M_KEYWORD_NAME, xWorkIndex) = "" Then Exit Function
	
	xSql = ""
	xSql = xSql & " AND ("
	xstrTemp = Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_M_KEYWORD_NAME, xWorkIndex), "　", " ")
	xarrTemp = Split(xstrTemp, " ")
	For xIdx = 0 To UBound(xarrTemp)
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_M_KEYWORD_KUBUN, xWorkIndex))
			Case P_CON_SEARCH_KUBUN_TEXT_AND
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & "ISNULL(TBL_検索対象_M.キーワード,'') Like '%" & xarrTemp(xIdx) & "%'"
			Case P_CON_SEARCH_KUBUN_TEXT_OR
				If xIdx <> 0 Then
					xSql = xSql & " OR "
				End If
				xSql = xSql & "ISNULL(TBL_検索対象_M.キーワード,'') Like '%" & xarrTemp(xIdx) & "%'"
			Case P_CON_SEARCH_KUBUN_TEXT_NONE
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & "ISNULL(TBL_検索対象_M.キーワード,'') Not Like '%" & xarrTemp(xIdx) & "%'"
		End Select
	Next
	xSql = xSql & "     )"
	
	afCreateSQL_Where_MKeyWord = xSql
End Function
%>
