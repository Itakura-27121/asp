<!-- Rev12.11.6 jyoken_A1_11_HKeyWord.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_HKeyWord
Dim xintInitJyoken_HKeyWordKbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_HKeyWord()
	afInitialize_Jyoken_HKeyWord = False
	'初期値をセット
	xstrInitJyoken_HKeyWord    = ""
	xintInitJyoken_HKeyWordKbn = P_CON_SEARCH_KUBUN_TEXT_AND
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_HKeyWord    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_H_KEYWORD_NAME, 0)
		xintInitJyoken_HKeyWordKbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_H_KEYWORD_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_HKeyWord = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_HKeyWord()
%>
<input type="text"  name="txtHKeyWord"      id="txtHKeyWord"        value="" maxlength="100" style="width:200px;">
<input type="radio" name="rdoHKeyWordKubun" id="rdoHKeyWordKubun_1" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>" checked><label for="rdoHKeyWordKubun_1">AND</label>
<input type="radio" name="rdoHKeyWordKubun" id="rdoHKeyWordKubun_2" value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"         ><label for="rdoHKeyWordKubun_2">OR</label>
<input type="radio" name="rdoHKeyWordKubun" id="rdoHKeyWordKubun_3" value="<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>"       ><label for="rdoHKeyWordKubun_3">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_HKeyWord()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_HKeyWord() {
	$("#txtHKeyWord").val("<%= xstrInitJyoken_HKeyWord%>");
	$("#rdoHKeyWordKubun_<%= xintInitJyoken_HKeyWordKbn%>").attr("checked", true);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_HKeyWord() {
	if (cfValidateZenkakuLength_ById("txtHKeyWord", 100) == false) { return false; }
	$("#hidHKeyWord"     ).val( $("#txtHKeyWord").val() );
	$("#hidHKeyWordKubun").val( $("input[name=rdoHKeyWordKubun]:checked").val() );
	apInputJyokenCount += (($("#hidHKeyWord").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_HKeyWord()
%>
, hidHKeyWord      : afAjaxSearch_EscapeSJIS($("#hidHKeyWord").val())
, hidHKeyWordKubun : $("#hidHKeyWordKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_HKeyWord()
%>
<input type="hidden" id="hidHKeyWord"      name="hidHKeyWord"      value="">
<input type="hidden" id="hidHKeyWordKubun" name="hidHKeyWordKubun" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_HKeyWord()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_H_KEYWORD_NAME, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_H_KEYWORD_NAME, xIdx)
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_H_KEYWORD_KUBUN, xIdx))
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
Function afCreateSQL_Where_HKeyWord(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	Dim xIdx
	Dim xstrTemp
	Dim xarrTemp
	afCreateSQL_Where_HKeyWord = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_H_KEYWORD_NAME, xWorkIndex) = "" Then Exit Function
	
	xSql = ""
	xSql = xSql & " AND ("
	xstrTemp = Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_H_KEYWORD_NAME, xWorkIndex), "　", " ")
	xarrTemp = Split(xstrTemp, " ")
	For xIdx = 0 To UBound(xarrTemp)
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_H_KEYWORD_KUBUN, xWorkIndex))
			Case P_CON_SEARCH_KUBUN_TEXT_AND
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & "TBL_検索対象_H.備考 Like '%" & xarrTemp(xIdx) & "%'"
			Case P_CON_SEARCH_KUBUN_TEXT_OR
				If xIdx <> 0 Then
					xSql = xSql & " OR "
				End If
				xSql = xSql & "TBL_検索対象_H.備考 Like '%" & xarrTemp(xIdx) & "%'"
			Case P_CON_SEARCH_KUBUN_TEXT_NONE
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & "TBL_検索対象_H.備考 Not Like '%" & xarrTemp(xIdx) & "%'"
		End Select
	Next
	xSql = xSql & "     )"
	
	afCreateSQL_Where_HKeyWord = xSql
End Function
%>
