<!-- Rev 13.9.26 jyoken_A1_10_Kikaku.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_Kikaku
Dim xintInitJyoken_KikakuKbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_Kikaku()
	afInitialize_Jyoken_Kikaku = False
	'初期値をセット
	xstrInitJyoken_Kikaku    = ""
	xintInitJyoken_KikakuKbn = P_CON_SEARCH_KUBUN_TEXT_AND
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_Kikaku    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU, 0)
		xintInitJyoken_KikakuKbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_Kikaku = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_Kikaku()
%>
<input type="text"  name="txtKikaku"      id="txtKikaku"        value="" maxlength="50" style="width:200px;">
<input type="radio" name="rdoKikakuKubun" id="rdoKikakuKubun_<%= P_CON_SEARCH_KUBUN_TEXT_AND%>"  value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>"checked><label for="rdoKikakuKubun_<%= P_CON_SEARCH_KUBUN_TEXT_AND%>">AND</label>
<input type="radio" name="rdoKikakuKubun" id="rdoKikakuKubun_<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"   value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"        ><label for="rdoKikakuKubun_<%= P_CON_SEARCH_KUBUN_TEXT_OR%>">OR</label>
<input type="radio" name="rdoKikakuKubun" id="rdoKikakuKubun_<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>" value="<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>"      ><label for="rdoKikakuKubun_<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_Kikaku()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_Kikaku() {
	$("#txtKikaku").val("<%= xstrInitJyoken_Kikaku%>");
	$("#rdoKikakuKubun_<%= xintInitJyoken_KikakuKbn%>").attr("checked", true);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_Kikaku() {
	if (csFuncChkLength($("#txtKikaku")[0], 50) == false) { return false; }
	$("#hidKikaku"     ).val( $("#txtKikaku").val() );
	$("#hidKikakuKubun").val( $("input[name=rdoKikakuKubun]:checked").val() );
	apInputJyokenCount += (($("#hidKikaku").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_Kikaku()
%>
, hidKikaku      : afAjaxSearch_EscapeSJIS($("#hidKikaku").val())
, hidKikakuKubun : $("#hidKikakuKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_Kikaku()
%>
<input type="hidden" id="hidKikaku"      name="hidKikaku"      value="">
<input type="hidden" id="hidKikakuKubun" name="hidKikakuKubun" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_Kikaku()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU, xIdx)
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU_KUBUN, xIdx))
				Case P_CON_SEARCH_KUBUN_TEXT_AND  : xStr = xStr & " (AND)"
				Case P_CON_SEARCH_KUBUN_TEXT_OR   : xStr = xStr & " (OR)"
				Case P_CON_SEARCH_KUBUN_TEXT_NONE : xStr = xStr & " (含まない)"
			End Select
			Call asCreateHtml_JyokenDisplay_Common("規格", xStr)
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_Kikakuに差し替え)
Function afCreateSQL_Where_Kikaku(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	Dim xIdx
	Dim xstrTemp
	Dim xarrTemp
	afCreateSQL_Where_Kikaku = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU, xWorkIndex) = "" Then Exit Function
	
	xSql = ""
	xSql = xSql & " AND ("
	xstrTemp = Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU, xWorkIndex), "　", " ")
	xarrTemp = Split(xstrTemp, " ")
	For xIdx = 0 To UBound(xarrTemp)
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU_KUBUN, xWorkIndex))
			Case P_CON_SEARCH_KUBUN_TEXT_AND
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & "TBL_検索対象.規格_検索用 Like '%" & xarrTemp(xIdx) & "%'"
			Case P_CON_SEARCH_KUBUN_TEXT_OR
				If xIdx <> 0 Then
					xSql = xSql & " OR "
				End If
				xSql = xSql & "TBL_検索対象.規格_検索用 Like '%" & xarrTemp(xIdx) & "%'"
			Case P_CON_SEARCH_KUBUN_TEXT_NONE
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & "TBL_検索対象.規格_検索用 Not Like '%" & xarrTemp(xIdx) & "%'"
		End Select
	Next
	xSql = xSql & "     )"
	
	afCreateSQL_Where_Kikaku = xSql
End Function

Sub asCreateSQL_Where_Kikaku(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	Dim xIdx
	Dim xstrTemp
	Dim xarrTemp
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU, vintWorkIndex) <> "" Then
		xSql = xSql & " AND ("
		xstrTemp = Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU, vintWorkIndex), "　", " ")
		xarrTemp = Split(xstrTemp, " ")
		For xIdx = 0 To UBound(xarrTemp)
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KIKAKU_KUBUN, vintWorkIndex))
				Case P_CON_SEARCH_KUBUN_TEXT_AND
					If xIdx <> 0 Then
						xSql = xSql & " AND "
					End If
					xSql = xSql & "TBL_検索対象.規格_検索用 Like ?"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 32)	'規格_検索用:Varchar(30)
				Case P_CON_SEARCH_KUBUN_TEXT_OR
					If xIdx <> 0 Then
						xSql = xSql & " OR "
					End If
					xSql = xSql & "TBL_検索対象.規格_検索用 Like ?"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 32)	'規格_検索用:Varchar(30)
				Case P_CON_SEARCH_KUBUN_TEXT_NONE
					If xIdx <> 0 Then
						xSql = xSql & " AND "
					End If
					xSql = xSql & "TBL_検索対象.規格_検索用 Not Like ?"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 32)	'規格_検索用:Varchar(30)
			End Select
		Next
		xSql = xSql & "     )"
		Call rSqlControlInfo.AddCommonSql(xSql)
		Call csOutputLogDebug("asCreateSQL_Where_Kikaku(jyoken_A1_10_Kikaku.asp)", xSql, apblnConst_DebugMode)
	End If
	
End Sub
%>
