<!-- Rev 13.9.26 jyoken_A1_09_ShnName.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_ShnName
Dim xintInitJyoken_ShnNameKbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_ShnName()
	afInitialize_Jyoken_ShnName = False
	'初期値をセット
	xstrInitJyoken_ShnName    = ""
	xintInitJyoken_ShnNameKbn = P_CON_SEARCH_KUBUN_TEXT_AND
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_ShnName    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM, 0)
		xintInitJyoken_ShnNameKbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_ShnName = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_ShnName()
%>
<input type="text"  name="txtShnName"      id="txtShnName"        value="" maxlength="50" style="width:200px;">
<input type="radio" name="rdoShnNameKubun" id="rdoShnNameKubun_1" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>" checked><label for="rdoShnNameKubun_1">AND</label>
<input type="radio" name="rdoShnNameKubun" id="rdoShnNameKubun_2" value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"         ><label for="rdoShnNameKubun_2">OR</label>
<input type="radio" name="rdoShnNameKubun" id="rdoShnNameKubun_3" value="<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>"       ><label for="rdoShnNameKubun_3">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_ShnName()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_ShnName() {
	$("#txtShnName").val("<%= xstrInitJyoken_ShnName%>");
	$("#rdoShnNameKubun_<%= xintInitJyoken_ShnNameKbn%>").attr("checked", true);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_ShnName() {
	if (csFuncChkLength($("#txtShnName")[0], 50) == false) { return false; }
	$("#hidShnName"     ).val( $("#txtShnName").val() );
	$("#hidShnNameKubun").val( $("input[name=rdoShnNameKubun]:checked").val() );
	apInputJyokenCount += (($("#hidShnName").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_ShnName()
%>
, hidShnName      : afAjaxSearch_EscapeSJIS($("#hidShnName").val())
, hidShnNameKubun : $("#hidShnNameKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_ShnName()
%>
<input type="hidden" id="hidShnName"      name="hidShnName"      value="">
<input type="hidden" id="hidShnNameKubun" name="hidShnNameKubun" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_ShnName()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM, xIdx)
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM_KUBUN, xIdx))
				Case P_CON_SEARCH_KUBUN_TEXT_AND  : xStr = xStr & " (AND)"
				Case P_CON_SEARCH_KUBUN_TEXT_OR   : xStr = xStr & " (OR)"
				Case P_CON_SEARCH_KUBUN_TEXT_NONE : xStr = xStr & " (含まない)"
			End Select
			Call asCreateHtml_JyokenDisplay_Common("商品名称", xStr)
		End If
	Next
End Sub
%>



<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_ShnNameに差し替え)
Function afCreateSQL_Where_ShnName(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	Dim xIdx
	Dim xstrTemp
	Dim xarrTemp
	afCreateSQL_Where_ShnName = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM, xWorkIndex) = "" Then Exit Function
	
	xSql = ""
	xSql = xSql & " AND ("
	xstrTemp = Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM, xWorkIndex), "　", " ")
	xarrTemp = Split(xstrTemp, " ")
	For xIdx = 0 To UBound(xarrTemp)
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM_KUBUN, xWorkIndex))
			Case P_CON_SEARCH_KUBUN_TEXT_AND
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & "TBL_検索対象.商品名称_検索用 Like '%" & xarrTemp(xIdx) & "%'"
			Case P_CON_SEARCH_KUBUN_TEXT_OR
				If xIdx <> 0 Then
					xSql = xSql & " OR "
				End If
				xSql = xSql & "TBL_検索対象.商品名称_検索用 Like '%" & xarrTemp(xIdx) & "%'"
			Case P_CON_SEARCH_KUBUN_TEXT_NONE
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & "TBL_検索対象.商品名称_検索用 Not Like '%" & xarrTemp(xIdx) & "%'"
		End Select
	Next
	xSql = xSql & "     )"
	
	afCreateSQL_Where_ShnName = xSql
End Function

Sub asCreateSQL_Where_ShnName(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	Dim xIdx
	Dim xstrTemp
	Dim xarrTemp
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM, vintWorkIndex) <> "" Then
		xSql = xSql & " AND ("
		xstrTemp = Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM, vintWorkIndex), "　", " ")
		xarrTemp = Split(xstrTemp, " ")
		For xIdx = 0 To UBound(xarrTemp)
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SHNNM_KUBUN, vintWorkIndex))
				Case P_CON_SEARCH_KUBUN_TEXT_AND
					If xIdx <> 0 Then
						xSql = xSql & " AND "
					End If
					xSql = xSql & "TBL_検索対象.商品名称_検索用 Like ?"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 302)	'商品名称_検索用:Varchar(300)
				Case P_CON_SEARCH_KUBUN_TEXT_OR
					If xIdx <> 0 Then
						xSql = xSql & " OR "
					End If
					xSql = xSql & "TBL_検索対象.商品名称_検索用 Like ?"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 302)	'商品名称_検索用:Varchar(300)
				Case P_CON_SEARCH_KUBUN_TEXT_NONE
					If xIdx <> 0 Then
						xSql = xSql & " AND "
					End If
					xSql = xSql & "TBL_検索対象.商品名称_検索用 Not Like ?"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 302)	'商品名称_検索用:Varchar(300)
			End Select
		Next
		xSql = xSql & "     )"
		Call rSqlControlInfo.AddCommonSql(xSql)
		'Call csOutputLogDebug("asCreateSQL_Where_ShnName(jyoken_A1_09_ShnName.asp)", xSql, apblnConst_DebugMode)
	End If
	
End Sub
%>
