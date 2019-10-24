<!-- Rev 13.9.26 jyoken_C2_03_GenzairyoGensanchi.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_GenzairyoGensanchi
Dim xintInitJyoken_GenzairyoGensanchiKbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_GenzairyoGensanchi()
	afInitialize_Jyoken_GenzairyoGensanchi = False
	'初期値をセット
	xstrInitJyoken_GenzairyoGensanchi    = ""
	xintInitJyoken_GenzairyoGensanchiKbn = P_CON_SEARCH_KUBUN_TEXT_OR
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_GenzairyoGensanchi    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI, 0)
		xintInitJyoken_GenzairyoGensanchiKbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_GenzairyoGensanchi = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_GenzairyoGensanchi()
%>
<input type="text" name="txtGenzairyoGensanchi" id="txtGenzairyoGensanchi" maxlength="100" style="width:300px;">
<!--
<input type="radio" name="rdoGenzairyoGensanchiKubun" id="rdoGenzairyoGensanchiKubun_1" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>"  checked><label for="rdoGenzairyoGensanchiKubun_1">AND</label>
-->
<input type="radio" name="rdoGenzairyoGensanchiKubun" id="rdoGenzairyoGensanchiKubun_<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"   value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>" checked><label for="rdoGenzairyoGensanchiKubun_<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"  >OR</label>
<input type="radio" name="rdoGenzairyoGensanchiKubun" id="rdoGenzairyoGensanchiKubun_<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>" value="<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>"      ><label for="rdoGenzairyoGensanchiKubun_<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_GenzairyoGensanchi()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_GenzairyoGensanchi() {
	$("#txtGenzairyoGensanchi").val("<%= xstrInitJyoken_GenzairyoGensanchi%>");
	$("#rdoGenzairyoGensanchiKubun<%= xintInitJyoken_GenzairyoGensanchiKbn%>").attr("checked", true);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_GenzairyoGensanchi() {
	if (csFuncChkLength($("#txtGenzairyoGensanchi")[0], 100) == false) { return false; }
	$("#hidGenzairyoGensanchi").val( $("#txtGenzairyoGensanchi").val() );
	$("#hidGenzairyoGensanchiKubun").val( $("input[name=rdoGenzairyoGensanchiKubun]:checked").val() );
	apInputJyokenCount += (($("#hidGenzairyoGensanchi").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_GenzairyoGensanchi()
%>
, hidGenzairyoGensanchi : afAjaxSearch_EscapeSJIS($("#hidGenzairyoGensanchi").val())
, hidGenzairyoGensanchiKubun : $("#hidGenzairyoGensanchiKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_GenzairyoGensanchi()
%>
<input type="hidden" id="hidGenzairyoGensanchi"      name="hidGenzairyoGensanchi"      value="">
<input type="hidden" id="hidGenzairyoGensanchiKubun" name="hidGenzairyoGensanchiKubun" value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_GenzairyoGensanchi()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI, xIdx)
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI_KUBUN, xIdx))
				Case P_CON_SEARCH_KUBUN_TEXT_AND  : xStr = xStr & " (AND)"
				Case P_CON_SEARCH_KUBUN_TEXT_OR   : xStr = xStr & " (OR)"
				Case P_CON_SEARCH_KUBUN_TEXT_NONE : xStr = xStr & " (含まない)"
			End Select
			Call asCreateHtml_JyokenDisplay_Common("原材料原産地", xStr)
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_GenzairyoGensanchiに差し替え)
Function afCreateSQL_Where_GenzairyoGensanchi(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	Dim xIdx
	Dim xstrTemp
	Dim xarrTemp
	afCreateSQL_Where_GenzairyoGensanchi = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI, xWorkIndex) = "" Then Exit Function
	
	xSql = ""
	xSql = xSql & " AND ("
	xstrTemp = Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI, xWorkIndex), "　", " ")
	xarrTemp = Split(xstrTemp, " ")
	For xIdx = 0 To UBound(xarrTemp)
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI_KUBUN, xWorkIndex))
			Case P_CON_SEARCH_KUBUN_TEXT_AND
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & "TBL_検索対象.原材料原産地 Like '%" & xarrTemp(xIdx) & "%'"
			Case P_CON_SEARCH_KUBUN_TEXT_OR
				If xIdx <> 0 Then
					xSql = xSql & " OR "
				End If
				xSql = xSql & "TBL_検索対象.原材料原産地 Like '%" & xarrTemp(xIdx) & "%'"
			Case P_CON_SEARCH_KUBUN_TEXT_NONE
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & "TBL_検索対象.原材料原産地 Not Like '%" & xarrTemp(xIdx) & "%'"
		End Select
	Next
	xSql = xSql & "     )"
	
	afCreateSQL_Where_GenzairyoGensanchi = xSql
End Function

Sub asCreateSQL_Where_GenzairyoGensanchi(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	Dim xIdx
	Dim xarrTemp
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI, vintWorkIndex) <> "" Then
		xSql = xSql & " AND ("
		xarrTemp = Split(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI, vintWorkIndex), "　", " "), " ")
		For xIdx = 0 To UBound(xarrTemp)
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_GENZAIRYOGENSANCHI_KUBUN, vintWorkIndex))
				Case P_CON_SEARCH_KUBUN_TEXT_AND
					If xIdx <> 0 Then
						xSql = xSql & " AND "
					End If
					xSql = xSql & "TBL_検索対象.原材料原産地 Like ?"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 3002)	'原材料:Varchar(3000)
				Case P_CON_SEARCH_KUBUN_TEXT_OR
					If xIdx <> 0 Then
						xSql = xSql & " OR "
					End If
					xSql = xSql & "TBL_検索対象.原材料原産地 Like ?"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 3002)	'原材料:Varchar(3000)
				Case P_CON_SEARCH_KUBUN_TEXT_NONE
					If xIdx <> 0 Then
						xSql = xSql & " AND "
					End If
					xSql = xSql & "TBL_検索対象.原材料原産地 Not Like ?"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 3002)	'原材料:Varchar(3000)
			End Select
		Next
		xSql = xSql & "     )"
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
