<!-- Rev 13.9.26 jyoken_C2_04_SeisanTodouhuken.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_SeisanTodouhuken
Dim xintInitJyoken_SeisanTodouhukenKbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_SeisanTodouhuken()
	afInitialize_Jyoken_SeisanTodouhuken = False
	'初期値をセット
	xstrInitJyoken_SeisanTodouhuken    = ""
	xintInitJyoken_SeisanTodouhukenKbn = P_CON_SEARCH_KUBUN_TEXT_OR
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_SeisanTodouhuken    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN, 0)
		xintInitJyoken_SeisanTodouhukenKbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_SeisanTodouhuken = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_SeisanTodouhuken()
%>
<input type="text" name="txtSeisanTodouhuken" id="txtSeisanTodouhuken" maxlength="100" style="width:300px;">
<!--
<input type="radio" name="rdoSeisanTodouhukenKubun" id="rdoSeisanTodouhukenKubun_1" value="<%= P_CON_SEARCH_KUBUN_TEXT_AND%>"  checked><label for="rdoSeisanTodouhukenKubun_1">AND</label>
-->
<input type="radio" name="rdoSeisanTodouhukenKubun" id="rdoSeisanTodouhukenKubun_<%= P_CON_SEARCH_KUBUN_TEXT_OR%>"   value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>" checked><label for="rdoSeisanTodouhukenKubun_<%= P_CON_SEARCH_KUBUN_TEXT_OR%>">OR</label>
<input type="radio" name="rdoSeisanTodouhukenKubun" id="rdoSeisanTodouhukenKubun_<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>" value="<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>"      ><label for="rdoSeisanTodouhukenKubun_<%= P_CON_SEARCH_KUBUN_TEXT_NONE%>">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_SeisanTodouhuken()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_SeisanTodouhuken() {
	$("#txtSeisanTodouhuken").val("<%= xstrInitJyoken_SeisanTodouhuken%>");
	$("#rdoSeisanTodouhukenKubun<%= xintInitJyoken_SeisanTodouhukenKbn%>").attr("checked", true);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_SeisanTodouhuken() {
	if (csFuncChkLength($("#txtSeisanTodouhuken")[0], 100) == false) { return false; }
	$("#hidSeisanTodouhuken").val( $("#txtSeisanTodouhuken").val() );
	$("#hidSeisanTodouhukenKubun").val( $("input[name=rdoSeisanTodouhukenKubun]:checked").val() );
	apInputJyokenCount += (($("#hidSeisanTodouhuken").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_SeisanTodouhuken()
%>
, hidSeisanTodouhuken : afAjaxSearch_EscapeSJIS($("#hidSeisanTodouhuken").val())
, hidSeisanTodouhukenKubun : $("#hidSeisanTodouhukenKubun").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_SeisanTodouhuken()
%>
<input type="hidden" id="hidSeisanTodouhuken"      name="hidSeisanTodouhuken"      value="">
<input type="hidden" id="hidSeisanTodouhukenKubun" name="hidSeisanTodouhukenKubun" value="<%= P_CON_SEARCH_KUBUN_TEXT_OR%>">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_SeisanTodouhuken()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN, xIdx)
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN_KUBUN, xIdx))
				Case P_CON_SEARCH_KUBUN_TEXT_AND  : xStr = xStr & " (AND)"
				Case P_CON_SEARCH_KUBUN_TEXT_OR   : xStr = xStr & " (OR)"
				Case P_CON_SEARCH_KUBUN_TEXT_NONE : xStr = xStr & " (含まない)"
			End Select
			Call asCreateHtml_JyokenDisplay_Common("生産都道府県", xStr)
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_SeisanTodouhukenに差し替え)
Function afCreateSQL_Where_SeisanTodouhuken(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	Dim xIdx
	Dim xstrTemp
	Dim xarrTemp
	afCreateSQL_Where_SeisanTodouhuken = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN, xWorkIndex) = "" Then Exit Function
	
	xSql = ""
	xSql = xSql & " AND ("
	xstrTemp = Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN, xWorkIndex), "　", " ")
	xarrTemp = Split(xstrTemp, " ")
	For xIdx = 0 To UBound(xarrTemp)
		Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN_KUBUN, xWorkIndex))
			Case P_CON_SEARCH_KUBUN_TEXT_AND
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & " EXISTS (SELECT 'X'"
				xSql = xSql & "           FROM MNT_DFS都道府県"
				xSql = xSql & "          WHERE MNT_DFS都道府県.検索ワード Like '%" & xarrTemp(xIdx) & "%'"
				xSql = xSql & "            AND TBL_検索対象.生産都道府県コード = MNT_DFS都道府県.都道府県コード"
				xSql = xSql & "        )"
			Case P_CON_SEARCH_KUBUN_TEXT_OR
				If xIdx <> 0 Then
					xSql = xSql & " OR "
				End If
				xSql = xSql & " EXISTS (SELECT 'X'"
				xSql = xSql & "           FROM MNT_DFS都道府県"
				xSql = xSql & "          WHERE MNT_DFS都道府県.検索ワード Like '%" & xarrTemp(xIdx) & "%'"
				xSql = xSql & "            AND TBL_検索対象.生産都道府県コード = MNT_DFS都道府県.都道府県コード"
				xSql = xSql & "        )"
			Case P_CON_SEARCH_KUBUN_TEXT_NONE
				If xIdx <> 0 Then
					xSql = xSql & " AND "
				End If
				xSql = xSql & " NOT EXISTS (SELECT 'X'"
				xSql = xSql & "               FROM MNT_DFS都道府県"
				xSql = xSql & "              WHERE MNT_DFS都道府県.検索ワード Like '%" & xarrTemp(xIdx) & "%'"
				xSql = xSql & "                AND TBL_検索対象.生産都道府県コード = MNT_DFS都道府県.都道府県コード"
				xSql = xSql & "            )"
		End Select
	Next
	xSql = xSql & "     )"
	
	afCreateSQL_Where_SeisanTodouhuken = xSql
End Function

Sub asCreateSQL_Where_SeisanTodouhuken(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	Dim xIdx
	Dim xarrTemp
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN, vintWorkIndex) <> "" Then
		xSql = xSql & " AND ("
		xarrTemp = Split(Replace(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN, vintWorkIndex), "　", " "), " ")
		For xIdx = 0 To UBound(xarrTemp)
			Select Case CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_SEISANTODOUHUKEN_KUBUN, vintWorkIndex))
				Case P_CON_SEARCH_KUBUN_TEXT_AND
					If xIdx <> 0 Then
						xSql = xSql & " AND "
					End If
					xSql = xSql & " EXISTS "
					xSql = xSql & "(SELECT *"
					xSql = xSql & "   FROM MNT_DFS都道府県 WITH(NOLOCK)"
					xSql = xSql & "  WHERE MNT_DFS都道府県.検索ワード Like ?"
					xSql = xSql & "    AND TBL_検索対象.生産都道府県コード = MNT_DFS都道府県.都道府県コード"
					xSql = xSql & ")"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 102)	'検索ワード:Varchar(100)
				Case P_CON_SEARCH_KUBUN_TEXT_OR
					If xIdx <> 0 Then
						xSql = xSql & " OR "
					End If
					xSql = xSql & " EXISTS "
					xSql = xSql & "(SELECT *"
					xSql = xSql & "   FROM MNT_DFS都道府県 WITH(NOLOCK)"
					xSql = xSql & "  WHERE MNT_DFS都道府県.検索ワード Like ?"
					xSql = xSql & "    AND TBL_検索対象.生産都道府県コード = MNT_DFS都道府県.都道府県コード"
					xSql = xSql & ")"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 102)	'検索ワード:Varchar(100)
				Case P_CON_SEARCH_KUBUN_TEXT_NONE
					If xIdx <> 0 Then
						xSql = xSql & " AND "
					End If
					xSql = xSql & " NOT EXISTS "
					xSql = xSql & "(SELECT *"
					xSql = xSql & "   FROM MNT_DFS都道府県 WITH(NOLOCK)"
					xSql = xSql & "  WHERE MNT_DFS都道府県.検索ワード Like ?"
					xSql = xSql & "    AND TBL_検索対象.生産都道府県コード = MNT_DFS都道府県.都道府県コード"
					xSql = xSql & ")"
					Call rSqlControlInfo.AddCommonVarchar("%" & xarrTemp(xIdx) & "%", 102)	'検索ワード:Varchar(100)
			End Select
		Next
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
