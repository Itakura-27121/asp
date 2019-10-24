<!-- Rev 13.9.26 jyoken_B2_01_KeyWord2.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_KeyWord2
Dim xintInitJyoken_KeyWord2Kbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_KeyWord2()
	afInitialize_Jyoken_KeyWord2 = False
	'初期値をセット
	xstrInitJyoken_KeyWord2    = ""
	xintInitJyoken_KeyWord2Kbn = 0
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_KeyWord2    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, 0)
		xintInitJyoken_KeyWord2Kbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_FLAG, 0))
	End If
	'正常終了
	afInitialize_Jyoken_KeyWord2 = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_KeyWord2()
%>
<input type="text" name="txtKeyWord2" id="txtKeyWord2" maxlength="100" style="width:200px;">
<input type="checkbox" name="chkKeyWord2Void" id="chkKeyWord2Void" value="1"><label for="chkKeyWord2Void">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_KeyWord2()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_KeyWord2() {
	$("#txtKeyWord2").val("<%= xstrInitJyoken_KeyWord2%>");
	$("#chkKeyWord2Void").attr("checked", <%If xintInitJyoken_KeyWord2Kbn = 1 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_KeyWord2() {
	if (csFuncChkLength($("#txtKeyWord2")[0], 100) == false) { return false; }
	$("#hidKeyWord2").val( $("#txtKeyWord2").val() );
	$("#hidKeyWord2Void").val( "0" );
	if ($("#chkKeyWord2Void").attr("checked") == true) {
		$("#hidKeyWord2Void").val( $("#chkKeyWord2Void").val() );
	}
	apInputJyokenCount += (($("#hidKeyWord2").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_KeyWord2()
%>
, hidKeyWord2 : afAjaxSearch_EscapeSJIS($("#hidKeyWord2").val())
, hidKeyWord2Void : $("#hidKeyWord2Void").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_KeyWord2()
%>
<input type="hidden" id="hidKeyWord2"     name="hidKeyWord2"     value="">
<input type="hidden" id="hidKeyWord2Void" name="hidKeyWord2Void" value="0">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_KeyWord2()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, xIdx) <> "") And (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, xIdx) <> "") Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, xIdx)
			xStr = xStr & "("
			If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, xIdx), "1") <> 0 Then
				xStr = xStr & "商品コメント"
			End If
			If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, xIdx), "2") <> 0 Then
				xStr = xStr & "POPコメント"
			End If
			If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, xIdx), "3") <> 0 Then
				xStr = xStr & "MDコメント"
			End If
			xStr = xStr & ")"
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_FLAG, xIdx) = "1" Then
			xStr = xStr & " (含まない)"
			End If
			Call asCreateHtml_JyokenDisplay_Common("ｷｰﾜｰﾄﾞ2", xStr)
		End If
	Next
	
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_KeyWord2に差し替え)
Function afCreateSQL_Where_KeyWord2(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	Dim xJoin
	Dim xLike
	afCreateSQL_Where_KeyWord2 = ""
	
	xSql = ""
	If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, xWorkIndex) <> "") And (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, xWorkIndex) <> "") Then
		
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_FLAG, xWorkIndex) = "1" Then
			xJoin = " AND "
			xLike = " NOT LIKE "
		Else
			xJoin = " OR "
			xLike = " LIKE "
		End If
		
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, xWorkIndex), "1") <> 0 Then
			xSql = xSql & " TBL_検索対象.商品コメント " & xLike & " '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, xWorkIndex) & "%'"
		End If
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, xWorkIndex), "2") <> 0 Then
			If xSql <> "" Then
				xSql = xSql & xJoin
			End If
			xSql = xSql & " TBL_検索対象.POPコメント " & xLike & " '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, xWorkIndex) & "%'"
		End If
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, xWorkIndex), "3") <> 0 Then
			If xSql <> "" Then
				xSql = xSql & xJoin
			End If
			xSql = xSql & " TBL_検索対象.MDコメント " & xLike & " '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, xWorkIndex) & "%'"
		End If
		
	End If	
	
	If xSql <> "" Then
		xSql = " AND (" & xSql & ")"
	End If
	
	afCreateSQL_Where_KeyWord2 = xSql
End Function

Sub asCreateSQL_Where_KeyWord2(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	Dim xJoin
	Dim xLike
	xSql = ""
	
	If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, vintWorkIndex) <> "") And (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, vintWorkIndex) <> "") Then
		
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_FLAG, vintWorkIndex) = "1" Then
			xJoin = " AND "
			xLike = " NOT LIKE "
		Else
			xJoin = " OR "
			xLike = " LIKE "
		End If
		
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, vintWorkIndex), "1") <> 0 Then
			xSql = xSql & " TBL_検索対象.商品コメント " & xLike & " ?"
			Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, vintWorkIndex) & "%", 1002)	'商品コメント:Varchar(1000)
		End If
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, vintWorkIndex), "2") <> 0 Then
			If xSql <> "" Then
				xSql = xSql & xJoin
			End If
			xSql = xSql & " TBL_検索対象.POPコメント " & xLike & " ?"
			Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, vintWorkIndex) & "%", 102)		'POPコメント:Varchar(100)
		End If
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2_TARGET, vintWorkIndex), "3") <> 0 Then
			If xSql <> "" Then
				xSql = xSql & xJoin
			End If
			xSql = xSql & " TBL_検索対象.MDコメント " & xLike & " ?"
			Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD2, vintWorkIndex) & "%", 602)		'MDコメント:Varchar(600)
		End If
		
	End If	
	
	If xSql <> "" Then
		xSql = " AND (" & xSql & ")"
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
