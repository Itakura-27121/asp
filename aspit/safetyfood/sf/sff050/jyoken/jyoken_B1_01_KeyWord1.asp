<!-- Rev 13.9.26 jyoken_B1_01_KeyWord1.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_KeyWord1
Dim xintInitJyoken_KeyWord1Kbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_KeyWord1()
	afInitialize_Jyoken_KeyWord1 = False
	'初期値をセット
	xstrInitJyoken_KeyWord1    = ""
	xintInitJyoken_KeyWord1Kbn = 0
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_KeyWord1    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, 0)
		xintInitJyoken_KeyWord1Kbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_FLAG, 0))
	End If
	'正常終了
	afInitialize_Jyoken_KeyWord1 = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_KeyWord1()
%>
<input type="text" name="txtKeyWord1" id="txtKeyWord1" maxlength="100" style="width:200px;">
<input type="checkbox" name="chkKeyWord1Void" id="chkKeyWord1Void" value="1"><label for="chkKeyWord1Void">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_KeyWord1()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_KeyWord1() {
	$("#txtKeyWord1").val("<%= xstrInitJyoken_KeyWord1%>");
	$("#chkKeyWord1Void").attr("checked", <%If xintInitJyoken_KeyWord1Kbn = 1 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_KeyWord1() {
	if (csFuncChkLength($("#txtKeyWord1")[0], 100) == false) { return false; }
	$("#hidKeyWord1").val( $("#txtKeyWord1").val() );
	$("#hidKeyWord1Void").val( "0" );
	if ($("#chkKeyWord1Void").attr("checked") == true) {
		$("#hidKeyWord1Void").val( $("#chkKeyWord1Void").val() );
	}
	apInputJyokenCount += (($("#hidKeyWord1").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_KeyWord1()
%>
, hidKeyWord1 : afAjaxSearch_EscapeSJIS($("#hidKeyWord1").val())
, hidKeyWord1Void : $("#hidKeyWord1Void").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_KeyWord1()
%>
<input type="hidden" id="hidKeyWord1"     name="hidKeyWord1"     value="">
<input type="hidden" id="hidKeyWord1Void" name="hidKeyWord1Void" value="0">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_KeyWord1()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, xIdx) <> "") And (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, xIdx) <> "") Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, xIdx)
			xStr = xStr & "("
			If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, xIdx), "1") <> 0 Then
				xStr = xStr & "商品コメント"
			End If
			If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, xIdx), "2") <> 0 Then
				xStr = xStr & "POPコメント"
			End If
			If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, xIdx), "3") <> 0 Then
				xStr = xStr & "MDコメント"
			End If
			xStr = xStr & ")"
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_FLAG, xIdx) = "1" Then
			xStr = xStr & " (含まない)"
			End If
			Call asCreateHtml_JyokenDisplay_Common("ｷｰﾜｰﾄﾞ1", xStr)
		End If
	Next
	
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_KeyWord1に差し替え)
Function afCreateSQL_Where_KeyWord1(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	Dim xJoin
	Dim xLike
	afCreateSQL_Where_KeyWord1 = ""
	
	xSql = ""
	If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, xWorkIndex) <> "") And (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, xWorkIndex) <> "") Then
		
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_FLAG, xWorkIndex) = "1" Then
			xJoin = " AND "
			xLike = " NOT LIKE "
		Else
			xJoin = " OR "
			xLike = " LIKE "
		End If
		
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, xWorkIndex), "1") <> 0 Then
			xSql = xSql & " TBL_検索対象.商品コメント " & xLike & " '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, xWorkIndex) & "%'"
		End If
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, xWorkIndex), "2") <> 0 Then
			If xSql <> "" Then
				xSql = xSql & xJoin
			End If
			xSql = xSql & " TBL_検索対象.POPコメント " & xLike & " '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, xWorkIndex) & "%'"
		End If
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, xWorkIndex), "3") <> 0 Then
			If xSql <> "" Then
				xSql = xSql & xJoin
			End If
			xSql = xSql & " TBL_検索対象.MDコメント " & xLike & " '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, xWorkIndex) & "%'"
		End If
		
	End If	
	
	If xSql <> "" Then
		xSql = " AND (" & xSql & ")"
	End If
	
	afCreateSQL_Where_KeyWord1 = xSql
End Function

Sub asCreateSQL_Where_KeyWord1(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	Dim xJoin
	Dim xLike
	
	xSql = ""
	If (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, vintWorkIndex) <> "") And (aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, vintWorkIndex) <> "") Then
		
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_FLAG, vintWorkIndex) = "1" Then
			xJoin = " AND "
			xLike = " NOT LIKE "
		Else
			xJoin = " OR "
			xLike = " LIKE "
		End If
		
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, vintWorkIndex), "1") <> 0 Then
			xSql = xSql & " TBL_検索対象.商品コメント " & xLike & " ?"
			Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, vintWorkIndex) & "%", 1002)	'商品コメント:Varchar(1000)
		End If
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, vintWorkIndex), "2") <> 0 Then
			If xSql <> "" Then
				xSql = xSql & xJoin
			End If
			xSql = xSql & " TBL_検索対象.POPコメント " & xLike & " ?"
			Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, vintWorkIndex) & "%", 102)		'POPコメント:Varchar(100)
		End If
		If InStr(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1_TARGET, vintWorkIndex), "3") <> 0 Then
			If xSql <> "" Then
				xSql = xSql & xJoin
			End If
			xSql = xSql & " TBL_検索対象.MDコメント " & xLike & " ?"
			Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_KEYWORD1, vintWorkIndex) & "%", 602)		'MDコメント:Varchar(600)
		End If
		
	End If	
	
	If xSql <> "" Then
		xSql = " AND (" & xSql & ")"
		Call rSqlControlInfo.AddCommonSql(xSql)
	End If
	
End Sub
%>
