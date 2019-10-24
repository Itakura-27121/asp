<!-- Rev 13.9.26 jyoken_A1_08_MakerName.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_MakerName
Dim xintInitJyoken_MakerNameKbn
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_MakerName()
	afInitialize_Jyoken_MakerName = False
	'初期値をセット
	xstrInitJyoken_MakerName    = ""
	xintInitJyoken_MakerNameKbn = 1
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_MakerName    = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME, 0)
		xintInitJyoken_MakerNameKbn = CInt(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME_KUBUN, 0))
	End If
	'正常終了
	afInitialize_Jyoken_MakerName = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_MakerName()
%>
<input type="text" name="txtMakerName" id="txtMakerName" value="" style="width:200px;">
<input type="checkbox" name="chkMakerNameKbn" id="chkMakerNameKbn" value="0"><label for="chkMakerNameKbn">含まない</label>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_MakerName()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_MakerName() {
	$("#txtMakerName").val("<%= xstrInitJyoken_MakerName%>");
	$("#chkMakerNameKbn").attr("checked", <%If xintInitJyoken_MakerNameKbn = 0 Then%>true<%Else%>false<%End If%>);
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_MakerName() {
	if ($("#txtMakerName").length != 0) {
		// 日本語の小文字を大文字に変換(国分システム側が小文字入力不可のため)
		//   ⇒ ユーザ要望によりコメントアウト
		//$("#txtMakerName").val( afConvertStringSmallToBig($("#txtMakerName").val()) )
		$("#hidMakerName").val( $("#txtMakerName").val() );
		if (csFuncChkLength($("#txtMakerName")[0], 50) == false) { return false; }
		apInputJyokenCount += (($("#hidMakerName").val()=="") ? 0 : 1);
		// 区分
		$("#hidMakerNameKbn").val( "1" );
		if ($("#chkMakerNameKbn").attr("checked") == true) {
			$("#hidMakerNameKbn").val( $("#chkMakerNameKbn").val() );
		}
	}
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_MakerName()
%>
, hidMakerName : afAjaxSearch_EscapeSJIS($("#hidMakerName").val())
, hidMakerNameKbn : $("#hidMakerNameKbn").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_MakerName()
%>
<input type="hidden" id="hidMakerName"    name="hidMakerName"    value="">
<input type="hidden" id="hidMakerNameKbn" name="hidMakerNameKbn" value="0">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_MakerName()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME, xIdx)
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME_KUBUN, xIdx) = "0" Then
				xStr = xStr & "(含まない)"
			End If
			Call asCreateHtml_JyokenDisplay_Common("ﾒｰｶｰ名", xStr)
		End If
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_MakerNameに差し替え)
Function afCreateSQL_Where_MakerName(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_MakerName = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME, xWorkIndex) <> "" Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME_KUBUN, xWorkIndex) = "0" Then
			xSql = xSql & " AND NOT EXISTS "
		Else
			xSql = xSql & " AND EXISTS "
		End If
		xSql = xSql & "(SELECT 'X'"
		xSql = xSql & "   FROM UM_Kメーカーマスタ"
		xSql = xSql & "  WHERE UM_Kメーカーマスタ.ﾒｰｶｰ名_検索用 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME, xWorkIndex) & "%'"
		xSql = xSql & "    AND TBL_検索対象.メーカーコード = UM_Kメーカーマスタ.メーカーコード"
		xSql = xSql & ") "
	End If
	
	afCreateSQL_Where_MakerName = xSql
End Function

Sub asCreateSQL_Where_MakerName(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME, vintWorkIndex) <> "" Then
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME_KUBUN, vintWorkIndex) = "0" Then
			xSql = xSql & " AND NOT EXISTS "
		Else
			xSql = xSql & " AND EXISTS "
		End If
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM UM_Kメーカーマスタ WITH(NOLOCK)"
		xSql = xSql & "  WHERE UM_Kメーカーマスタ.メーカー名_検索用 Like ?"
		xSql = xSql & "    AND UM_Kメーカーマスタ.メーカーコード = TBL_検索対象.メーカーコード"
		xSql = xSql & ") "
		Call rSqlControlInfo.AddCommonSql(xSql)
		Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_MKNAME, vintWorkIndex) & "%", 63)	'メーカー名_検索用:Varchar(61)
	End If
	
End Sub
%>
