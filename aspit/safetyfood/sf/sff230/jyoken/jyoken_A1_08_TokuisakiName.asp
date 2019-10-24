<!-- Rev12.11.6 jyoken_A1_08_TokuisakiName.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_TokuisakiName
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_TokuisakiName()
	afInitialize_Jyoken_TokuisakiName = False
	'初期値をセット
	xstrInitJyoken_TokuisakiName     = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_TokuisakiName = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOKUISAKI_NAME, 0)
	End If
	'正常終了
	afInitialize_Jyoken_TokuisakiName = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_TokuisakiName()
%>
<input type="text" name="txtTokuisakiName" id="txtTokuisakiName" value="" style="width:200px;" maxlength="50">
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_TokuisakiName()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_TokuisakiName() {
	$("#txtTokuisakiName").val("<%= xstrInitJyoken_TokuisakiName%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_TokuisakiName() {
	$("#hidTokuisakiName").val( $("#txtTokuisakiName").val() );
	if (cfValidateZenkakuLength_ById("txtTokuisakiName", 50) == false) { return false; }
	apInputJyokenCount += (($("#hidTokuisakiName").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_TokuisakiName()
%>
, hidTokuisakiName : afAjaxSearch_EscapeSJIS($("#hidTokuisakiName").val())
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_TokuisakiName()
%>
<input type="hidden" id="hidTokuisakiName" name="hidTokuisakiName" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_TokuisakiName()
	Dim xIdx
	Dim xStr
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOKUISAKI_NAME, xIdx) <> "" Then
			xStr = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOKUISAKI_NAME, xIdx)
			Call asCreateHtml_JyokenDisplay_Common("得意先名", xStr)
		End If 
	Next
End Sub
%>


<%
'SQLの条件文を作成する
Function afCreateSQL_Where_TokuisakiName(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_TokuisakiName = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOKUISAKI_NAME, xWorkIndex) <> "" Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT 'X' "
		xSql = xSql & "   FROM UM_K得意先マスタ "
		xSql = xSql & "  WHERE TBL_検索対象_H.仕入先CD = UM_K得意先マスタ.仕入先CD "
		xSql = xSql & "    AND TBL_検索対象_H.会計単位 = UM_K得意先マスタ.会計単位 "
		xSql = xSql & "    AND TBL_検索対象_H.得意先コード = UM_K得意先マスタ.得意先コード "
		xSql = xSql & "    AND (    UM_K得意先マスタ.検索用得意先名漢字名 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOKUISAKI_NAME, xWorkIndex) & "%'"
		xSql = xSql & "          OR UM_K得意先マスタ.検索用得意先名カナ名 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_TOKUISAKI_NAME, xWorkIndex) & "%'"
		xSql = xSql & "        ) "
		xSql = xSql & ") "
		xSql = xSql & " AND TBL_検索対象_H.見積先 = 1 "
	End If
	
	afCreateSQL_Where_TokuisakiName = xSql
End Function
%>
