<!-- Rev 13.9.26 jyoken_A2_12_CategoryShohin.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_CategoryShohin
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_CategoryShohin()
	afInitialize_Jyoken_CategoryShohin = False
	'初期値をセット
	xstrInitJyoken_CategoryShohin = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_CategoryShohin = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHOHIN, 0)
	End If
	'正常終了
	afInitialize_Jyoken_CategoryShohin = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_CategoryShohin()
%>
<input type="text" name="txtCategoryShohin" id="txtCategoryShohin" maxlength="50" style="width:200px;">
</select>
<%
End Sub
%>


<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_CategoryShohin()
%>
<script type="text/javascript">
<!--
// 初期表示処理
function asInitDispJyoken_CategoryShohin() {
	$("#txtCategoryShohin").val("<%= xstrInitJyoken_CategoryShohin%>");
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_CategoryShohin() {
	$("#hidCategoryShohin").val( $("#txtCategoryShohin").val() );
	apInputJyokenCount += (($("#hidCategoryShohin").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_CategoryShohin()
%>
, hidCategoryShohin : afAjaxSearch_EscapeSJIS($("#hidCategoryShohin").val())
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_CategoryShohin()
%>
<input type="hidden" id="hidCategoryShohin" name="hidCategoryShohin" value="">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_CategoryShohin()
	Dim xIdx
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
		Call asCreateHtml_JyokenDisplay_Common("カテゴリ商品群", aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHOHIN, xIdx))
	Next
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_CategoryShohinに差し替え)
Function afCreateSQL_Where_CategoryShohin(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_CategoryShohin = ""
	
	xSql = ""
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHOHIN, 0) <> "" Then
		xSql = xSql & " AND EXISTS (SELECT 'X'"
		xSql = xSql & "               FROM MNT_DFS商品カテゴリ"
		xSql = xSql & "              WHERE MNT_DFS商品カテゴリ.レコード種別 = '3'"
		xSql = xSql & "                AND MNT_DFS商品カテゴリ.該当商品群 Like '%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHOHIN, 0) & "%'"
		xSql = xSql & "                AND TBL_検索対象.[カテゴリーコード_大] = MNT_DFS商品カテゴリ.[カテゴリコード_大]"
		xSql = xSql & "                AND TBL_検索対象.[カテゴリーコード_中] = MNT_DFS商品カテゴリ.[カテゴリコード_中]"
		xSql = xSql & "                AND TBL_検索対象.[カテゴリーコード_小] = MNT_DFS商品カテゴリ.[カテゴリコード_小]"
		xSql = xSql & "            )"
	End If
	
	afCreateSQL_Where_CategoryShohin = xSql
End Function

Sub asCreateSQL_Where_CategoryShohin(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	Dim xSql
	xSql = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHOHIN, vintWorkIndex) <> "" Then
		xSql = xSql & " AND EXISTS "
		xSql = xSql & "(SELECT *"
		xSql = xSql & "   FROM MNT_DFS商品カテゴリ WITH(NOLOCK)"
		xSql = xSql & "  WHERE MNT_DFS商品カテゴリ.レコード種別 = '3'"
		xSql = xSql & "    AND MNT_DFS商品カテゴリ.該当商品群 Like ?"
		xSql = xSql & "    AND MNT_DFS商品カテゴリ.[カテゴリコード_大] = TBL_検索対象.[カテゴリーコード_大]"
		xSql = xSql & "    AND MNT_DFS商品カテゴリ.[カテゴリコード_中] = TBL_検索対象.[カテゴリーコード_中]"
		xSql = xSql & "    AND MNT_DFS商品カテゴリ.[カテゴリコード_小] = TBL_検索対象.[カテゴリーコード_小]"
		xSql = xSql & ")"
		Call rSqlControlInfo.AddCommonSql(xSql)
		Call rSqlControlInfo.AddCommonVarchar("%" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHOHIN, vintWorkIndex) & "%", 702)	'該当商品群:Varchar(700)
	End If
	
End Sub
%>
