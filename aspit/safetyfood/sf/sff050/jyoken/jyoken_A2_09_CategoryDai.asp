<!-- Rev 13.9.26 jyoken_A2_09_CategoryDai.asp -->
<%
Response.Charset = "Shift_JIS"

Dim xstrInitJyoken_CategoryDai
Dim xstrInitJyoken_CategoryChu
Dim xstrInitJyoken_CategorySho

'カテゴリ(大)情報保持配列
' 列0 : ID
' 列1 : 名称
Dim apintCategoryDaiCnt
Dim aparrCategoryDaiTbl()

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_CategoryDai()
	Dim xSql
	Dim xParameterList
	afInitialize_Jyoken_CategoryDai = False
	'初期値をセット
	xstrInitJyoken_CategoryDai = ""
	xstrInitJyoken_CategoryChu = ""
	xstrInitJyoken_CategorySho = ""
	'初期条件が存在する場合セット
	If apintJyoken_WorkJyokenCnt > 0 Then
		xstrInitJyoken_CategoryDai = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_DAI, 0)
		xstrInitJyoken_CategoryChu = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_CHU, 0)
		xstrInitJyoken_CategorySho = aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHO, 0)
	End If
	'カテゴリ大一覧取得
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT カテゴリコード_大"
	xSql = xSql & "     , 分類名称"
	xSql = xSql & "  FROM MNT_DFS商品カテゴリ WITH(NOLOCK)"
	xSql = xSql & " WHERE レコード種別 = '1'"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, apintCategoryDaiCnt, aparrCategoryDaiTbl, "afInitialize_Jyoken_CategoryDai(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
		Case SQL_NG
			agintDefault_ErrCd = 99
			Call csOutputLogTxt(err.number, "afInitialize_Jyoken_CategoryDai(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			Set xParameterList = Nothing
			Exit Function
		Case SQL_DATA_NONE
			Set xParameterList = Nothing
			Exit Function
	End Select
	Set xParameterList = Nothing
	'正常終了
	afInitialize_Jyoken_CategoryDai = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_CategoryDai()
	Dim xIdx
%>
<select name="selCategoryDai" id="selCategoryDai" style="width:200px;">
	<option value="" selected></option>
	<%
	If apintCategoryDaiCnt > 0 Then
		For xIdx = 0 To UBound(aparrCategoryDaiTbl, 2)
		%>
		<option value="<%= aparrCategoryDaiTbl(0, xIdx)%>"><%= aparrCategoryDaiTbl(0, xIdx)%>:<%= aparrCategoryDaiTbl(1, xIdx)%></option>
		<%
		Next
	End If
	%>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_CategoryDai()
%>
<script type="text/javascript">
<!--
$(function(){
	// セレクト変更時処理
	$("#selCategoryDai").change(function(){
		afLoadCategoryChuSelect($("#selCategoryDai").val(), "");
	})
	// キーアップ時処理
	$("#selCategoryDai").keyup(function(e){
		switch (e.keyCode) {
			case 38: // 『↑』押下時
			case 40: // 『↓』押下時
				$(this).trigger("click");
				break;
		}
	});
})
// 入力チェック、値セット処理
function afCheckAndSetJyoken_CategoryDai() {
	$("#hidCategoryDai").val( $("#selCategoryDai").val() );
	apInputJyokenCount += (($("#hidCategoryDai").val()=="") ? 0 : 1);
}
// 初期表示処理
function asInitDispJyoken_Category() {
	$("#selCategoryDai").val("<%= xstrInitJyoken_CategoryDai%>");
	afLoadCategoryChuSelect("<%= xstrInitJyoken_CategoryDai%>", "<%= xstrInitJyoken_CategoryChu%>");
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_CategoryDai()
%>
, hidCategoryDai : $("#hidCategoryDai").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_CategoryDai()
%>
<input type="hidden" id="hidCategoryDai" name="hidCategoryDai" value="">
<%
End Sub
%>

<%
'入力済み条件の表示HTMLを生成する(大・中・小まとめて)
Sub asCreateHtml_JyokenDisplay_CategoryDai()
	Dim xIdx
	Dim xSql
	Dim xParameterList
	Dim xTempCnt
	Dim xTempTbl()
	Dim xDispString
	
	If Not cfConnectDatabaseSecond Then
		Call csOutputLogTxt(err.number, "asCreateHtml_JyokenDisplay_CategoryDai(include.asp):cfConnectDatabaseSecond:" & err.Description, "Error", SESSION("PROCID"))
		Exit Sub
	End If
	Set xParameterList = New ParameterList
	
	For xIdx = 0 To UBound(aparrJyoken_WorkJyokenTbl, 2)
	
		If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_DAI, xIdx) <> "" Then
			'カテゴリ(大)の名称を取得
			xParameterList.Clear
			xSql = ""
			xSql = xSql & "SELECT 分類名称"
			xSql = xSql & "  FROM MNT_DFS商品カテゴリ WITH(NOLOCK)"
			xSql = xSql & " WHERE レコード種別 = '1'"
			xSql = xSql & "   AND カテゴリコード_大 = ?"
			Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_DAI, xIdx), 20)	'カテゴリコード_大:Varchar(20)
			'SQL実行
			Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_CategoryDai(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
				Case SQL_NG
					agintDefault_ErrCd = 99
					Call csOutputLogTxt(err.number, "afInitialize_Jyoken_CategoryDai(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
					Set xParameterList = Nothing
					Call cfCloseDatabase
					Exit Sub
				Case SQL_DATA_NONE
					Set xParameterList = Nothing
					Call cfCloseDatabase
					Exit Sub
				Case SQL_SUCCESS
					xDispString = xTempTbl(0, 0)
			End Select
			'カテゴリ(中)の名称を取得
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_CHU, xIdx) <> "" Then
				xParameterList.Clear
				xSql = ""
				xSql = xSql & "SELECT 分類名称"
				xSql = xSql & "  FROM MNT_DFS商品カテゴリ WITH(NOLOCK)"
				xSql = xSql & " WHERE レコード種別 = '2'"
				xSql = xSql & "   AND カテゴリコード_大 = ?"
				xSql = xSql & "   AND カテゴリコード_中 = ?"
				Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_DAI, xIdx), 20)	'カテゴリコード_大:Varchar(20)
				Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_CHU, xIdx), 100)	'カテゴリコード_中:Varchar(100)
				'SQL実行
				Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_CategoryDai(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
					Case SQL_NG
						agintDefault_ErrCd = 99
						Call csOutputLogTxt(err.number, "afInitialize_Jyoken_CategoryDai(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
						Set xParameterList = Nothing
						Call cfCloseDatabase
						Exit Sub
					Case SQL_DATA_NONE
						Set xParameterList = Nothing
						Call cfCloseDatabase
						Exit Sub
					Case SQL_SUCCESS
						xDispString = xDispString & " > " & xTempTbl(0, 0)
				End Select
			End If
			'カテゴリ(小)の名称を取得
			If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHO, xIdx) <> "" Then
				xParameterList.Clear
				xSql = ""
				xSql = xSql & "SELECT 分類名称"
				xSql = xSql & "  FROM MNT_DFS商品カテゴリ WITH(NOLOCK)"
				xSql = xSql & " WHERE レコード種別 = '3'"
				xSql = xSql & "   AND カテゴリコード_大 = ?"
				xSql = xSql & "   AND カテゴリコード_中 = ?"
				xSql = xSql & "   AND カテゴリコード_小 = ?"
				Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_DAI, xIdx), 20)	'カテゴリコード_大:Varchar(20)
				Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_CHU, xIdx), 100)	'カテゴリコード_中:Varchar(100)
				Call xParameterList.AddVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHO, xIdx), 20)	'カテゴリコード_小:Varchar(20)
				'SQL実行
				Select Case cfMkArraySearchData_Param(xSql, xParameterList, xTempCnt, xTempTbl, "asCreateHtml_JyokenDisplay_CategoryDai(include.asp)", SESSION("PROCID"), apblnConst_DebugMode)
					Case SQL_NG
						agintDefault_ErrCd = 99
						Call csOutputLogTxt(err.number, "afInitialize_Jyoken_CategoryDai(include.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
						Set xParameterList = Nothing
						Call cfCloseDatabase
						Exit Sub
					Case SQL_DATA_NONE
						Set xParameterList = Nothing
						Call cfCloseDatabase
						Exit Sub
					Case SQL_SUCCESS
						xDispString = xDispString & " > " & xTempTbl(0, 0)
				End Select
			End If
			Call asCreateHtml_JyokenDisplay_Common("カテゴリ", xDispString)
		End If
	Next
	Set xParameterList = Nothing
	Call cfCloseDatabase
	
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_CategoryDaiに差し替え)
Function afCreateSQL_Where_CategoryDai(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_CategoryDai = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_DAI, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.カテゴリーコード_大 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_DAI, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_CategoryDai = xSql
End Function

Sub asCreateSQL_Where_CategoryDai(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_DAI, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.カテゴリーコード_大 = ?")
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_DAI, vintWorkIndex), 2)	'カテゴリーコード_大:Varchar(2)
	End If
	
End Sub
%>
