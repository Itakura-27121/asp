<!-- Rev 13.9.26 jyoken_A2_10_CategoryChu.asp -->
<%
Response.Charset = "Shift_JIS"

%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_CategoryChu()
	afInitialize_Jyoken_CategoryChu = True
End Function
%>

<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_CategoryChu()
%>
<select name="selCategoryChu" id="selCategoryChu" style="width:200px;" disabled>
</select>
<%
End Sub
%>

<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_CategoryChu()
%>
<script type="text/javascript">
<!--
$(function(){
	// セレクト変更時処理
	$("#selCategoryChu").change(function(){
		afLoadCategoryShoSelect($("#selCategoryDai").val(), $("#selCategoryChu").val(), "");
	})
	// キーアップ時処理
	$("#selCategoryChu").keyup(function(e){
		switch (e.keyCode) {
			case 38: // 『↑』押下時
			case 40: // 『↓』押下時
				$(this).trigger("click");
				break;
		}
	});
})
// カテゴリ(中)セレクトの再読込み処理
var xJyoken_CategoryChu_InitFlag = false;
function afLoadCategoryChuSelect(xDaiCode, xChuCode) {
	// 現在の表示をクリア
	$("#selCategoryChu").html("");
	$("#selCategoryChu").attr("disabled", "disabled");
	$("#selCategorySho").html("");
	$("#selCategorySho").attr("disabled", "disabled");
	// カテゴリ(大)コードが"選択なし"の場合 ⇒ 処理を抜ける
	if (xDaiCode == "") { return; }
	// カテゴリ中の初期選択値入力が有る場合は初期表示フラグを立てる
	xJyoken_CategoryChu_InitFlag = (xChuCode != "");
	// Ajax処理実施
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#selCategoryChu").load
		(  "../sff050/ajax_reload_select_category_chu.asp"
		 , {  hidDaiCode : xDaiCode
		    , hidChuCode : xChuCode
           }
         , function(text, status) {afLoadCategoryChuSelect_CallBack(text, status);}
        );
}
// カテゴリ(中)セレクトの再読込み(コールバック)
function afLoadCategoryChuSelect_CallBack(text, status) {
	if (status == "success") {
		$("#selCategoryChu").removeAttr("disabled");
		if (xJyoken_CategoryChu_InitFlag == true) {
			// 初期表示時の場合
			afLoadCategoryShoSelect("<%= xstrInitJyoken_CategoryDai%>", "<%= xstrInitJyoken_CategoryChu%>", "<%= xstrInitJyoken_CategorySho%>");
		} else {
			// 初期表示以外の場合
			afLoadCategoryShoSelect($("#selCategoryDai").val(), $("#selCategoryChu").val(), "");
		}
	}
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_CategoryChu() {
	$("#hidCategoryChu").val( $("#selCategoryChu").val() );
	apInputJyokenCount += (($("#hidCategoryChu").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_CategoryChu()
%>
, hidCategoryChu : $("#hidCategoryChu").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_CategoryChu()
%>
<input type="hidden" id="hidCategoryChu" name="hidCategoryChu" value="">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_CategoryChu()
	'カテゴリ(大)でまとめて表示を行う
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_CategoryChuに差し替え)
Function afCreateSQL_Where_CategoryChu(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_CategoryChu = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_CHU, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.カテゴリーコード_中 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_CHU, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_CategoryChu = xSql
End Function

Sub asCreateSQL_Where_CategoryChu(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_CHU, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.カテゴリーコード_中 = ?")
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_CHU, vintWorkIndex), 2)	'カテゴリーコード_中:Varchar(2)
	End If
	
End Sub
%>
