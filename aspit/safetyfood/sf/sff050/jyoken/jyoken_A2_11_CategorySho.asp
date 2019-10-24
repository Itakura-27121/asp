<!-- Rev 13.9.26 jyoken_A2_11_CategorySho.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
'画面表示用の初期処理
Function afInitialize_Jyoken_CategorySho()
	afInitialize_Jyoken_CategorySho = True
End Function
%>


<%
'条件入力用のHTMLを生成する
Sub asCreateHtml_JyokenInput_CategorySho()
%>
<select name="selCategorySho" id="selCategorySho" style="width:200px;" disabled>
</select>
<%
End Sub
%>


<%
'条件入力用のJavascriptを生成する
Sub asCreateHtml_JyokenJavascript_CategorySho()
%>
<script type="text/javascript">
<!--
// カテゴリ(小)セレクトの再読込み処理
function afLoadCategoryShoSelect(xDaiCode, xChuCode, xShoCode) {
	// 現在の表示をクリア
	$("#selCategorySho").html("");
	$("#selCategorySho").attr("disabled", "disabled");
	// カテゴリ(大)・(中)コードが"選択なし"の場合Disabledして処理を抜ける
	if ((xDaiCode == "") || (xChuCode == "")) { return;	}
	// Ajax処理実施
	$.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
	$("#selCategorySho").load
		(  "../sff050/ajax_reload_select_category_sho.asp"
		 , {  hidDaiCode : xDaiCode
		    , hidChuCode : xChuCode
		    , hidShoCode : xShoCode
           }
         , function(text, status) {afLoadCategoryShoSelect_CallBack(text, status);}
        );
}
// カテゴリ(小)セレクトの再読込み(コールバック)
function afLoadCategoryShoSelect_CallBack(text, status) {
	if (status == "success") {
		$("#selCategorySho").removeAttr("disabled");
		//$("#selCategorySho").trigger("change");
	}
}
// 入力チェック、値セット処理
function afCheckAndSetJyoken_CategorySho() {
	$("#hidCategorySho").val( $("#selCategorySho").val() );
	apInputJyokenCount += (($("#hidCategorySho").val()=="") ? 0 : 1);
}
-->
</script>
<%
End Sub
%>

<%
'AjaxでのPOST用のコードを生成する
Sub asCreateHtml_AjaxPost_CategorySho()
%>
, hidCategorySho : $("#hidCategorySho").val()
<%
End Sub
%>

<%
'入力条件セット用のhiddenのHTMLを生成する
Sub asCreateHtml_Hidden_CategorySho()
%>
<input type="hidden" id="hidCategorySho" name="hidCategorySho" value="">
<%
End Sub
%>


<%
'入力済み条件の表示HTMLを生成する
Sub asCreateHtml_JyokenDisplay_CategorySho()
	'カテゴリ(大)でまとめて表示を行う
End Sub
%>


<%
'SQLの条件文を作成する(Rev 13.9.26：使用終了、asCreateSQL_Where_CategoryShoに差し替え)
Function afCreateSQL_Where_CategorySho(xSessionId, xWorkDateTime, xWorkIndex)
	Dim xSql
	afCreateSQL_Where_CategorySho = ""
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHO, xWorkIndex) <> "" Then
		xSql = " AND TBL_検索対象.カテゴリーコード_小 = '" & aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHO, xWorkIndex) & "'"
	End If
	
	afCreateSQL_Where_CategorySho = xSql
End Function

Sub asCreateSQL_Where_CategorySho(ByVal vstrSessionId, ByVal vstrWorkDateTime, ByVal vintWorkIndex, ByRef rSqlControlInfo)
	
	If aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHO, vintWorkIndex) <> "" Then
		Call rSqlControlInfo.AddCommonSql(" AND TBL_検索対象.カテゴリーコード_小 = ?")
		Call rSqlControlInfo.AddCommonVarchar(aparrJyoken_WorkJyokenTbl(P_CON_JYOKEN_CATEGORI_SHO, vintWorkIndex), 2)	'カテゴリーコード_小:Varchar(2)
	End If
	
End Sub
%>
