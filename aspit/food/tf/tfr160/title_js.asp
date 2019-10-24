<!-- title_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: title_js.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀｲﾄﾙ部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
%>

<%
Sub asTitleJavaScript()
'************************************************************************
'*  関数名　　　: Sub asTitleJavaScript()
'*  機能概要　　: ﾀｲﾄﾙ画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.12.10 新規作成 by 井上
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//出力条件指定ﾎﾞﾀﾝｸﾘｯｸ時処理
	$("#imgSearchLayer").click(function () {
		$("#divKensaku").toggle();
		asjSetSearchLayer();
	});
    
})

function asjSetSearchLayer(){

	if ($("#divKensaku").is(':visible')){
		$("#imgSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF %>");
		$("#imgSearchLayer").attr("alt","出力条件を非表示にします");
	}else{
		$("#imgSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TF %>");
		$("#imgSearchLayer").attr("alt","出力条件を表示します");
	}
	
	//企業ｾﾚｸﾄを表示する
	if ($("#idKigyoSelector").length > 0){
		$("#idKigyoSelector").css("display","");
	}
	//店舗ｾﾚｸﾄを表示する
	if ($("#idTenpoSelector").length > 0){
		$("#idTenpoSelector").css("display","");
	}
}

//-->
</script>
<%
End Sub
%>