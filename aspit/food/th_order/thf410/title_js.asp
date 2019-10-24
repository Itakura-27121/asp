<!-- title_js.asp -->
<%
'************************************************************************
'*  ファイル名	: title_js.asp
'*  機能概要	: タイトル画面用JavaScript
'*  備考		:
'*  更新履歴  　: Rev 12.10.22  新規作成 by tamura
'************************************************************************

Sub asCreateTitleJavascript()
'************************************************************************
'*  関数名　	: Sub asCreateTitleJavascript() 
'*  機能概要	: JavaScript関数
'*  備考　　	:
'*  更新履歴  　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
%>
<script type="text/javascript">
<!--
/*
	画面ロード時
*/
$(function () {
    /*
		出力条件指定(出力条件変更)押下時処理
    */
    $("#idSearchLayer").click(function () {
        $("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
			$("#idTenpoSelector").css("display","");
			$("#idKigyoSelector").css("display","");
		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });
})
-->
</script>
<%
end sub
%>
