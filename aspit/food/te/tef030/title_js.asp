<!-- title_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: title_js.asp
'*  機能概要　　　: ﾀｲﾄﾙ部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Title()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Title()
'*  機能概要　　: ﾀｲﾄﾙ画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.3 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//出力条件指定ﾎﾞﾀﾝｸﾘｯｸ時処理
	$("#imgSearchLayer").click(function () {
		$("#divKensakuFrame").toggle()
		asSetSearchLayer();
	});

	//------------------------------------------------
	// 店舗ログイン時、ボタン非表示にする
	//------------------------------------------------
	<%If Cstr(Session("wk_ComType")) = CON_TENPO Then%>
		$("#imgSearchLayer").hide();
	<%End If%>


})

function asSetSearchLayer(){

	if ($("#divKensakuFrame").is(':visible')){
		$("#imgSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB %>");
		$("#imgSearchLayer").attr("alt","出力条件を非表示にします");
	}else{
		$("#imgSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
		$("#imgSearchLayer").attr("alt","出力条件を表示します");
	}
}

//-->
</script>
<%
End Sub
%>