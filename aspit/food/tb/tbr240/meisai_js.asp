<!-- meisai_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: meisai_js.asp
'*  機能概要　　　: 明細部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Meisai()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Meisai()
'*  機能概要　　: 明細画面(検索実行後)のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.25 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

	//検索実行時間を設定
	$('#idKensakuTime').html('<%= Mid(apstrServerDate, 12, 5) %>' + '現在');

	//ｽｸﾛｰﾙされないﾊﾞｸﾞ対応
	$("#divMeisai_meisai").hide();
	$("#divMeisai_meisai").show();

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


//各ﾎﾞﾀﾝ押下時処理↓↓↓↓↓↓↓↓

	//ページ数変更時
	$("#idSelMeisaiPage").change(function () {

		//ページ数の設定
		var jPage = $('#idSelMeisaiPage').val();
		$('#idhidSelPage').val(jPage);
		
		//実行処理
		asLoadExecute("#divMeisai_meisai",<%= P_CON_PHASE_CHANGEPAGE %>);

	}).bind('keyup keydown', function() {
		$("#idSelMeisaiPage").change();
	});


	//前のデータボタン押下時
	$("#btnPrevData").click(function () {

		//ページ数の設定
		var jPage = $('#idhidSelPage').val();
		jPage = Number(jPage) - 1;
		$('#idhidSelPage').val(jPage);
		
		//実行処理
		asLoadExecute("#divMeisai_meisai",<%= P_CON_PHASE_CHANGEPAGE %>);
	});


	//次のデータボタン押下時
	$("#btnNextData").click(function () {

		//ページ数の設定
		var jPage = $('#idhidSelPage').val();
		jPage = Number(jPage) + 1;
		$('#idhidSelPage').val(jPage);
		
		//実行処理
		asLoadExecute("#divMeisai_meisai",<%= P_CON_PHASE_CHANGEPAGE %>);
	});


//各ﾎﾞﾀﾝ押下時処理↑↑↑↑↑↑↑↑

})


//エラー画像押下処理
function asClickCautionImage(vIdx){

	if ($(".trInfo_" + vIdx).is(':visible')){
		$(".trInfo_" + vIdx).hide();
	}else{
		$(".trInfo_" + vIdx).show();
	}
}


//-->
</script>
<%
End Sub
%>
