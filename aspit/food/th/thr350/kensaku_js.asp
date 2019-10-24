<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名	: kensaku_js.asp
'*  機能概要	: 検索画面用JavaScript
'*  備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************

Sub asCreateKensakuJavascript()
'************************************************************************
'*  関数名　	: Sub asCreateKensakuJavascript() 
'*  機能概要	: JavaScript関数
'*  備考　　	:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
%>
<script type="text/javascript">
<!--

/*
	画面ロード時
*/
$(function () {

    //-- 納品日範囲指定(単日/範囲)押下時処理
    $("*[name=rdoNouhinbi]").click(function(){
		afDateToCtrl($(this).val());
    })

	$(".img_button").live("click", function(){
		
		// 全画像ボタンをdisabled化
		$(".img_button").attr("disabled", "true");
		
		// name属性からどの画像ボタンが押下されたかを判断
		var xName = $(this).attr("name");
		switch (xName) {
			case "imgReset":	<%' 『入力リセット』（ボタン） %>
				if (confirm(MSG_COMF016)) {
					afReset();
				}
				break;
		}
		
		// 全画像ボタンのDisabled解除
		$(".img_button").removeAttr("disabled");
	})
		
	//-- 初期表示処理
	afOnLoad();
	
})
/*
	初期表示処理
*/
function afOnLoad(){

	$("#selKensu").val(csGetCookie("SelKensu"))
	$("*[name=rdoNouhinbi]:checked").trigger("click");
	afSetWeekDay(0);
	afSetWeekDay(1);
	
}
/*
	入力リセット押下時
*/
function afReset(){

	frmKensaku.reset();
	$("#selKensu").val(csGetCookie("SelKensu"))
	$("*[name=rdoNouhinbi]:checked").trigger("click");
}
/*
	日付(To)の制御
*/
function afDateToCtrl(jValue){

	switch (jValue){
		case "1": // 単日
			$("#idNouhinbi_To select").attr("disabled", true);
			$("#idCalender_Nouhinbi_To").hide();
			$("#idCalender_Nouhinbi_To_Dis").show();
			break;
		case "2": // 範囲
			$("#idNouhinbi_To select").removeAttr("disabled");
			$("#idCalender_Nouhinbi_To").show();
			$("#idCalender_Nouhinbi_To_Dis").hide();
			break;
	}
}
/*
	曜日の設定
*/
function afSetWeekDay(jFlg) {
//-- jFlg(日付 0:From、1:To)

	if (jFlg == 0){
		cfSetWeekdayName_ById("selYear_From","selMonth_From","selDay_From","idWeekDay_From")
	}else{
		cfSetWeekdayName_ById("selYear_To","selMonth_To","selDay_To","idWeekDay_To")
	}
}

-->
</script>
<%
end sub
%>
