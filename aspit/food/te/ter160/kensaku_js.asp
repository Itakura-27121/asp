<!-- kensaku_js.asp -->
<%
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索部・コマンド部用JavaScript
'*  備考        :
'*  更新履歴    : Rev 12.7.9   新規作成 by 佐藤
'*              : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 部署セレクト連動対応 by 佐藤
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No13 by 吉村
'************************************************************************

%>

<%
Sub asCreateJavascriptForSearch()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptForSearch() 
'*  機能概要    : 検索部用JavaScript関数
'*  備考        :
'*  更新履歴    : Rev 12.7.9   新規作成 by 佐藤
'*              : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*              : Rev 15.10.7  №15_035 店舗ごとに部署作成・時間表記対応 部署セレクト連動対応 by 佐藤
'*              : Rev 21.11.30 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No13 by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--

$(function () {


    //------------------------------------------------
    // 出力条件指定(出力条件変更)押下時処理
    //------------------------------------------------
    $("#idSearchLayer").click(function () {
        $("#divKensaku").toggle()
		if ($("#divKensaku").is(':visible')){
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB %>");
		    $("#idSearchLayer").attr("alt","出力条件を非表示にします");
		    
		    //企業ｾﾚｸﾄを表示する
			if ($("#idKigyoSelector").length > 0){
				$("#idKigyoSelector").css("display","");
			}
			//店舗ｾﾚｸﾄを表示する
			if ($("#idTenpoSelector_c").length > 0){
				$("#idTenpoSelector_c").css("display","");
			}

		}else{
		    $("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
		    $("#idSearchLayer").attr("alt","出力条件を表示します");
		}
    });
  
   
})

//曜日名表示
function afGetYoubi_F()
{
	var xDate;
	xDate = $("#idFromYear").val() + "/" + $("#idFromMonth").val() + "/" + $("#idFromDay").val()

	$("#hidJyugyoinDefaultDate").val(xDate);


	<% csGetDayname "frmKensaku.selFromYear", _
					"frmKensaku.selFromMonth", _
					"frmKensaku.selFromDay","idFromYoubi" %>
					
	return true;
}


// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(ﾌﾟﾚﾋﾞｭｰ)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPrevDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPreview").hide();
	}else{
		$("#imgPreview").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(帳票設定)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgPdfSetDisplay(jFlg){
	if (jFlg == 0){
		$("#imgPdfBase").hide();
	}else{
		$("#imgPdfBase").show();
	}
}

// ==========================================
// 機能概要: ｺﾏﾝﾄﾞ(検索実行)ﾎﾞﾀﾝ表示切替
// ==========================================
function asjSetImgSearchSetDisplay(jFlg){
	if (jFlg == 0){
		$("#imgSearch").hide();
	}else{
		$("#imgSearch").show();
	}
}
// ==========================================
// 機能概要: コマンドボタン押下
// ==========================================
 function asjPrepareExecute(jBtnMode){
// jBtnMode 1:プレビュー 2:検索実行


	// 入力チェック
	if (!afItemChk()){
		return false;
	}


	//クッキーに保存
	if (frmKensaku.hidShiftMode.value != "2") {
		csSetCookie("JugyoinKubun2",$("input[name=rdoJugyoin]:checked").val());
	}else{
	//従業員固定モード時は全員を選択
		csSetCookie("JugyoinKubun2", "2");
	}

	
	if (jBtnMode == 1) {
	// 1:プレビュー
	
		$("#idJyugyoinName").text("");
		
		// 表示制御 - ボタンを非表示に
		asjSetImgPrevDisplay(0);		// プレビューボタン
	
		asjSetImgPdfSetDisplay(0);		// 帳票設定ボタン
				
	}else{
	//2:検索実行
	
		asjSetImgSearchSetDisplay(0);	// 検索実行ボタン		
	}

	asjExecute(jBtnMode);
	
 }
 
  /***
 * 機能概要:: 明細表示処理実行
 ***/
 function asjExecute(jBtnMode){

	// Wait画像表示
	$("#Ajax_divWait").show();
	
	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({timeout:180000, type:"GET"});

	$("#divMeisai").html('');
 	$("#divMeisaiForPDF").html('');
       
    if (jBtnMode == 1) {
		jLoad = "#divMeisaiForPDF";
    }else{
		jLoad = "#divMeisai";
    }
	
	
	
	//検索条件非表示
    $("#divKensaku").hide();
    
     //出力条件ボタン制御

	$("#idSearchLayer").attr("src","<%= G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB %>");
	$("#idSearchLayer").attr("alt","出力条件を表示します");
	
        $(jLoad).load
		(  "../ter160/crw.asp"
		 , {
			YearF				: frmKensaku.selFromYear.value
		   ,MonthF				: frmKensaku.selFromMonth.value
		   ,DayF				: frmKensaku.selFromDay.value
		   ,selKigyo			: frmKensaku.selKigyoList.value
		   ,selTenpo			: frmKensaku.selTenpo.value
		   ,selBusho			: frmKensaku.selBusho.value
  		   ,rdoJugyoin			: $("input[name=rdoJugyoin]:checked").val()
		   ,txtJyugyoin         : frmKensaku.txtJyugyoin.value 
		   ,Kitenbi			    : frmKensaku.hidKitenbi.value 
		   ,ShiftMode			: frmKensaku.hidShiftMode.value 
		   ,rdoSearch			: $("input[name=rdoSearch]:checked").val() 
		   ,hidFlagManageBusho	: $("#idBusho2Selector_FlagManageBusho").val() 
		   ,hidPage			    : csGetCookie('hidPage')
		   ,hidDate				: csGetCookie('hidDate')
		   ,hidTime			    : csGetCookie('hidTime')
             
        }
         , function(text, status) {asjExecute_CallBack(text, status,jBtnMode);}
        ); 
        

       
}

// ==========================================
// 機能概要: ｺｰﾙﾊﾞｯｸ処理
// ==========================================
function asjExecute_CallBack(text, status,jBtnMode) {

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	
	if (!csSessionCheck_Ajax(text)) {
　　    return;
　　} else {
	
		if (status == "success") {
			// 通信成功
		
			
		} else if (status == "timeout") {
			// ﾀｲﾑｱｳﾄ
			asjSetTimeOutHtml();
		} else {
			// 通信失敗
			alert("非同期通信に失敗しました");
		}
	}

	if (jBtnMode == 1) {
		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
		asjSetImgPrevDisplay(1);	 // プレビューボタン
		asjSetImgPdfSetDisplay(1);   // 帳票設定ボタン
	
	}else{
	
		//ｺﾏﾝﾄﾞﾎﾞﾀﾝ使用可
		asjSetImgSearchSetDisplay(1);	 // 検索ボタン
	
	}

}
 


//入力チェック
function afItemChk() {
var J_MIN_YEAR = 1900;
var J_MAX_YEAR = 2999;

	/*----------------------- */
	/* 対象期間(FROM) */
	/*----------------------- */
	//年の入力チェック
	if (!cfValidateIsBlank_ById("idFromYear", '対象日From')){ return false; }

	//全角文字から半角文字へ変換
	cfConvertToHankaku_ById("idFromYear");
	
	if ($("#idFromYear").val() < J_MIN_YEAR) {
		$("#idFromYear").focus();
		alert(MSG_ERR012);
		return false;
	}	
	

	if (J_MAX_YEAR < $("#idFromYear").val()){
		$("#idFromYear").focus();
		alert(MSG_ERR012);
		return false;
	}
	
	//日付の妥当性チェック
	if (!cfValidateIsDate_ById("idFromYear","idFromMonth","idFromDay")) {return false;}


	/*----------------------*/
	/* 従業員  */
	/*----------------------*/
	//全角から半角へ変更
	cfConvertToHankaku_ById("txtJyugyoin");
	
	//数値、正数、整数チェック
	if (!cfValidateIsCode_ById("txtJyugyoin")) {return false;}
	
	//桁数チェック
	if (!cfValidateLength_ById("txtJyugyoin",8)) {return false;}
	
	
	//スマートフォン/通常モードの場合、従業員別を選択時は従業員CDは必須項目
	if (frmKensaku.hidShiftMode.value == "1") {
		if ($("input[name=rdoSearch]:checked").val() == "1") {
			if (!cfValidateIsBlank_ById("txtJyugyoin", '従業員CD')){ return false; }
		}
	}
	
	
	return true;

}

/**
 *機能概要：Cookieからの初期設定値ロード
 */
function asjCookieLoad() {
var xValue;
	
	// 従業員区分
	xValue = csGetCookie("JugyoinKubun2");
	
	if (xValue == "") {
		xValue = "2";
	}
	
	$("input[name=rdoJugyoin]").val([xValue]);

}

//リセット
function asjClearSubWin() {

	// 検索条件をクリア
	frmKensaku.reset();
	afGetYoubi_F();
	
	$("#idJyugyoinName").text("");

	asjCookieLoad();

}

var openedIndex = ""
function asDisabledSwitch(vIdx)
{

	// 既に開いている食材詳細を閉じる	
    if ((openedIndex != "") && (openedIndex != vIdx)) {
         asDisabledSwitch(openedIndex);
    }
    
    if ($("#divFoodMeisaiT_" + vIdx).css("display") == "none") {
	//明細行表示

		$("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(0deg)"); 
		      
        $("#divFoodMeisaiT_" + vIdx).css("display","");
		$("#divFoodMeisaiB_" + vIdx).css("display","");
		openedIndex = vIdx;

    }else{
  	//明細行非表示

        $("#fontYajirushi_" + vIdx).css("-webkit-transform", "rotate(-90deg)");
 
		$("#divFoodMeisaiT_" + vIdx).css("display","none");
		$("#divFoodMeisaiB_" + vIdx).css("display","none");
		openedIndex = "";
    }
    
}


var openedIndex_pc = ""
function asDisabledSwitch_pc(vIdx)
{


	// 既に開いている食材詳細を閉じる	
    if ((openedIndex_pc != "") && (openedIndex_pc != vIdx)) {
         asDisabledSwitch_pc(openedIndex_pc);
    }


    if ($("#divFoodMeisaiT_" + vIdx).css("display") == "none") {
	//明細行表示
	
		$("#fontYajirushi_" + vIdx).removeClass("rotation90");
		$("#fontYajirushi_" + vIdx).addClass("rotation0");
      
        $("#divFoodMeisaiT_" + vIdx).css("display","");
		$("#divFoodMeisaiB_" + vIdx).css("display","");
		openedIndex_pc = vIdx;

    }else{
 	//明細行非表示
 

		$("#fontYajirushi_" + vIdx).removeClass("rotation0");
		$("#fontYajirushi_" + vIdx).addClass("rotation90");

		$("#divFoodMeisaiT_" + vIdx).css("display","none");
		$("#divFoodMeisaiB_" + vIdx).css("display","none");
		openedIndex_pc = "";
    }

}


// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asjSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span style="color: red; font-weight: bold;">処理がタイムアウトになりました<br>時間をおいて再度実行してください</span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai").html(jHtml);
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#Ajax_divWait").show();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.5  新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitHide() {
    $("#Ajax_divWait").hide();
}
<%'JS関数afAjaxSearch_EscapeSJISの追加'%>
$(function(){
    var script_tag     = document.createElement("script");
    script_tag.type    = "text/javascript";
    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);
});

// ==========================================
// 機能概要: Body onload時処理
// ==========================================
function asjOnLoad(vErrCd, vShiftMode)
{
	// 初期表示にエラーが発生している場合、
	// コマンドボタンや出力条件指定ボタンを非表示にする
	
	if (vErrCd != 0) {
		// ｺﾏﾝﾄﾞﾎﾞﾀﾝ表示制御
		asjSetImgPrevDisplay(0);
		asjSetImgPdfSetDisplay(0);
	
		// ﾀｲﾄﾙ部横(検索条件表示)ﾎﾞﾀﾝ
		$("#idSearchLayer").hide();

	}else{

		afGetYoubi_F();	

		if (vShiftMode != 2) {
		//通常モード
		
			//クッキー値の呼び出し
			asjCookieLoad();
			
		}else{
		//従業員固定モード
	
			//検索実行
			asjPrepareExecute(2);
		}
	}
	
}

-->
</script>
<%
End Sub
%>

