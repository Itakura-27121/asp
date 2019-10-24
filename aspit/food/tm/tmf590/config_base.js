/*************************************************************************
 *	ファイル名		: config_base.js
 *	版数			: 001
 *	機能概要		: 基本設定画面のJavaScript関数定義
 *	備考			: 
 *	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
 *					: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
'*					: Rev 12.9.21  新勤怠管理(4次) 項目追加(ｺﾒﾝﾄ入力方法、ﾒｰﾙﾊﾟｽﾜｰﾄﾞ)、仕様追加 by 高木
'*					: Rev 14.4.24  日付切替区分追加 by 樋野
'*					: Rev 14.7.15  勤怠データ（時間）の端数処理機能追加 by 安田
'*					: Rev 14.10.17  人件費累計開始日の追加 by 藤本
 *					: Rev 15.6.8   No.15_019 従業員マスタ(応援交通費) 更新前の入力チェック処理を全面見直し by 吉村
'*	　　　　		: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
 ************************************************************************/

/**
 *機能概要：コマンドボタン定義
 */
$(function() {
    // 更新ボタン押下時処理
    $("#imgUpdate").click(function() {
        asjUpdate();
    });

    //勤怠再計算への影響説明クリック処理
    $("#btnKintaiSaikeisan").click(function () {
        asjKintaiSaikeisan();
    });

	//人件費累計開始日クリック処理
	$("#btnJinkenhiRuikei").click(function() {
	    asjJinkenhiRuikei();
	});
	
    // 日付切替時刻クリック処理
    $("#btnDaySwitch").click(function() {
        asjDaySwitch();
    });
	
	// 端数処理リンククリック処理
    $("#btnHasuShoriSwitch").click(function() {
        asjHasuShoriSwitch();
    });
    
    // 時間表示方法リンククリック処理
    $("#btnJikanHyoujiMethodSwitch").click(function() {
        asjJikanHyoujiMethodSwitch();
    });
    
    // 店舗個別設定ボタン押下時処理
    $("#btnTravelCost").click(function() {
        asjTravelCost();
    });

    // カウント単価設定ボタン押下時処理
    $("#btnConfigTanka").click(function() {
        asjCountTanka();
    });
    
    // 研修完了後処理内容リンククリック処理
    $("#btnKensyuKanryo").click(function() {
        asjKensyuKanryo();
    });
    
    //勤怠締日（社員）セレクト変更時
    $("#selKintaiShimebiShain").change(function(){
		//人件費累計開始日ラベルの内容日付をセット
		asSetJinkenRuikeiKaisibiLbl();
    });
    
    //勤怠締日（社員）開始月・終了月ラジオボタン切替処理
    $("input[name=rdoKintaiGatsudoFlgShain]").change(function(){
		//人件費累計開始日ラベルの内容日付をセット
		asSetJinkenRuikeiKaisibiLbl();
    });
    
     //勤怠締日（PA）セレクト変更時
    $("#selKintaiShimebiPA").change(function(){
		//人件費累計開始日ラベルの内容日付をセット
		asSetJinkenRuikeiKaisibiLbl();
    });
    
    //勤怠締日（PA）開始月・終了月ラジオボタン切替処理
    $("input[name=rdoKintaiGatsudoFlgPA]").change(function(){
		//人件費累計開始日ラベルの内容日付をセット
		asSetJinkenRuikeiKaisibiLbl();
    });

    
    //人件費累計開始日（社員）セレクト変更時
    $("#selJinkenRuikeiKaisiGetuShain").change(function(){
		//人件費累計開始日ラベルの内容日付をセット
		asSetJinkenRuikeiKaisibiLbl();
    });
    
    //人件費累計開始日（PA）セレクト変更時
    $("#selJinkenRuikeiKaisiGetuPA").change(function(){
		//人件費累計開始日ラベルの内容日付をセット
		asSetJinkenRuikeiKaisibiLbl();
    });


	// 研修期間種（社員行）ラジオボタン切替時処理
	$("#rdoKensyuKikan_Syain input").click(function(){
		asjRegistKensyuEditInfoToHidden("Syain");
        asjChangeKensyuKikan("Syain",$("input[name=rdoKensyuKikan_Syain]:checked").val());
    });
    
    // 研修期間種（パート行）ラジオボタン切替時処理
	$("#rdoKensyuKikan_Part input").click(function(){
		asjRegistKensyuEditInfoToHidden("Part");
        asjChangeKensyuKikan("Part",$("input[name=rdoKensyuKikan_Part]:checked").val());
    });
    
    // 研修期間種（アルバイト行）ラジオボタン切替時処理
	$("#rdoKensyuKikan_Arbeit input").click(function(){
		asjRegistKensyuEditInfoToHidden("Arbeit");
        asjChangeKensyuKikan("Arbeit",$("input[name=rdoKensyuKikan_Arbeit]:checked").val());
    });
    
    // 研修期間単位(月or日)（社員行）ラジオボタン切替時処理
	$("#idGatuhiTanni_Syain input").click(function(){
		asjRegistKensyuEditInfoToHidden("Syain");
        asjChangeidGatuhiTanni("Syain",$("input[name=GatuhiTanni_Syain]:checked").val());
    });
    
    // 研修期間単位(月or日)（Part行）ラジオボタン切替時処理
	$("#idGatuhiTanni_Part input").click(function(){
		asjRegistKensyuEditInfoToHidden("Part");
        asjChangeidGatuhiTanni("Part",$("input[name=GatuhiTanni_Part]:checked").val());
    });
    
    // 研修期間単位(月or日)（Arbeit行）ラジオボタン切替時処理
	$("#idGatuhiTanni_Arbeit input").click(function(){
		asjRegistKensyuEditInfoToHidden("Arbeit");
        asjChangeidGatuhiTanni("Arbeit",$("input[name=GatuhiTanni_Arbeit]:checked").val());
    });
	
    //-- シフト申請セレクト切替時処理
    $("#selShinseiKaishiKbn").change(function() {
        asjShiftShinseiChange($(this).val());
    });

    //-- 初期表示処理
    asjShiftShinseiChange($("#hidShinseiKikanKbn").val());
    asDispInitialize();


    //-- 日付切替区分変更時処理
    $("#rdoDaySwitch").change(function() {
        asjOnchangeDayChange($(this).val());
    });
})

/**
 *機能概要：更新処理呼び出し
 */
function asjShiftShinseiChange(jVal) {

	if (jVal == 0) {
		$("#shiftShinsei_No").show();
		$("#shiftShinsei_Week").hide();
		$("#shiftShinsei_Month").hide();
	}else if (jVal == 1 || jVal == 2) {
		$("#shiftShinsei_No").hide();
		$("#shiftShinsei_Week").show();
		$("#shiftShinsei_Month").hide();
	}else{
		$("#shiftShinsei_No").hide();
		$("#shiftShinsei_Week").hide();
		$("#shiftShinsei_Month").show();
	}
	
}

function asDispInitialize() {
	//人件費累計開始日のラベル初期化を行う
	asSetJinkenRuikeiKaisibiLbl();

	//研修期間hidden値の初期化を行う
	asjInitHiddenKensyuEditInfo("Syain");
	asjInitHiddenKensyuEditInfo("Part");
	asjInitHiddenKensyuEditInfo("Arbeit");
	
	//研修ラジオボタンの初期設定を行う
	asjChangeKensyuKikan("Syain",$("input[name=rdoKensyuKikan_Syain]:checked").val());
	asjChangeKensyuKikan("Part",$("input[name=rdoKensyuKikan_Part]:checked").val());
	asjChangeKensyuKikan("Arbeit",$("input[name=rdoKensyuKikan_Arbeit]:checked").val());
}


/**
 *機能概要：人件費累計開始日ラベルの内容日付をセット
 *更新履歴: Rev 14.8.27 新規追加イベント by 藤本
 */
function asSetJinkenRuikeiKaisibiLbl(){
	var xMonthSyain
	var xMonthPA
	//parseInt→→"01"などの文字を1などのInt型に変換（パラメータ：(文字列,何進数)）
		//社員
	if( $("#selKintaiShimebiShain").val() != "99" ){
		if( $("input[name=rdoKintaiGatsudoFlgShain]:checked").val() == "0" ){
			//締め日が開始月の場合→月 , 日+1
			$("#lblJinkenRuikeiKaisibiShain").text(parseInt($("#selJinkenRuikeiKaisiGetuShain").val(),10) + "月" + ($("#selKintaiShimebiShain").val()-0+1) + "日");
		}else{
			//締め日が終了月の場合→月-1 , 日+1
			xMonthSyain = parseInt($("#selJinkenRuikeiKaisiGetuShain").val() - 1,10)
			if( xMonthSyain < 1 ){
				xMonthSyain = 12;
			}
			$("#lblJinkenRuikeiKaisibiShain").text(xMonthSyain + "月" + ($("#selKintaiShimebiShain").val()-0+1) + "日");
		}
	}else{
		$("#lblJinkenRuikeiKaisibiShain").text(parseInt($("#selJinkenRuikeiKaisiGetuShain").val(),10) + "月" + "1" + "日");
	}
		//PA
	if( $("#selKintaiShimebiPA").val() != "99" ){
		if( $("input[name=rdoKintaiGatsudoFlgPA]:checked").val() == "0" ){
			//締め日が開始月の場合→月 , 日+1
			$("#lblJinkenRuikeiKaisibiPA").text(parseInt($("#selJinkenRuikeiKaisiGetuPA").val(),10) + "月" + ($("#selKintaiShimebiPA").val()-0+1) + "日");
		}else{
			//締め日が終了月の場合→月-1 , 日+1
			xMonthPA = parseInt($("#selJinkenRuikeiKaisiGetuPA").val() - 1)
			if( xMonthPA < 1 ){
				xMonthPA = 12;
			}
			$("#lblJinkenRuikeiKaisibiPA").text(xMonthPA + "月" + ($("#selKintaiShimebiPA").val()-0+1) + "日");
		}
	}else{
		$("#lblJinkenRuikeiKaisibiPA").text( parseInt($("#selJinkenRuikeiKaisiGetuPA").val(),10) + "月" + "1" + "日");
	}
}


/**
 *機能概要：研修情報hidden部分の初期化
 *更新履歴: Rev 14.8.27 新規追加イベント by 藤本
 */
 
function asjInitHiddenKensyuEditInfo(xKinmusyu) {
	switch( $("input[name=rdoKensyuKikan_" + xKinmusyu + "]:checked").val() ){
	case "0":
		if( $("input[name=GatuhiTanni_" + xKinmusyu + "]:checked").val() == "0" ){
			$("#hidKensyuKikan_" + xKinmusyu + "_1").val($("#KensyuKikan_" + xKinmusyu).val());
		}else{
			$("#hidKensyuKikan_" + xKinmusyu + "_2").val($("#KensyuKikan_" + xKinmusyu).val());
		}
		break;
	case "1":
		$("#hidKensyuKikan_" + xKinmusyu + "_3").val($("#KensyuKikan_" + xKinmusyu).val());
		break;
	case "2":
		$("#hidKensyuKikan_" + xKinmusyu + "_4").val($("#KensyuKikan_" + xKinmusyu).val());
		break;
	}

}

/**
 *機能概要：研修情報hidden部分へ、現在の入力情報を保存
 *更新履歴: Rev 14.8.27 新規追加イベント by 藤本
 */
 
function asjRegistKensyuEditInfoToHidden(xKinmusyu) {
	switch( $("#hidRdoKensyuKikan_" + xKinmusyu).val() ){
	case "0":
		if( $("#hidGatuhiTanni_" + xKinmusyu).val() == "0" ){
			$("#hidKensyuKikan_" + xKinmusyu + "_1").val($("#KensyuKikan_" + xKinmusyu).val());
		}else{
			$("#hidKensyuKikan_" + xKinmusyu + "_2").val($("#KensyuKikan_" + xKinmusyu).val());
		}
		break;
	case "1":
		$("#hidKensyuKikan_" + xKinmusyu + "_3").val($("#KensyuKikan_" + xKinmusyu).val());
		break;
	case "2":
		$("#hidKensyuKikan_" + xKinmusyu + "_4").val($("#KensyuKikan_" + xKinmusyu).val());
		break;
	}
	$("#hidRdoKensyuKikan_" + xKinmusyu).val( $("input[name=rdoKensyuKikan_" + xKinmusyu + "]:checked").val());
	$("#hidGatuhiTanni_" + xKinmusyu).val($("input[name=GatuhiTanni_" + xKinmusyu + "]:checked").val());
}




/**
 *機能概要：研修期間種ラジオボタン切り替え時のイベント
 *<span id="idGatuhiTanni_Syain"> & 
 *<span id="idGatuhiTanni_Part">  & 
 *<span id="idGatuhiTanni_Arbeit">
 * 内のラベル設定
 *更新履歴: Rev 14.8.27 新規追加イベント by 藤本
 */
 
function asjChangeKensyuKikan(xKinmusyu,xRdoValue) {
	switch (xRdoValue) {
	case "0":
		$("#idGatuhiTanni_" + xKinmusyu).show();
		$("#Label_Of_NYUUSYABIYORI_" + xKinmusyu).show();
		asjChangeidGatuhiTanni(xKinmusyu,$("input[name=GatuhiTanni_" + xKinmusyu + "]:checked").val());
		break;
	case "1":
		$("#idGatuhiTanni_" + xKinmusyu).hide();
		$("#Label_Of_NYUUSYABIYORI_" + xKinmusyu).hide();
		$("#KensyuKikanLabel_" + xKinmusyu).text("日（実労働日数）");
		$("#KensyuKikan_" + xKinmusyu).attr("maxlength",3);
		$("#KensyuKikan_" + xKinmusyu).val($("#hidKensyuKikan_" + xKinmusyu + "_3").val());		//復元
		break;
	case "2":
		$("#idGatuhiTanni_" + xKinmusyu).hide();
		$("#Label_Of_NYUUSYABIYORI_" + xKinmusyu).hide();
		$("#KensyuKikanLabel_" + xKinmusyu).text("時間（実労働時間）");
		$("#KensyuKikan_" + xKinmusyu).attr("maxlength",3)
		$("#KensyuKikan_" + xKinmusyu).val($("#hidKensyuKikan_" + xKinmusyu + "_4").val());		//復元
		break;
	}
}

/**
 *機能概要：研修期間単位（月or日）ラジオボタン切り替え時のイベント
 *更新履歴: Rev 14.8.27 新規追加イベント by 藤本
 */
function asjChangeidGatuhiTanni(xKinmusyu,xRdoValue) {
	switch (xRdoValue) {
	case "0":
		$("#KensyuKikanLabel_" + xKinmusyu).text("ヶ月");
		$("#KensyuKikan_" + xKinmusyu).attr("maxlength",2);
		$("#KensyuKikan_" + xKinmusyu).val($("#hidKensyuKikan_" + xKinmusyu + "_1").val());		//復元
		break;
	case "1":
		$("#KensyuKikanLabel_" + xKinmusyu).text("日");
		$("#KensyuKikan_" + xKinmusyu).attr("maxlength",3);
		$("#KensyuKikan_" + xKinmusyu).val($("#hidKensyuKikan_" + xKinmusyu + "_2").val());		//復元
		break;
	}
}



/**
 *機能概要：更新処理呼び出し
 */
function asjUpdate() {
	// 交通費の上限設定（数値チェック(8,0)・マイナスチェック）
	if (!csFuncIsNumeric2(frmMain.txtTravelCost, 8, 0)) {
		return false;
	}
	if (frmMain.txtTravelCost.value < 0) {
		alert(MSG_ERR003_1);
		frmMain.txtTravelCost.focus();
		return false;
	}
	//研修期間（禁則チェック・数値チェック(在籍期間(2,0)/勤務日数(3,0)/勤務時間(3,0))・正数チェック）
	var xSuffixList = ["_Syain", "_Part", "_Arbeit"];
	for (var xIdx in xSuffixList) {
		var $xKensyuKikan = $("#KensyuKikan" + xSuffixList[xIdx]);
		var xKensyuKikanKubun = $("input[name=rdoKensyuKikan" + xSuffixList[xIdx] + "]:checked").val();
		
		cfValidateSQL_jQueryObj($xKensyuKikan);
		if ($xKensyuKikan.val() != "") {
			var xLength;
			switch (xKensyuKikanKubun) {
			case "0": //在籍期間
				if ($("input[name=GatuhiTanni" + xSuffixList[xIdx] + "]:checked").val() == "0") {
					xLength = 2;
				} else {
					xLength = 3;
				}
				break;
			case "1": //勤務日数
				xLength = 3;
				break;
			case "2": //勤務時間
				xLength = 3;
				break;
			}
			if (!cfValidateIsNumeric2_jQueryObj($xKensyuKikan, xLength, 0)) {
				return false;
			}
			if ($xKensyuKikan.val() - 0 <= 0) {
				alert(cfReplaceMessage(MSG_ERR001_1,"0より大きい数値"));
				csFocus($xKensyuKikan);
				return false;
			}
		}
	}
	
	// 休憩打刻支援：ありの場合に、設定1、設定2のチェック実施
	if ($("input[name=rdoKyukeiDakokuKbn]:checked").val() == "1") {
		//休憩打刻支援（条件付き必須チェック・丸めチェック）
		if ($("#selKyukeiConfigTime1").val() == "0" && $("#selKyukeiConfigTime2").val() == "0") {
			alert("休憩打刻支援ありの時は休憩設定時間を必ず設定してください。");
			csFocus($("#selKyukeiConfigTime1"));
			return false;
		}
		if ( ($("#selKyukeiConfigTime1").val() % $("#selKyukeiTime").val()) != 0 ) {
			alert("時間端数処理・休憩時間に対して休憩設定時間の設定が間違っています。");
			csFocus($("#selKyukeiConfigTime1"));
			return false;
		}
		if ( ($("#selKyukeiConfigTime2").val() % $("#selKyukeiTime").val()) != 0 ) {
			alert("時間端数処理・休憩時間に対して休憩設定時間の設定が間違っています。");
			csFocus($("#selKyukeiConfigTime2"));
			return false;
		}
	}
	
	//カウントの名称1～名称3（禁則チェック・全角文字数チェック(10)）
	var xCountNmIdList = ["txtCountNm1", "txtCountNm2", "txtCountNm3"];
	for (var xIdx in xCountNmIdList) {
		var $xCountNm = $("#" + xCountNmIdList[xIdx]);
		
		cfValidateSQL_jQueryObj($xCountNm);
		if (!cfValidateZenkakuLength_jQueryObj($xCountNm, 10)) {
			return;
		}
	}
	
	//-- 日付切替時刻とシフト開始～終了時間の関係
	var jDayChangeTime	= Number($("#selDayChangeTime_Hour").val()	+ $("#selDayChangeTime_Minute").val());
	var jShiftStartTime = Number($("#selShiftBeginTime_Hour").val() + $("#selShiftBeginTime_Minute").val());
	var jShiftEndTime	= Number($("#selShiftEndTime_Hour").val()	+ $("#selShiftEndTime_Minute").val());
	var xShiftTimeIsError = false;
	
	//-- シフト開始時間がシフト終了時間より小さい場合（0時跨ぎ考慮）
	if (jShiftStartTime > jShiftEndTime){
		//-- 「シフト開始時間～24時」と「0時～シフト終了時間」の範囲をﾁｪｯｸ
		if (jShiftStartTime < jDayChangeTime && jDayChangeTime <= 2400){
			xShiftTimeIsError = true;
		}
		if (0 <= jDayChangeTime && jDayChangeTime < jShiftEndTime){
			xShiftTimeIsError = true;
		}
	}else{
		//-- 「シフト開始時間～シフト終了時間」の範囲をﾁｪｯｸ
		if (jShiftStartTime < jDayChangeTime && jDayChangeTime < jShiftEndTime){
			xShiftTimeIsError = true;
		}
	}
	if (xShiftTimeIsError) {
		alert("日付切替時刻がシフト開始時間～シフト終了時間の範囲内となる設定はできません。");
		csFocus($("#selShiftBeginTime_Hour"));
		return false;
	}
	
	// 更新前確認
	if (!confirm(MSG_COMF003)) {
		return;
	}
	
	// 更新開始
	frmMain.hidUpdate.value = true;
	frmMain.submit();
	return true;
}

/**
*機能概要：勤怠再計算への影響説明文をポップアップ表示
*/
function asjKintaiSaikeisan() {
    // 勤怠再計算への影響説明文を擬似ポップアップ表示
    var xUrl = "../../../food/common_t/help/default.asp";
    var xName = "勤怠再計算への影響説明"
    var xStyle = "toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes";
    var xPopupWin = window.open(xUrl, xName, xStyle);
}

/**
*機能概要：人件費累計開始日の説明文をレイヤ表示
*/
function asjJinkenhiRuikei() {
    // 日付切替時刻説明文を擬似ポップアップ表示
    cfOpenPopup("divConfigJinkenhiRuikeiKaisibiArea");

    csAspitLoad({
        selector   : "#divConfigJinkenhiRuikeiKaisibiArea"
        ,name       : "asjJinkenhiRuikei"
        ,url        : "./sub_Jinkenhi_Ruikei_kaishibi.asp"
        ,data       : ""
        ,procid     : $("#hidProcId").val()
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        ,complete   : function (responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
        }
    });

}


/**
*機能概要：日付切替時刻説明文をレイヤ表示
*/
function asjDaySwitch() {
    // 日付切替時刻説明文を擬似ポップアップ表示
    cfOpenPopup("divConfigDaySwitchArea");

    csAspitLoad({
        selector: "#divConfigDaySwitchArea"
        ,name       : "asjJinkenhiRuikei"
        ,url        : "./sub_day_switch.asp"
        ,data       : ""
        ,procid     : $("#hidProcId").val()
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        ,complete   : function (responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
        }
    });

}

/**
*機能概要：端数処理説明文をレイヤ表示
*/
function asjHasuShoriSwitch() {
    // 端数処理説明文を擬似ポップアップ表示
    cfOpenPopup("divConfigHasuShoriSwitchArea");

    csAspitLoad({
        selector: "#divConfigHasuShoriSwitchArea"
        , name: "asjJinkenhiRuikei"
        , url: "./sub_hasushori_switch.asp"
        , data: ""
        , procid: $("#hidProcId").val()
        , success: function (responseText, textStatus, jqXHR) { // 正常系処理
        }
        , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        , complete: function (responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
        }
    });

}

/**
*機能概要：時間表示方法説明文をレイヤ表示
*/
function asjJikanHyoujiMethodSwitch() {
    // 端数処理説明文を擬似ポップアップ表示
    cfOpenPopup("divConfigJikanHyoujiMethodSwitchArea");

    csAspitLoad({
        selector: "#divConfigJikanHyoujiMethodSwitchArea"
        , name: "asjJinkenhiRuikei"
        , url: "./sub_jikanhyoujimethod_switch.asp"
        , data: ""
        , procid: $("#hidProcId").val()
        , success: function (responseText, textStatus, jqXHR) { // 正常系処理
        }
        , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        , complete: function (responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
        }
    });

}

/**
*機能概要：研修完了時処理内容をレイヤ表示
*/
function asjKensyuKanryo() {    
	// 研修完了時処理内容を擬似ポップアップ表示
    cfOpenPopup("divConfigKensyuKanryoziArea");

    csAspitLoad({
        selector: "#divConfigKensyuKanryoziArea"
        , name: "asjJinkenhiRuikei"
        , url: "./sub_kensyu_kanryo_syori_naiyou.asp"
        , data: ""
        , procid: $("#hidProcId").val()
        , success: function (responseText, textStatus, jqXHR) { // 正常系処理
        }
        , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        , complete: function (responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
        }
    });

}



/**
 *機能概要：交通費上限店舗個別設定画面をレイヤ表示
 */
function asjTravelCost() {
    // 交通費上限店舗個別設定部を擬似ポップアップ表示
    cfOpenPopup("divConfigTravelCostArea");

    var xData = { KigyoCd: xKigyoCd }
    csAspitLoad({
        selector: "#divConfigTravelCostArea"
        , name: "asjJinkenhiRuikei"
        , url: "./sub_travel_cost.asp"
        , data: xData
        , procid: $("#hidProcId").val()
        , success: function (responseText, textStatus, jqXHR) { // 正常系処理
        }
        , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        , complete: function (responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
        }
    });

}


/**
 *機能概要：店舗検索画面をレイヤ表示
 */
function asjCountTanka() {
	// 店舗検索画面を擬似ポップアップ表示
	cfOpenPopup("divSearchTenpoArea");
}

/**
 *機能概要：店舗検索画面の選択処理
 *
 * @param xKigyoCd 企業CD
 * @param xGroupCd GPCD(常に0)
 * @param xTenpoCd 店舗CD
 * @param xName 名称
 */
function asjChoiceTenpo(xKigyoCd, xGroupCd, xTenpoCd, xName) {
var xCountNm = new Array(2);
var xIdx;
	for (xIdx = 0; xIdx < 3; xIdx++) {
		xCountNm[xIdx] = $("#txtCountNm" + (xIdx+1)).val();
		if (xCountNm[xIdx] == "") {
			xCountNm[xIdx] = "カウント" + (xIdx+1)
		}
	}
	
	// 店舗検索画面を閉じる
	cfClosePopup();
	// カウント単価設定部を擬似ポップアップ表示
	cfOpenPopup("divConfigCountTankaArea");

	var xData = {
	        KigyoCd: xKigyoCd
		   , TenpoCd : xTenpoCd
		   , Name : EscapeSJIS(xName)
		   , CountNm1 : EscapeSJIS(xCountNm[0])
		   , CountNm2 : EscapeSJIS(xCountNm[1])
		   , CountNm3 : EscapeSJIS(xCountNm[2])
	}

	csAspitLoad({
	    selector: "#divConfigCountTankaArea"
        , name: "asjJinkenhiRuikei"
        , url: "./sub_count_tanka.asp"
        , data: xData
        , procid: $("#hidProcId").val()
        , success: function (responseText, textStatus, jqXHR) { // 正常系処理
        }
        , error: function (responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // 通信失敗
            alert(MSG_ERR010);
        }
        , complete: function (responseText, textStatus, jqXHR) { // 共通後処理
            // Wait画像非表示
            $("#Ajax_divWait").hide();
        }
	});

}

/**
 *機能概要：休憩打刻支援がありの場合に設定1＆設定2が編集可能
 */
function asjOnclickKyukeiDakokuKbn() {
	if ($("input[name=rdoKyukeiDakokuKbn]:checked").val() == 0) {
		$("#selKyukeiConfigTime1").attr("disabled","disabled");
		$("#selKyukeiConfigTime1").addClass("selDisabled");
		$("#selKyukeiConfigTime2").attr("disabled","disabled");
		$("#selKyukeiConfigTime2").addClass("selDisabled");
	} else {
		$("#selKyukeiConfigTime1").removeAttr("disabled");
		$("#selKyukeiConfigTime1").removeClass("selDisabled");
		$("#selKyukeiConfigTime2").removeAttr("disabled");
		$("#selKyukeiConfigTime2").removeClass("selDisabled");
	}
}

/**
*機能概要：日付切替時刻変更時
*/
function asjOnchangeDayChange() {
    if ($("select[name=selDayChangeTime_Hour]").val() == 00 &&
        $("select[name=selDayChangeTime_Minute]").val() == 00) {
        $("#rdoDaySwitch").hide();
    } else {
        $("#rdoDaySwitch").show();
    }
}

/**
 *機能概要：分析時間が時分単位の場合にシフト時間開始＆終了の分が編集可能
 */
function asjOnclickAnalyzeTime_Tani() {
	if ($("input[name=rdoAnalyzeTime_Tani]:checked").val() == 0) {
		$("#selShiftBeginTime_Minute").attr("disabled","disabled");
		$("#selShiftBeginTime_Minute").addClass("selDisabled");
		$("#selShiftEndTime_Minute").attr("disabled","disabled");
		$("#selShiftEndTime_Minute").addClass("selDisabled");
	} else {
		$("#selShiftBeginTime_Minute").removeAttr("disabled");
		$("#selShiftBeginTime_Minute").removeClass("selDisabled");
		$("#selShiftEndTime_Minute").removeAttr("disabled");
		$("#selShiftEndTime_Minute").removeClass("selDisabled");
	}
}

/**
 *機能概要：Ajax用セッションタイムアウトチェック(共通関数とはurlが異なる)
 */
function asjSessionCheck_Ajax(xText){
	if (xText != null && xText != undefined) {
		if (xText.indexOf("errormsg.asp?errorCd=0") >= 0) {
			top.window.location.href = "../../../../food/common/errormsg.asp?errorCd=0";
			return false;
		}
	}
	return true;
}

