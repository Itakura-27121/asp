/*************************************************************************
 *	ファイル名		: config_timezone.js
 *	版数			: 001
 *	機能概要		: 勤務区分設定画面のJavaScript関数定義
 *	備考			: 
 *	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
 *	　　　　		: 2011/09/02 Rev 11.9.2   勤怠応援先人件費対応 by 橋本
 *	　　　　		: Rev 11.12.14 新勤怠管理対応（初期設定～クリア処理 追加） by 高木
 *	　　　　		: Rev 15.6.8   応援交通費対応(UP率3桁制限追加) by 田中
 *					: Rev 15.6.8   No.15_019 従業員マスタ(応援交通費) 確認メッセージの見直し by 吉村
 ************************************************************************/

/**
 *機能概要：コマンドボタン定義
 */
$(function() {
	// 更新ボタン押下時処理
	$("#imgUpdate").click(function(){
		asjUpdate();
	});
	
	// 削除ボタン押下時処理
	$("#imgDelete").click(function(){
		asjDelete();
	});
	
	// 削除ボタン押下時処理
	$("#imgReset").click(function(){
		asjReset();
	});
})


//------ ○初期化処理
/**
 *機能概要：ロード時、入力リセット時に呼び出される初期化処理
 */
function asjFormInitialize() {
var xTekiyoKbn;
var xIdx;
	for (xIdx in apTekiyoKbnList) {
		xTekiyoKbn = apTekiyoKbnList[xIdx];
		asjOnChangeTankaTimeZone(xTekiyoKbn);
	}
}


//------ ○コマンド

/**
 *機能概要：更新処理呼び出し
 */
function asjUpdate() {
var xTekiyoKbn;
var xIdx;
	//○単価時間適用日付(日付妥当性チェック・過去チェック)
	if (!asjCheckBeginDate()) {
		return false;
	}
	for (xIdx in apTekiyoKbnList) {
		xTekiyoKbn = apTekiyoKbnList[xIdx];
		
		//○単価1～4開始時間（ペアチェック、入力順序チェック、範囲チェック）
		if (!asjCheckTankaTime(xTekiyoKbn)) {
			return false;
		}
		
		//○深夜時間帯設定（飛び石チェック、対応単価時刻必須チェック）
		if (!asjCheckNightKbn(xTekiyoKbn)) {
			return false;
		}
		
		//○単価1～4UP設定（数値チェック、マイナスチェック、対応単価時刻必須チェック）
		if (!asjCheckTankaUpNum(xTekiyoKbn)) {
			return false;
		}
		
		//○残業UP設定（数値チェック、マイナスチェック、単価時刻1必須チェック）
		if (!asjCheckTankaOverUpNum(xTekiyoKbn)) {
			return false;
		}
		
		//○基本単価UP設定（数値チェック、マイナスチェック、単価時刻1必須チェック）
		if (!asjCheckTankaBaseUpNum(xTekiyoKbn)) {
			return false;
		}
		
		//○深夜単価の労働基準チェック
		// →今回実装しない
		
		//○残業単価の労働基準チェック
		// →今回実装しない
		
		//○期間（必須チェック、入力順序チェック、日付妥当性チェック、単価時刻1必須チェック）
		if (!asjCheckDateFromTo(xTekiyoKbn)) {
			return false;
		}
	}
	//○期間の重複チェック
	if (!asjCheckDateFromToDuplecate()) {
		return false;
	}
	
	if (!confirm(MSG_COMF003)) {
		return false;
	}
	
	//更新処理呼び出し
	frmMain.hidUpdate.value = true;
	frmMain.submit();
	return true;
}

/**
 *機能概要：削除処理呼び出し
 */
function asjDelete() {
    if (!confirm(MSG_COMF004)) {
		return false;
	}
	
	frmMain.hidDelete.value = true;
	frmMain.submit();
	return true;
}

//------ ○メイン画面

/**
 *機能概要：入力リセット
 */
function asjReset() {
	frmMain.reset();
	asjFormInitialize();
}

/**
 *機能概要：時間帯変更処理
 *
 * @param xTekiyoKbn 適用区分
 */
function asjOnChangeTankaTimeZone(xTekiyoKbn) {
var xHour;
var xMinute;
var xTimeList = new Array();
var xRow;
var xIdx;
var xIdx2;
	for (xIdx = 0; xIdx < 4; xIdx++) {
		xRow = xIdx + 1;
		xHour = document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-" + xRow);
		xMinute = document.getElementById("selTankaTime_Minute_" + xTekiyoKbn + "-" + xRow);
		if (xHour.value == "NOSELECT" || xMinute.value == "NOSELECT") {
			document.getElementById("hidTankaTime_Time_" + xTekiyoKbn + "-" + xRow).value = "";
		} else {
			xTimeList.push("～　" + xHour.value + "：" + xMinute.value);
			document.getElementById("hidTankaTime_Time_" + xTekiyoKbn + "-" + xRow).value = xHour.value + ":" + xMinute.value;
		}
		document.getElementById("lblTankaTime_To_" + xTekiyoKbn + "-" + xRow).innerHTML = "";
	}
	if (xTimeList.length > 1) {
		// 配列の先頭の要素を末尾へ
		xTimeList.push(xTimeList.shift());
		for (xIdx = 0; xIdx < 4; xIdx++) {
			xRow = xIdx + 1;
			xHour = document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-" + xRow);
			xMinute = document.getElementById("selTankaTime_Minute_" + xTekiyoKbn + "-" + xRow);
			if (xHour.value != "NOSELECT" && xMinute.value != "NOSELECT") {
				// 先頭から順に返す
				document.getElementById("lblTankaTime_To_" + xTekiyoKbn + "-" + xRow).innerHTML = xTimeList.shift();
			}
		}
	}
}

/**
 *機能概要：初期設定
 */
function afSinyaTime(xKbn)
{
var xIdx;
	
	if ($("#selTankaTime_Hour_"+xKbn+"-1").val()	== "05" &&
		$("#selTankaTime_Minute_"+xKbn+"-1").val()	== "00" &&
		$("#hidTankaTime_Time_"+xKbn+"-1").val()	== "05:00" && 
		$("#selTankaNight_"+xKbn+"-1").val()		== 0 &&
		$("#txtTankaUpNum_"+xKbn+"-1").val()		== "" &&
		$("#selTankaUpKbn_"+xKbn+"-1").val()		== 1 &&
		
		$("#selTankaTime_Hour_"+xKbn+"-2").val()	== "22" &&
		$("#selTankaTime_Minute_"+xKbn+"-2").val()	== "00" &&
		$("#hidTankaTime_Time_"+xKbn+"-2").val()	== "22:00" && 
		$("#selTankaNight_"+xKbn+"-2").val()		== 1 &&
		$("#txtTankaUpNum_"+xKbn+"-2").val()		== "25" &&
		$("#selTankaUpKbn_"+xKbn+"-2").val()		== 1 &&
		
		$("#selTankaTime_Hour_"+xKbn+"-3").val()	== "NOSELECT" &&
		$("#selTankaTime_Minute_"+xKbn+"-3").val()	== "NOSELECT" &&
		$("#hidTankaTime_Time_"+xKbn+"-3").val()	== "" && 
		$("#selTankaNight_"+xKbn+"-3").val()		== 0 &&
		$("#txtTankaUpNum_"+xKbn+"-3").val()		== "" &&
		$("#selTankaUpKbn_"+xKbn+"-3").val()		== 1 &&
		
		$("#selTankaTime_Hour_"+xKbn+"-4").val()	== "NOSELECT" &&
		$("#selTankaTime_Minute_"+xKbn+"-4").val()	== "NOSELECT" &&
		$("#hidTankaTime_Time_"+xKbn+"-4").val()	== "" && 
		$("#selTankaNight_"+xKbn+"-4").val()		== 0 &&
		$("#txtTankaUpNum_"+xKbn+"-4").val()		== "" &&
		$("#selTankaUpKbn_"+xKbn+"-4").val()		== 1 &&	
		
		$("#txtTankaOverUpNum_"+xKbn).val()			== "25" &&
		$("#selTankaOverUpKbn_"+xKbn).val()			== 1
		
		){
		return true;
	}
	if (afChkClear(xKbn) == false){return true;}
	
	$("#selTankaTime_Hour_"+xKbn+"-1").val('05');
	$("#selTankaTime_Minute_"+xKbn+"-1").val('00');
//	$("#hidTankaTime_Time_"+xKbn+"-1").val('05:00');
	$("#selTankaNight_"+xKbn+"-1").val(0);
	$("#txtTankaUpNum_"+xKbn+"-1").val('');
	$("#selTankaUpKbn_"+xKbn+"-1").val(1);

	$("#selTankaTime_Hour_"+xKbn+"-2").val('22');
	$("#selTankaTime_Minute_"+xKbn+"-2").val('00');
//	$("#hidTankaTime_Time_"+xKbn+"-2").val('22:00');
	$("#selTankaNight_"+xKbn+"-2").val(1);
	$("#txtTankaUpNum_"+xKbn+"-2").val('25');
	$("#selTankaUpKbn_"+xKbn+"-2").val(1);
	
	for (xIdx=3; xIdx<=4; xIdx++){
		$("#selTankaTime_Hour_"+xKbn+"-"+xIdx).val('NOSELECT');
		$("#selTankaTime_Minute_"+xKbn+"-"+xIdx).val('NOSELECT');
//		$("#hidTankaTime_Time_"+xKbn+"-"+xIdx).val('');
		$("#selTankaNight_"+xKbn+"-"+xIdx).val(0);
		$("#txtTankaUpNum_"+xKbn+"-"+xIdx).val('');
		$("#selTankaUpKbn_"+xKbn+"-"+xIdx).val(1);
	}

	$("#txtTankaOverUpNum_"+xKbn).val('25');
	$("#selTankaOverUpKbn_"+xKbn).val(1);
	
	//--- 時間帯変更処理
	asjOnChangeTankaTimeZone(xKbn);
	return true;
}

/**
 *機能概要：複写
 */
function afCpyTime(xKbn)
{
var xIdx;
var change_flg = false;
	
	for (xIdx=1; xIdx<=4; xIdx++){
		
		if ($("#selTankaTime_Hour_"+xKbn+"-"+xIdx).val()	!= $("#selTankaTime_Hour_0-"+xIdx).val() ||
			$("#selTankaTime_Minute_"+xKbn+"-"+xIdx).val()	!= $("#selTankaTime_Minute_0-"+xIdx).val() ||
			$("#hidTankaTime_Time_"+xKbn+"-"+xIdx).val()	!= $("#hidTankaTime_Time_0-"+xIdx).val() ||
			$("#selTankaNight_"+xKbn+"-"+xIdx).val()		!= $("#selTankaNight_0-"+xIdx).val() ||
			$("#txtTankaUpNum_"+xKbn+"-"+xIdx).val()		!= $("#txtTankaUpNum_0-"+xIdx).val() ||
			$("#selTankaUpKbn_"+xKbn+"-"+xIdx).val()		!= $("#selTankaUpKbn_0-"+xIdx).val()
			){
			change_flg = true;
			break;
		}
	}
	
	if ($("#txtTankaOverUpNum_"+xKbn).val() != $("#txtTankaOverUpNum_0").val() ||
		$("#selTankaOverUpKbn_"+xKbn).val() != $("#selTankaOverUpKbn_0").val()
		){
		change_flg = true;
	}
	
	if (change_flg == true){
		//画面クリア確認
		if (afChkClear(xKbn) == false){return true;}
	}
	
	for (xIdx=1; xIdx<=4; xIdx++){
		$("#selTankaTime_Hour_"+xKbn+"-"+xIdx).val($("#selTankaTime_Hour_0-"+xIdx).val());
		$("#selTankaTime_Minute_"+xKbn+"-"+xIdx).val($("#selTankaTime_Minute_0-"+xIdx).val());
//		$("#hidTankaTime_Time_"+xKbn+"-"+xIdx).val($("#hidTankaTime_Time_0-"+xIdx).val());
		$("#selTankaNight_"+xKbn+"-"+xIdx).val($("#selTankaNight_0-"+xIdx).val());
		$("#txtTankaUpNum_"+xKbn+"-"+xIdx).val($("#txtTankaUpNum_0-"+xIdx).val());
		$("#selTankaUpKbn_"+xKbn+"-"+xIdx).val($("#selTankaUpKbn_0-"+xIdx).val());	
	}
	
	$("#txtTankaOverUpNum_"+xKbn).val($("#txtTankaOverUpNum_0").val());
	$("#selTankaOverUpKbn_"+xKbn).val($("#selTankaOverUpKbn_0").val());

	//--- 時間帯変更処理
	asjOnChangeTankaTimeZone(xKbn);

	return true;
}

/**
 *機能概要：クリア
 */
function afClear(xKbn)
{
var xIdx;
	
	//--- 時間帯、深夜設定、UP設定
	for (xIdx=1; xIdx<=4; xIdx++){
		$("#selTankaTime_Hour_"+xKbn+"-"+xIdx).val('NOSELECT');
		$("#selTankaTime_Minute_"+xKbn+"-"+xIdx).val('NOSELECT');
		$("#selTankaNight_"+xKbn+"-"+xIdx).val(0);
		$("#txtTankaUpNum_"+xKbn+"-"+xIdx).val('');
		$("#selTankaUpKbn_"+xKbn+"-"+xIdx).val(1);
	}

	//--- 残業設定
	$("#txtTankaOverUpNum_"+xKbn).val('');
	$("#selTankaOverUpKbn_"+xKbn).val(1);
	
	//--- 基本単価UP設定（基本設定以外）
	if (xKbn > 0) {
		$("#txtTankaBaseUpNum_"+xKbn).val('');
		$("#selTankaBaseUpKbn_"+xKbn).val(1);
		$("input:checkbox[name=chkTankaSpecialUpKbn_"+xKbn+"]").attr('checked', false);
	}
	
	//--- 期間（SP1～SP3）
	if (xKbn > 2) {
		$("#selDateFrom_Month_"+xKbn).val('NOSELECT');
		$("#selDateFrom_Day_"+xKbn).val('NOSELECT');
		$("#selDateTo_Month_"+xKbn).val('NOSELECT');
		$("#selDateTo_Day_"+xKbn).val('NOSELECT');
	
	}
	
	//--- 時間帯変更処理
	asjOnChangeTankaTimeZone(xKbn);

	return true;
}

/**
 *機能概要：値変更処理時の確認
 */
function afChkClear(xKbn)
{
var xIdx;
var change_flg = false;
	
	//--- 単価１～４
	for (xIdx=1; xIdx<=4; xIdx++){
		//項目に値が設定されている場合
		if ($("#selTankaTime_Hour_"+xKbn+"-"+xIdx).val()	!= "NOSELECT" ||
			$("#selTankaTime_Minute_"+xKbn+"-"+xIdx).val()	!= "NOSELECT" ||
			$("#selTankaNight_"+xKbn+"-"+xIdx).val()		!= 0 ||
			$("#txtTankaUpNum_"+xKbn+"-"+xIdx).val()		!= "" ||
			$("#selTankaUpKbn_"+xKbn+"-"+xIdx).val()		!= 1
			){
			change_flg = true;
			break;
		}
	}
	
	//--- 残業
	if ($("#txtTankaOverUpNum_"+xKbn).val() != "" ||
		$("#selTankaOverUpKbn_"+xKbn).val() != 1
		){
		change_flg = true;
	}

	if (change_flg == true){
	    if (confirm(MSG_COMF010)) {
			return true;
		}else{
			return false;
		}		
	}else{
		return true;
	}
}

//------ ○入力チェック関連

/**
 *機能概要：単価時間適用日付の入力チェック
 */
function asjCheckBeginDate() {
var xYear;
var xMonth;
var xDay;
	xYear = frmMain.txtBegin_Year;
	xMonth = frmMain.selBegin_Month;
	xDay = frmMain.selBegin_Day;
	if (xYear.value != "" || xMonth.value != "NOSELECT" || xDay.value != "NOSELECT") {
		// 日付妥当性チェック
		if (!csFuncChkDate(xYear, xMonth, xDay)) {
			xYear.focus();
			return false;
		}
		// 過去チェック
		if ((new Date(xYear.value, xMonth.value - 1, xDay.value)).getTime() / (24 * 3600 * 1000) >= (new Date()).getTime() / (24 * 3600 * 1000)) {
			alert("単価時間適用日付には過去日付を指定してください。");
			xYear.focus();
			return false;
		}
	}
	return true;
}

/**
 *機能概要：単価1～4開始時間の入力チェック
 *
 * @param xTekiyoKbn 適用区分
 */
function asjCheckTankaTime(xTekiyoKbn) {
var xRow;
var xHour;
var xMinute;
var xTime;
var xTimeList = new Array;
	//ペアチェック
	for (xRow = 1; xRow <= 4; xRow++) {
		xHour = document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-" + xRow);
		xMinute = document.getElementById("selTankaTime_Minute_" + xTekiyoKbn + "-" + xRow);
		if ((xHour.value != "NOSELECT" && xMinute.value == "NOSELECT") ||
			(xHour.value == "NOSELECT" && xMinute.value != "NOSELECT")){
			alert("単価時刻"+xRow+"の設定が誤っています");
			if (xHour.value == "NOSELECT") {
				xHour.focus();
			} else {
				xMinute.focus();
			}
			return false;
		}
	}
	//入力順序チェック
	for (xRow = 1; xRow <= 3; xRow++) {
		xHour = document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-" + xRow);
		xTime = document.getElementById("hidTankaTime_Time_" + xTekiyoKbn + "-" + xRow);
		if (xTime.value == "") {
			if (document.getElementById("hidTankaTime_Time_" + xTekiyoKbn + "-" + (xRow+1)).value != "") {
				alert("単価時刻は1から順に入力してください");
				xHour.focus();
				return false;
			}
		}
	}
	//範囲チェック
	xTime = document.getElementById("hidTankaTime_Time_" + xTekiyoKbn + "-" + 1);
	if (xTime.value != "") {
		xTimeList[1] = xTime.value;
		for (xRow = 2; xRow <= 4; xRow++) {
			xHour = document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-" + xRow);
			xMinute = document.getElementById("selTankaTime_Minute_" + xTekiyoKbn + "-" + xRow);
			xTime = document.getElementById("hidTankaTime_Time_" + xTekiyoKbn + "-" + xRow);
			if (xTime.value != "") {
				if (xTimeList[1] > xTime.value) {
					xTimeList[xRow] = ((Number(xHour.value) + 24) + ":" + xMinute.value);
				} else {
					xTimeList[xRow] = xTime.value;
				}
				if (xTimeList[xRow-1] >= xTimeList[xRow]) {
					alert("単価時刻の設定が誤っています");
					xHour.focus();
					return false;
				}
			}
		}
	}
	return true;
}

/**
 *機能概要：深夜時間帯設定の入力チェック
 *
 * @param xTekiyoKbn 適用区分
 */
function asjCheckNightKbn(xTekiyoKbn) {
var xRow;
var xHour;
var xNightCheck;
	xNightCheck = new Array(0, 0, 0, 0);
	for (xRow = 1; xRow <= 4; xRow++) {
		xHour = document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-" + xRow);
		if (xHour.value != "NOSELECT") {
			if (document.getElementById("selTankaNight_" + xTekiyoKbn + "-" + xRow).value == "0") {
				if (xNightCheck[0] == 0 || xRow == xNightCheck[0] + 1) {
					xNightCheck[0] = xRow;
				} else {
					if (xNightCheck[1] == 0 || xRow == xNightCheck[1] + 1) {
						xNightCheck[1] = xRow;
					}
				}
			} else {
				if (xNightCheck[2] == 0 || xRow == xNightCheck[2] + 1) {
					xNightCheck[2] = xRow;
				} else {
					if (xNightCheck[3] == 0 || xRow == xNightCheck[3] + 1) {
						xNightCheck[3] = xRow;
					}
				}
			}
		}
	}
	if (xNightCheck[0] > 0 && xNightCheck[1] > 0 && xNightCheck[2] > 0 && xNightCheck[3] > 0) {
		// □:通常、■:深夜として、”□■□■”や”■□■□”のように深夜が飛び飛びになるとＮＧ
		alert("深夜区分の設定が誤っています");
		document.getElementById("selTankaNight_" + xTekiyoKbn + "-1").focus();
		return false;
	}
	for (xRow = 1; xRow <= 4; xRow++) {
		if (document.getElementById("selTankaNight_" + xTekiyoKbn + "-" + xRow).value == "1") {
			//深夜区分が1(深夜)なら単価時刻1～4は必須
			if (document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-" + xRow).value == "NOSELECT") {
				alert("単価時刻"+xRow+"を入力してください");
				document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-" + xRow).focus();
				return false;
			}
		}
	}
	return true;
}

/**
 *機能概要：単価1～4UP設定の入力チェック
 *
 * @param xTekiyoKbn 適用区分
 *
 * 更新履歴		: Rev 15.6.8   応援交通費対応(UP率3桁制限追加) by 田中
 *
 */
function asjCheckTankaUpNum(xTekiyoKbn) {
var xRow;
var xUpNum;
	for (xRow = 1; xRow <= 4; xRow++) {
		xUpNum = document.getElementById("txtTankaUpNum_" + xTekiyoKbn + "-" + xRow);
		if (xUpNum.value != "") {
			//数値チェック(金額)
		    if ($("#selTankaUpKbn_" + xTekiyoKbn + "-" + +xRow).val() == 0) {
		        if (!csFuncIsNumeric2(xUpNum, 6, 0)) {
		            return false;
		        }
		    }
		    //数値チェック(UP率)
		    if ($("#selTankaUpKbn_" + xTekiyoKbn + "-" + +xRow).val() == 1) {
		        if (!csFuncIsNumeric2(xUpNum, 3, 0)) {
		            return false;
		        }
		    }
		    //マイナスチェック
			if (xUpNum.value < 0) {
				alert("単価" + xRow + "UP設定が誤っています");
				xUpNum.focus();
				return false;
			}
			//単価1～4UP設定が入力済みなら単価時刻1～4は必須
			if (document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-" + xRow).value == "NOSELECT") {
				alert("単価時刻"+xRow+"を入力してください");
				document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-" + xRow).focus();
				return false;
			}
		}
	}
	return true;
}

/**
 *機能概要：残業UP設定の入力チェック
 *
 * @param xTekiyoKbn 適用区分
 *
 * 更新履歴		: Rev 15.6.8   応援交通費対応(UP率3桁制限追加) by 田中
 *
 */
function asjCheckTankaOverUpNum(xTekiyoKbn) {
var xUpNum;
	xUpNum = document.getElementById("txtTankaOverUpNum_" + xTekiyoKbn);
	if (xUpNum.value != "") {
	    //数値チェック(金額)
	    if ($("#selTankaOverUpKbn_" + xTekiyoKbn).val() == 0) {
	        if (!csFuncIsNumeric2(xUpNum, 6, 0)) {
	            return false;
	        }
	    }
	    //数値チェック(UP率)
	    if ($("#selTankaOverUpKbn_" + xTekiyoKbn).val() == 1) {
	        if (!csFuncIsNumeric2(xUpNum, 3, 0)) {
	            return false;
	        }
	    }
	    //マイナスチェック
		if (xUpNum.value < 0) {
			alert("残業単価設定が誤っています");
			xUpNum.focus();
			return false;
		}
		//残業UP設定が入力済みなら単価時刻1は必須
		if (document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-1").value == "NOSELECT") {
			alert("単価時刻1を入力してください");
			document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-1").focus();
			return false;
		}
	}
	return true;
}

/**
 *機能概要：基本単価UP設定の入力チェック
 *
 * @param xTekiyoKbn 適用区分
 *
 * 更新履歴		: Rev 15.6.8   応援交通費対応(UP率3桁制限追加) by 田中
 *
 */
function asjCheckTankaBaseUpNum(xTekiyoKbn) {
var xUpNum;

    //○基本単価UP設定
	if (xTekiyoKbn != 0) {
		xUpNum = document.getElementById("txtTankaBaseUpNum_" + xTekiyoKbn);
		if (xUpNum.value != "") {
		    //数値チェック(金額)
		    if ($("#selTankaBaseUpKbn_" + xTekiyoKbn).val() == 0) {
		        if (!csFuncIsNumeric2(xUpNum, 6, 0)) {
		            return false;
		        }
			}
		    //数値チェック(UP率)
		    if ($("#selTankaBaseUpKbn_" + xTekiyoKbn).val() == 1) {
		        if (!csFuncIsNumeric2(xUpNum, 3, 0)) {
		            return false;
		        }
		    }
		    //マイナスチェック
			if (xUpNum.value < 0) {
				alert("残業単価設定が誤っています");
				xUpNum.focus();
				return false;
			}
			
			//基本単価UP設定が入力済みなら単価時刻1は必須
			if (document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-1").value == "NOSELECT") {
				alert("単価時刻1を入力してください");
				document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-1").focus();
				return false;
			}
		}
	}
	return true;
}

/**
 *機能概要：期間の入力チェック
 *
 * @param xTekiyoKbn 適用区分
 */
function asjCheckDateFromTo(xTekiyoKbn) {
var xHour1;
var xYear;
var xMonthF;
var xDayF;
var xMonthT;
var xDayT;
	xHour1 = document.getElementById("selTankaTime_Hour_" + xTekiyoKbn + "-1");
	if (xTekiyoKbn == 3 || xTekiyoKbn == 4 || xTekiyoKbn == 5) {
		xYear = frmMain.hidDummy_Year;
		xMonthF = document.getElementById("selDateFrom_Month_" + xTekiyoKbn);
		xDayF = document.getElementById("selDateFrom_Day_" + xTekiyoKbn);
		xMonthT = document.getElementById("selDateTo_Month_" + xTekiyoKbn);
		xDayT = document.getElementById("selDateTo_Day_" + xTekiyoKbn);
		if (xHour1.value != "NOSELECT") {
			//必須チェック
			if (xMonthF.value == "NOSELECT") {
				alert("期間を入力してください");
				xMonthF.focus();
				return false;
			}
		}
		if (xMonthF.value != "NOSELECT"
		||  xDayF.value != "NOSELECT"
		||  xMonthT.value != "NOSELECT"
		||  xDayT.value != "NOSELECT" ) {
			//入力順序チェック
			if (xTekiyoKbn == 4 || xTekiyoKbn == 5) {
				if (document.getElementById("selDateFrom_Month_" + 3).value == "NOSELECT") {
					alert("ＳＰ単価は１から順に設定してください");
					document.getElementById("selDateFrom_Month_" + 3).focus();
					return false;
				}
			}
			if (xTekiyoKbn == 5) {
				if (document.getElementById("selDateFrom_Month_" + 4).value == "NOSELECT") {
					alert("ＳＰ単価は１から順に設定してください");
					document.getElementById("selDateFrom_Month_" + 4).focus();
					return false;
				}
			}
			
			//１か所入力があれば全部入力必要
			if (xMonthF.value == "NOSELECT") {
				alert("日付の設定が誤っています");
				xMonthF.focus();
				return false;
			}
			if (xDayF.value == "NOSELECT") {
				alert("日付の設定が誤っています");
				xDayF.focus();
				return false;
			}
			if (xMonthT.value == "NOSELECT") {
				alert("日付の設定が誤っています");
				xMonthT.focus();
				return false;
			}
			if (xDayT.value == "NOSELECT") {
				alert("日付の設定が誤っています");
				xDayT.focus();
				return false;
			}
			
			//日付妥当性チェック
			if (!csFuncChkDate(xYear, xMonthF, xDayF)) {
				xMonthF.focus();
				return false;
			}
			if (!csFuncChkDate(xYear, xMonthT, xDayT)) {
				xMonthT.focus();
				return false;
			}
		 	
			//期間入力がある時単価時刻必須
			if (xHour1.value == "NOSELECT") {
				alert("単価時刻を入力してください");
				xHour1.focus();
				return false;
			}
		}
	}
	
	return true;
}

/**
 *機能概要：期間の重複チェック
 */
function asjCheckDateFromToDuplecate() {
var xTekiyoKbn;
var xMonthF;
var xDayF;
var xMonthT;
var xDayT;
var xNenmatagiCnt=0;
var xNenmatagiIdx=0;
var xMaxIdx=3;
var xMinIdx=3;
var xSetCnt=0;
var xDateFr = new Array(4);
var xDateTo = new Array(4);
	if (document.getElementById("selDateFrom_Month_" + 4).value == "NOSELECT" && document.getElementById("selDateFrom_Day_" + 4).value == "NOSELECT" 
		&& document.getElementById("selDateFrom_Month_" + 5).value == "NOSELECT" && document.getElementById("selDateFrom_Day_" + 5).value == "NOSELECT") {
		return true;
	}
	for (xTekiyoKbn = 3; xTekiyoKbn <= 5; xTekiyoKbn++) {
		xMonthF = document.getElementById("selDateFrom_Month_" + xTekiyoKbn);
		xDayF = document.getElementById("selDateFrom_Day_" + xTekiyoKbn);
		xMonthT = document.getElementById("selDateTo_Month_" + xTekiyoKbn);
		xDayT = document.getElementById("selDateTo_Day_" + xTekiyoKbn);
		if (xMonthF.value != "NOSELECT") {
			if (xMonthF.value + xDayF.value > xMonthT.value + xDayT.value) {
				xNenmatagiCnt += 1;
				xNenmatagiIdx = xTekiyoKbn;
			} else {
				if (document.getElementById("selDateFrom_Month_" + xMinIdx).value + document.getElementById("selDateFrom_Day_" + xMinIdx).value > xMonthF.value + xDayF.value) {
					xMinIdx = xTekiyoKbn;
				}
				if (document.getElementById("selDateFrom_Month_" + xMaxIdx).value + document.getElementById("selDateFrom_Day_" + xMaxIdx).value < xMonthF.value + xDayF.value) {
					xMaxIdx = xTekiyoKbn;
				}
			}
			xSetCnt += 1;
		}	
	}
	if (xNenmatagiCnt >= 2){
		alert("ＳＰ単価の期間が重複しています");
		document.getElementById("selDateFrom_Month_" + 3).focus();
		return false;
	}
	//年月ソート
	if (xNenmatagiCnt == 1){
		xDateFr[4]=document.getElementById("selDateFrom_Month_" + xNenmatagiIdx).value + document.getElementById("selDateFrom_Day_" + xNenmatagiIdx).value;
		xDateTo[4]=document.getElementById("selDateTo_Month_" + xNenmatagiIdx).value + document.getElementById("selDateTo_Day_" + xNenmatagiIdx).value;
		xDateFr[5]=document.getElementById("selDateFrom_Month_" + xMinIdx).value + document.getElementById("selDateFrom_Day_" + xMinIdx).value;
		xDateTo[5]=document.getElementById("selDateTo_Month_" + xMinIdx).value + document.getElementById("selDateTo_Day_" + xMinIdx).value;
		if (xSetCnt == 3){
			xDateFr[6]=document.getElementById("selDateFrom_Month_" + xMaxIdx).value + document.getElementById("selDateFrom_Day_" + xMaxIdx).value;
			xDateTo[6]=document.getElementById("selDateTo_Month_" + xMaxIdx).value + document.getElementById("selDateTo_Day_" + xMaxIdx).value;
		}
	} else {
		xDateFr[4]=document.getElementById("selDateFrom_Month_" + xMinIdx).value + document.getElementById("selDateFrom_Day_" + xMinIdx).value;
		xDateTo[4]=document.getElementById("selDateTo_Month_" + xMinIdx).value + document.getElementById("selDateTo_Day_" + xMinIdx).value;
		if (xSetCnt == 2) {
			xDateFr[5]=document.getElementById("selDateFrom_Month_" + xMaxIdx).value + document.getElementById("selDateFrom_Day_" + xMaxIdx).value;
			xDateTo[5]=document.getElementById("selDateTo_Month_" + xMaxIdx).value + document.getElementById("selDateTo_Day_" + xMaxIdx).value;
		} else {
			xDateFr[6]=document.getElementById("selDateFrom_Month_" + xMaxIdx).value + document.getElementById("selDateFrom_Day_" + xMaxIdx).value;
			xDateTo[6]=document.getElementById("selDateTo_Month_" + xMaxIdx).value + document.getElementById("selDateTo_Day_" + xMaxIdx).value;
			if (xMinIdx != 3 && xMaxIdx != 3) {
				xDateFr[5]=document.getElementById("selDateFrom_Month_" + 3).value + document.getElementById("selDateFrom_Day_" + 3).value;
				xDateTo[5]=document.getElementById("selDateTo_Month_" + 3).value + document.getElementById("selDateTo_Day_" + 3).value;
			}
			if (xMinIdx != 4 && xMaxIdx != 4) {
				xDateFr[5]=document.getElementById("selDateFrom_Month_" + 4).value + document.getElementById("selDateFrom_Day_" + 4).value;
				xDateTo[5]=document.getElementById("selDateTo_Month_" + 4).value + document.getElementById("selDateTo_Day_" + 4).value;
			}
			if (xMinIdx != 5 && xMaxIdx != 5) {
				xDateFr[5]=document.getElementById("selDateFrom_Month_" + 5).value + document.getElementById("selDateFrom_Day_" + 5).value;
				xDateTo[5]=document.getElementById("selDateTo_Month_" + 5).value + document.getElementById("selDateTo_Day_" + 5).value;
			}
		}
	}
	//重複チェック
	if (xNenmatagiCnt == 0){
		if (xDateFr[6]==null){
			if (xDateTo[4] < xDateFr[5]){
				return true;
			}
		} else {
			if (xDateTo[4] < xDateFr[5] && xDateTo[5] < xDateFr[6]){
				return true;
			}
		}
	} else {
		if (xDateFr[6]==null){
			if (xDateTo[4] < xDateFr[5] && xDateTo[5] < xDateFr[4]){
				return true;
			}
		} else {
			if (xDateTo[4] < xDateFr[5] && xDateTo[5] < xDateFr[6] && xDateTo[6] < xDateFr[4]){
				return true;
			}
		}
	}
	
	alert("ＳＰ単価の期間が重複しています");
	document.getElementById("selDateFrom_Month_" + 3).focus();
	
	return false;
}

//------ ○店舗検索画面

/**
 *機能概要：店舗検索画面の選択処理
 *
 * @param xKigyoCd 企業CD
 * @param xGroupCd GPCD(業態CD、または0)
 * @param xTenpoCd 店舗CD
 * @param xName 名称
 */
function asjChoiceTenpo(xKigyoCd, xGroupCd, xTenpoCd, xName) {
	$("#hidTenpoCd").val(xTenpoCd);
	$("#hidName").val(xName);
	$("#hidKeyCd").val(xGroupCd);
	frmMain.submit();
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