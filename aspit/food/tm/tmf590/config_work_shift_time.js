/*************************************************************************
 *	ファイル名		: config_work_shift_time.js
 *	版数			: 001
 *	機能概要		: 勤怠シフト時間帯設定のJavaScript関数定義
 *	備考			: 
 *	更新履歴		: Rev 14.10.17 新規作成 by 藤本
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
	
	// リセットボタン押下時処理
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
	asjOnChangeWorkShiftTime();
}


//------ ○コマンド

/**
 *機能概要：更新処理呼び出し
 */
function asjUpdate() {
var xTekiyoKbn;
var xIdx;

	//○時間帯開始時間（ペアチェック、入力順序チェック、範囲チェック）
	if (!asjCheckInput()) {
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
 *機能概要：勤怠時間帯変更処理
 */
function asjOnChangeWorkShiftTime() {
var xHour;
var xMinute;
var xTimeList = new Array();
var xTime
var xRow;
var xIdx;
var xIdx2;
	for (xIdx = 0; xIdx < 10; xIdx++) {
		xHour = document.getElementById("selStartTime_Hour_" + xIdx);
		xMinute = document.getElementById("selStartTime_Minutes_" + xIdx);
		if (xHour.value == "" || xMinute.value == "") {
			document.getElementById("hidStartTime_Hour_Minutes_" + xIdx).value = "";
		} else {
			xTimeList.push(xHour.value + "：" + xMinute.value);
			document.getElementById("hidStartTime_Hour_Minutes_" + xIdx).value = xHour.value + ":" + xMinute.value;
		}
		document.getElementById("lblEndTime_Hour_Minutes_" + xIdx).innerHTML = "";
		document.getElementById("hidEndTime_Hour_Minutes_" + xIdx).value = "";
	}
	
	if (xTimeList.length >= 1) {
		// 配列の先頭の要素を末尾へ
		xTimeList.push(xTimeList.shift());
		for (xIdx = 0; xIdx < 10; xIdx++) {
			xHour = document.getElementById("selStartTime_Hour_" + xIdx);
			xMinute = document.getElementById("selStartTime_Minutes_" + xIdx);
			if (xHour.value != "" && xMinute.value != "") {
				// 先頭から順に返す
				xTime = xTimeList.shift();
				document.getElementById("lblEndTime_Hour_Minutes_" + xIdx).innerHTML = "～　" + xTime;
				$("#hidEndTime_Hour_Minutes_" + xIdx).val(xTime.replace("：",":"));
			}
		}
	}
}


//------ ○入力チェック関連


/**
 *機能概要：入力チェック
 *
 */
function asjCheckInput() {
var xIdx;
var xHour;
var xMinute;
var xTime;
var xTimeList = new Array;

	for (xIdx=0;xIdx<10;xIdx++) {

		//時間帯名称
			//::Sqlチェック(時間帯名称)
		if(!csFuncChkSQL(document.getElementById("txtTimeZoneName_" + xIdx))){
			return false;
		}
			//::Byteチェック(時間帯名称)
		if (!csFuncChkLength(document.getElementById("txtTimeZoneName_" + xIdx), 50)) {
			return false;
		}
		
		//時間帯略称
			//::Sqlチェック(時間帯略称)
		if(!csFuncChkSQL(document.getElementById("txtTimeZoneName_Ryaku_" + xIdx))){
			return false;
		}
			//::Byteチェック(時間帯略称)
		if (!csFuncChkLength(document.getElementById("txtTimeZoneName_Ryaku_" + xIdx), 4)) {
			return false;
		}


		//開始時間
			//::ペアチェック
		xHour = document.getElementById("selStartTime_Hour_" + xIdx);
		xMinute = document.getElementById("selStartTime_Minutes_" + xIdx);
		if ((xHour.value != "" && xMinute.value == "") ||
			(xHour.value == "" && xMinute.value != "")){
			alert("開始時刻"+(xIdx+1)+"の設定が誤っています");
			if (xHour.value == "") {
				xHour.focus();
			} else {
				xMinute.focus();
			}
			return false;
		}
			//::入力順序チェック
		if( xIdx < 9 ){
			xHour = document.getElementById("selStartTime_Hour_" + xIdx);
			xTime = document.getElementById("hidStartTime_Hour_Minutes_" + xIdx);
			if (xTime.value == "") {
				if (document.getElementById("hidStartTime_Hour_Minutes_" + (xIdx+1)).value != "") {
					alert("開始時刻は1から順に入力してください");
					xHour.focus();
					return false;
				}
			}
		}
		
			//::必須チェック
				//時間帯名称or時間帯略称or開始時間(時)or開始時間(分) どれかが入力されているなら全項目入力必須
		if ( document.getElementById("txtTimeZoneName_" + xIdx).value != "" || 
				document.getElementById("txtTimeZoneName_Ryaku_" + xIdx).value != "" || 
					document.getElementById("selStartTime_Hour_" + xIdx).value != "" ||
						document.getElementById("selStartTime_Minutes_" + xIdx).value != "") {
			if( !csFuncIsBlank(document.getElementById("txtTimeZoneName_" + xIdx),"時間帯名称")){
				document.getElementById("txtTimeZoneName_" + xIdx).focus();
				return false;
			} else if( !csFuncIsBlank(document.getElementById("txtTimeZoneName_Ryaku_" + xIdx),"時間帯略称")){
				document.getElementById("txtTimeZoneName_Ryaku_" + xIdx).focus();
				return false;
			} else if( !csFuncIsBlank(document.getElementById("selStartTime_Hour_" + xIdx),"開始時間")){
				document.getElementById("selStartTime_Hour_" + xIdx).focus();
				return false;
			} else if(!csFuncIsBlank(document.getElementById("selStartTime_Minutes_" + xIdx),"開始時間")){
				document.getElementById("selStartTime_Minutes_" + xIdx).focus();
				return false;
			}
		}
	}
	
	//１件以上入力されていることが必須
	if( document.getElementById("txtTimeZoneName_0").value == "" ){
		alert("出力順１の明細を入力してください");
		document.getElementById("txtTimeZoneName_0").focus();
		return false;
	}
	
		//::範囲チェック
	if( !asjCheckHanni() ){
		return false;
	}
	
	return true;
}


/**
 *機能概要：時間の範囲が正しいかどうかをチェック
 */
function asjCheckHanni() {
var xRow;
var xTimeList = new Array;
	//範囲チェック
	xTime = document.getElementById("hidStartTime_Hour_Minutes_0");
	if (xTime.value != "") {
		xTimeList[1] = xTime.value;
		for (xRow = 1; xRow <= 9; xRow++) {
			xHour   = document.getElementById("selStartTime_Hour_" + xRow);
			xMinute = document.getElementById("selStartTime_Minutes_" + xRow);
			xTime   = document.getElementById("hidStartTime_Hour_Minutes_" + xRow);
			if (xTime.value != "") {
				if (xTimeList[1] > xTime.value) {
					xTimeList[xRow+1] = ((Number(xHour.value) + 24) + ":" + xMinute.value);
				} else {
					xTimeList[xRow+1] = xTime.value;
				}
				if (xTimeList[xRow] >= xTimeList[xRow+1]) {
					alert("開始時刻の設定が誤っています");
					xHour.focus();
					return false;
				}
			}
		}
	}
	return true;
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