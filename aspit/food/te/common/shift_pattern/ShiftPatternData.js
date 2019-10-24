/*************************************************************************
 *	ファイル名		: ShiftPatternData.js
 *	機能概要		: シフトパターンマスタリスト作成共通部のJavaScript関数定義
 *	引数			: 
 *  備考            : hiddenで受け渡すパラメータについて、以下の通り
 *                  : ・(ID名)_RyakushoNameFlag : 略称フラグ(0:名称を表示 1:略称を表示)
 *	更新履歴		: Rev 14.10.27  新規作成 No.14_003 勤怠シフト３次 by tamura
 ************************************************************************/
function asCreateOptions_ShiftType(vId, vParam) {
	//略称フラグ
	var xRyakushoFlag;
	if ($("#" + vId + "_RyakushoNameFlag").val()) {
		xRyakushoFlag = true;
	}else{
		xRyakushoFlag = false;
	}
	asCreateOptions_ShiftType(vId, vParam, xRyakushoFlag)
}
/*************************************************************************
 *	ファイル名		: ShiftPatternData.js
 *	機能概要		: シフトパターンマスタリスト作成共通部のJavaScript関数定義
 *	引数			: vId ID名
 *					: vParam シフトパターンリストデータ(JSON)
 *					: vRyakushoNameFlag 略称フラグ(0:名称を表示 1:略称を表示)
 *  備考            : hiddenで受け渡すパラメータについて、以下の通り
 *                  : ・(ID名)_InitValue        : 初期選択値
 *                  : ・(ID名)_InitFlag         : 初期フラグ(初期値判断用。必須。初期値は、"true" 文字列)
 *                  : ・(ID名)_FlagNoSelect     : 自由設定表示フラグ(0:表示しない 1:表示する)
 *                  : ・(ID名)_EnableNoConfig   : 設定なし有効化フラグ(0:「設定なし」を表示しない 1:「設定なし」を表示する)
 *	更新履歴		: Rev 14.10.27  新規作成 No.14_003 勤怠シフト３次 by tamura
 ************************************************************************/
function asCreateOptions_ShiftType(vId, vParam,vRyakushoNameFlag) {
	//初期値・選択値を設定
    var xSelectValue;
	if ($("#" + vId + "_InitFlag").val() == "true") {
		//初期値
		xSelectValue = $("#" + vId + "_InitValue").val();
	}else{
		//選択値
		xSelectValue = $("#" + vId).val();
	}
	
    var $xSelect = $("#" + vId);
    //初期化
    $xSelect.empty();
    //設定なし
    if ($("#" + vId + "_EnableNoConfig").val()) {
        if(!vRyakushoNameFlag){
        	var $xOption = $("<option>", {"value": -1, "text": "設定なし"});
        }else{
        	var $xOption = $("<option>", {"value": -1, "text": "　"});
        }
        $xSelect.append($xOption);
    }
    //自由設定
    if ($("#" + vId + "_FlagNoSelect").val()) {
        if(!vRyakushoNameFlag){
        	var $xOption = $("<option>", {"value": 0, "text": "自由設定"});
        }else{
        	var $xOption = $("<option>", {"value": 0, "text": "自"});
        }
        $xSelect.append($xOption);
    }
    //取得パラメータセット
    for (var xRow = 0; xRow < vParam.xResultCount; xRow++) {
        var xShiftPatternData = vParam.shiftPatternData[xRow];
        if(!vRyakushoNameFlag){
        	var $xOption = $("<option>", {"value": xShiftPatternData.shiftPatternCode, "text": xShiftPatternData.shiftPatternMeisho});
        }else{
        	var $xOption = $("<option>", {"value": xShiftPatternData.shiftPatternCode, "text": xShiftPatternData.shiftPatternRyakusho});
        }
        if (xShiftPatternData.shiftPatternCode == xSelectValue) {
            $xOption.prop("selected", "selected");
        }
        $xSelect.append($xOption);
    }
    //設定値が存在しない場合は、自由設定とする
    if($xSelect.val() != xSelectValue){
    	$xSelect.val(0);
    }
    //初期フラグをfalseにする
    $("#" + vId + "_InitFlag").val("false");
}