<!-- shiftSet_js.asp -->
<%
'************************************************************************
'*	ファイル名　: shiftSet_js.asp
'*  機能概要　　: シフト時間設定画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 11.12.13 新規作成 by 神田
'*  　　　　　　: Rev 12.9.14  新勤怠4次フェーズ対応 by 神田
'*  更新履歴    : Rev 14.10.22 勤怠シフト改善3次 シフトパターン追加対応 by tamura
'************************************************************************
%>

<%
Sub asJavaScript_shiftSet()
'************************************************************************
'*  関数名　　: Sub asJavaScript_shiftSet()
'*  機能概要　: シフト時間設定画面のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.13 新規作成 by 神田
'*  更新履歴  : Rev 14.10.22 シフトパターン等画面制御追加 by tamura
'************************************************************************
%>
<script Language="JavaScript">
<!--

//読込処理
$(function () {
    // ポップアップ閉じるオブジェクト押下時処理
    $(".PopupCloser").click(function(){
        cfClosePopup();
    })
    //シフトパターンリスト作成
	asCreateOptions_ShiftType("selShiftPattern_JikanSettei",apShiftPatternData);
    //シフトパターン活性制御
	asToggleShiftPattern($("select[name=selKinmuKubun]").val().indexOf('O',0) > -1);
	//シフトパターン変更確認フラグ(開始終了時間変更フラグ)を設定する
	$("#hidChangeStartEndTime_ShiftJikanSettei").val($("#hidPatternChangeConfirmFlg" + $("#hidMainSelSentakuRow_ShiftJikanSettei").val()).val());
	
	//ﾘｾｯﾄ処理
	$('#imgSubClear').click(function (){
		document.frmShiftSet.reset();
		//シフトパターン変更確認フラグ(開始終了時間変更フラグ)を設定する
		$("#hidChangeStartEndTime_ShiftJikanSettei").val($("#hidPatternChangeConfirmFlg" + $("#hidMainSelSentakuRow_ShiftJikanSettei").val()).val());
		//シフトパターン初期値を見る様設定
		$("#selShiftPattern_JikanSettei_InitFlag").val("true");
		//シフトパターンリスト作成
		asCreateOptions_ShiftType("selShiftPattern_JikanSettei",apShiftPatternData);
		asToggleShiftPattern($("select[name=selKinmuKubun]").val().indexOf('O',0) > -1);
	});

})


//追加ボタン押下処理
function asAddShiftSetTimeText(){

var jMaxRow = $("[name=trShiftSet_Time]").length;
	jMaxRow = Number(jMaxRow) + 1;

	//シフト時間ヘッダrowspanの変更
	$('#idTrShiftSet_TimeHeader').attr('rowspan',jMaxRow+1);

	//行を追加
	$('#idTblShiftSet').append(''
		+ '<tr name="trShiftSet_Time">'
		+ '	<td class="cell_field cell_left">'
		+ '		<span class="ShiftSet_TimeSpan">'
		+ '		<input type="text" id="txtSetTimeS_' + jMaxRow + '" name="txtSetTimeS_' + jMaxRow + '" class="txtAlertClass" value="" onblur="cfValidateIsTime2(this, 15, 1);afChkStartEndtimeChange(0);">'
		+ '		～'
		+ '		<input type="text" id="txtSetTimeE_' + jMaxRow + '" name="txtSetTimeE_' + jMaxRow + '" class="txtAlertClass" value="" onblur="cfValidateIsTime2(this, 15, 0);afChkStartEndtimeChange(1);">'
		+ '		</span>'
		+ '	</td>'
		+ '</tr>'
	);
}

<%
'************************************************************************
'*  JS関数名    : asSet_ShiftSetTime
'*  機能概要    : 設定処理
'*  引数        : vRow 選択行(メイン画面)
'*  備考        : 無し
'*  更新履歴    : Rev 11.12.13 新規作成 by 神田
'*  更新履歴    : Rev 14.10.22 休暇区分選択時制御追加 by tamura
'************************************************************************
%>
function asSet_ShiftSetTime(vRow){

	//勤務区分の種別が休暇の場合
	if($("select[name=selKinmuKubun]").val().indexOf('O',0) > -1){
		//シフトパターンを自由設定に
		$("#selShiftPattern_JikanSettei").val(0)
		//シフト時間のテキストを空に
		var jMaxRow = $("[name=trShiftSet_Time]").length;
		var jRow;
		for(jRow = 0; jRow <= jMaxRow; jRow++){
			$("#txtSetTimeS_" + jRow).val("");
			$("#txtSetTimeE_" + jRow).val("");
		}
	}

	//入力チェック
	if (afCheckShiftSet(vRow)==false){
		return false;
	}

var jBackKinmuKbnVal = $('#hidKinmuKubun' + vRow).val();
var jBackKinmuKbnTxt = $('#idKinmuKubun' + vRow).text();

	//セレクトボックスの値を反映
	$('#hidKinmuKubun' + vRow).val( $('select[name=selKinmuKubun]').val() );
	$('#idKinmuKubun' + vRow).text( $('select[name=selKinmuKubun] option:selected').text() );

var jMaxTrRow = $('[name=trShiftSet_Time]').length;
var jTrRow;
var jStartTime = $('input[name=hidShiftStartTime]').val();
var jColSTime;
var jColETime;
var jColSIdx;
var jColEIdx;

	//全てのシフトをクリア(変更可能分のみ)
	asClearJitudouColor(vRow);

	for (jTrRow = 0; jTrRow <= jMaxTrRow; jTrRow++){
		if ($('input[name=txtSetTimeS_' + jTrRow + ']').length){
			if ($('input[name=txtSetTimeS_' + jTrRow + ']').val() != ''){

				//ColIndexを取得
				jColSTime = $('input[name=txtSetTimeS_' + jTrRow + ']').val();
				jColETime = $('input[name=txtSetTimeE_' + jTrRow + ']').val();
				if (jColSTime == jColETime){
					//開始・終了が同じ時刻の場合、シフト開始時間をセット
					jColSTime = jStartTime;
					jColETime = jStartTime;
				}
				jColSIdx = afGetCol(jColSTime, jStartTime, 0);
				jColEIdx = afGetCol(jColETime, jStartTime, 1);

				//配色・値ｾｯﾄ
				asSetJitudouColor(vRow, jColSIdx, jColEIdx);
			}
		}
	}
	//シフトパターンをメイン画面に反映
	$('#idShiftPattern_' + vRow).val($("#selShiftPattern_JikanSettei").val());
	$('#hidPatternCD' + vRow).val($("#selShiftPattern_JikanSettei").val());
	if($('#hidShinseiKbn' + vRow).val() != '0'){
	    $('#idHidAutoKinmuKubunFlg' + vRow).val(1);
	}
	//メイン画面のシフトパターン変更確認フラグ(開始終了時間変更フラグ)をクリアする
	$("#hidPatternChangeConfirmFlg" + vRow).val(0);
	
	//労働時間をセット
	asKeisanRoudou(vRow, 0);

	//ﾎﾟｯﾌﾟｱｯﾌﾟを閉じる
	cfClosePopup();
}

//時間からcolspanを取得
//vTime=取得したい時間[hh:mm] vLeftTime=開始時間[hh:mm] vFlg=From Or To ﾌﾗｸﾞ[0:From 1:To]
function afGetCol(vTime, vLeftTime, vFlg){

var jReturnVal;
var jLeftTimeLength = vLeftTime.length;
var jLeftTimeCol = ( Number(vLeftTime.substr(0,2)) + Number(vLeftTime.substr(jLeftTimeLength-2,2)) / 60 ) * 4;
var jTimeLength = vTime.length;
var jTempCol = ( Number(vTime.substr(0,2)) + Number(vTime.substr(jTimeLength-2,2)) / 60 ) * 4;
	if (vFlg == 1){
		jTempCol = jTempCol - 1;
	}

	if (jTempCol < jLeftTimeCol){
		jReturnVal = (jTempCol - jLeftTimeCol) + 96;
	}else{
		jReturnVal = jTempCol - jLeftTimeCol
	}

	return jReturnVal;
}

//入力チェック
function afCheckShiftSet(vRow){

var jMaxTrRow = $('[name=trShiftSet_Time]').length;
var jTrRow;
var jJissekiFlg = false;
var jSTimeObj;
var jETimeObj;
var jChkTimeAryS
var jChkTimeAryE
	jChkTimeAryS = new Array(jMaxTrRow);
	jChkTimeAryE = new Array(jMaxTrRow);

	//実績が入力されているか判別＆入力必須ﾁｪｯｸ
	for (jTrRow = 0; jTrRow <= jMaxTrRow; jTrRow++){
		jSTimeObj = $('input[name=txtSetTimeS_' + jTrRow + ']');
		jETimeObj = $('input[name=txtSetTimeE_' + jTrRow + ']');

		//配列の初期化
		jChkTimeAryS[jTrRow] = '';
		jChkTimeAryE[jTrRow] = '';

		if (jSTimeObj.length){
			//textboxの場合
			if ( (jSTimeObj.val() != '' && jETimeObj.val() != '') ||
			     (jSTimeObj.val() == '' && jETimeObj.val() == '') ){
				//FromTo入力済 or FromTo未入力
			}else{
				//片方のみ入力
				alert('時間を入力して下さい');
				if (jSTimeObj.val() == ''){
					jSTimeObj.focus();
				}else{
					jETimeObj.focus();
				}
				return false;
			}
			if (jSTimeObj.val() != ''){
				//入力されている
				jJissekiFlg = true;

				if (afCheckShiftStartOver(jSTimeObj.val(), jETimeObj.val(), $('input[name=hidShiftStartTime]').val())==false){
					alert('時間設定は、シフト開始時間(' + $('input[name=hidShiftStartTime]').val() + ')をまたがない範囲を入力してください');
					jSTimeObj.focus();
					return false;
				}

				//重複ﾁｪｯｸ
				var jIdx
				var jSTime;
				var jETime;
				for (jIdx = 0; jIdx < $('label[name=lblSetTimeS]').length; jIdx++){

					jSTimeMoto = $('label[name=lblSetTimeS]:eq(' + jIdx + ')').text();
					jETimeMoto = $('label[name=lblSetTimeE]:eq(' + jIdx + ')').text();
					if (afCheckOverLap(jSTimeMoto, jETimeMoto, jSTimeObj.val(), jETimeObj.val())==false){
						alert('重複する時間は入力できません');
						jSTimeObj.focus();
						return false;
					}
				}

				for (jIdx = 0; jIdx < jTrRow; jIdx++){
					if (jChkTimeAryS[jIdx] != '' && jChkTimeAryS[jIdx] != 'undefind'){

						jSTimeMoto = jChkTimeAryS[jIdx];
						jETimeMoto = jChkTimeAryE[jIdx];
						if (afCheckOverLap(jSTimeMoto, jETimeMoto, jSTimeObj.val(), jETimeObj.val())==false){
							alert('重複する時間は入力できません');
							jSTimeObj.focus();
							return false;
						}
					}
				}
				//配列のセット
				jChkTimeAryS[jTrRow] = jSTimeObj.val();
				jChkTimeAryE[jTrRow] = jETimeObj.val();
			}

		}else{
			//listの場合
			//入力済(変更不可)が存在
			jJissekiFlg = true;
		}
	}

	//勤務区分と時間のチェック
	if ($("select[name=selKinmuKubun]").val().indexOf('I') >= 0){
	//出勤の場合
		if (jJissekiFlg==false){
			//実績が一つも入力されていない
			alert('勤務区分が出勤の場合は、時間を入力して下さい');
			return false;
		}
	}else{
	//休暇の場合
		if (jJissekiFlg==true){
			//実績が入力されている
			alert('勤務区分が休暇の場合は、時間を入力できません。');
			return false;
		}
	}


//休憩3回ﾁｪｯｸ
var jRestCheckArray = [];
	//休憩3回ﾁｪｯｸ用配列の作成
	for (jIdx = 0; jIdx < $('label[name=lblSetTimeS]').length; jIdx++){

		jSTimeMoto = $('label[name=lblSetTimeS]:eq(' + jIdx + ')').text();
		jETimeMoto = $('label[name=lblSetTimeE]:eq(' + jIdx + ')').text();
		jRestCheckArray.push([jSTimeMoto,jETimeMoto]);
	}
	for (jIdx = 0; jIdx < jTrRow; jIdx++){
		if (jChkTimeAryS[jIdx] != '' && jChkTimeAryS[jIdx] != 'undefind'){
			jSTimeMoto = jChkTimeAryS[jIdx];
			jETimeMoto = jChkTimeAryE[jIdx];
			jRestCheckArray.push([jSTimeMoto,jETimeMoto]);
		}
	}
	//入力チェック処理
	if (afCheckRestMax3(jRestCheckArray)==false){
		return false;
	}

	//勤務区分変更チェック
	if (asCheckKinmuKbnOnChange()==false){return false;}
}

//勤務区分変更ﾁｪｯｸ処理
function asCheckKinmuKbnOnChange(){

//	if ($('input[name=hidLblSetTimeExistFlg]').length){
//		//変更不可のﾃﾞｰﾀ(応援ﾃﾞｰﾀ)が存在
//		if ( $("select[name=selKinmuKubun]").val() != document.frmShiftSet.hidDefaultKinmuKubun.value ){
//			//初期勤務区分と選択した勤務区分が異なる
//			if (confirm('他店舗でシフト設定されていますが、勤務区分を上書きしてよろしいですか？')){
//				return true;
//			}else{
//				$("select[name=selKinmuKubun]").val( document.frmShiftSet.hidDefaultKinmuKubun.value );
//				return false;
//			}
//		}
//	}

	var jOtherKinmu = $('#idhidOtherKinmuKubun').val();
	var jSelKinmu   = $("select[name=selKinmuKubun]").val();

	if (jOtherKinmu!=''){
	//他店のデータが存在
		if ( jSelKinmu != jOtherKinmu ){
		//勤務区分が異なる
			if ( jSelKinmu.substr(0,1) == jOtherKinmu.substr(0,1) ){
			//種別が同じ場合
				if (confirm('他店舗でシフト設定されていますが、勤務区分を上書きしてよろしいですか？')){
					return true;
				}else{
					$("select[name=selKinmuKubun]").val( document.frmShiftSet.hidDefaultKinmuKubun.value );
					return false;
				}
			}else{
			//種別が異なる場合
				if ( jOtherKinmu.indexOf('I',0) > -1 ){
				//他店・他部署の勤務区分の種別が"出勤"
					alert('既に出勤のデータが存在するため、休暇は登録できません。');
					return false;
				}else{
				//他店・他部署の勤務区分の種別が"休暇"
					alert('既に休暇のデータが存在するため、出勤は登録できません。');
					return false;
				}
			}
		}
	}
	return true;
}

//時間重複チェック処理
//引数 vStartTime_1: 開始時間1(比較元)
//     vEndTime_1  : 終了時間1(比較元)
//     vStartTime_2: 開始時間2(比較先)
//     vEndTime_2  : 終了時間2(比較先)
function afCheckOverLap(vStartTime_1, vEndTime_1, vStartTime_2, vEndTime_2){

	if (vStartTime_1 == vEndTime_1){
		//開始時間1 = 終了時間1 の場合、24時間と見なすため必ずエラー
		return false;
	}

	if (vStartTime_1 <= vEndTime_1){
		//通常データの場合
		if ((vStartTime_1 <= vStartTime_2 && vStartTime_2 <  vEndTime_1)
		    ||
		    (vStartTime_1 <  vEndTime_2   && vEndTime_2   <= vEndTime_1)){
			//重複している
			return false;
		}
	}else{
		//日跨ぎデータの場合
		if ( ((vStartTime_1 <= vStartTime_2 && vStartTime_2 <= '24:00')   ||
		      ('00:00'      <= vStartTime_2 && vStartTime_2 <  vEndTime_1)  )
		    ||
		     ((vStartTime_1  < vEndTime_2   && vEndTime_2   <= '24:00')   ||
		      ('00:00'      <= vEndTime_2   && vEndTime_2   <=  vEndTime_1) ) ){
			//重複している
			return false;
		}
	}
	return true
}

<%
'************************************************************************
'*  JS関数名    : asChangeShiftPattern
'*  機能概要    : シフトパターン変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22 新規作成 by tamura
'************************************************************************
%>
function asChangeShiftPattern(){
	//開始時間、終了時間が変えられているかフラグチェック
	//alert("hidChangeStartEndTime_ShiftJikanSettei" + $("#hidChangeStartEndTime_ShiftJikanSettei").val());
	if($("#hidChangeStartEndTime_ShiftJikanSettei").val() == 1){
		if (!confirm('ｼﾌﾄﾊﾟﾀｰﾝが変更されますがよろしいですか？')){
			//セレクトボックス値戻し処理
			$("#selShiftPattern_JikanSettei").val($("#hidShiftPattern_JikanSettei").val());
			return true;
		}
	}
	//シフトパターン反映処理
	asShiftPatternReflect();
	//シフトパターン変更確認フラグ(開始終了時間変更フラグ)をクリアする
	$("#hidChangeStartEndTime_ShiftJikanSettei").val(0);
	//現在の選択シフトパターンを保持(シフトパターン戻し時使用)
	$("#hidShiftPattern_JikanSettei").val($("#selShiftPattern_JikanSettei").val());
}

<%
'************************************************************************
'*  JS関数名    : asShiftPatternReflect
'*  機能概要    : シフトパターン反映(変更時)処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22 新規作成 by tamura
'************************************************************************
%>
function asShiftPatternReflect(){

	var jMaxRow = $("[name=trShiftSet_Time]").length;
	var jInputRow = 0;
	var jRow;
	var jIdx;
	var xValue;
	var xLoopBreak = false;
	
	//シフトパターンの選択行を取得
	var xShiftPatternRow = $("#selShiftPattern_JikanSettei").prop("selectedIndex") -1;//-1 自由設定を省く
	
	//自由設定時は、/初期開始終了時間を設定
	if($("#selShiftPattern_JikanSettei").val() != 0){
		
		for(jIdx = 0; jIdx <= 3; jIdx++){
			if(xLoopBreak){
				//シフト終了時刻設定後なので、ループから抜ける;
				break;
			}
			switch(jIdx){
				case 0:
					//開始時間ｾｯﾄ
					for(jRow = jInputRow; jRow <= jMaxRow; jRow++){
						//rInputRow の行がテキストか判断
						if($("#txtSetTimeS_" + jRow).size() != 0){
							//テキストであれば、値設定
							$("#txtSetTimeS_" + jRow).val(apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftStartTime);
							jInputRow = jRow;
							break;
						}
					}
					break;
				case 1:
					//休憩1ｾｯﾄ
					if (apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime1 == ""){
						//休憩1が空の場合は、終了時間をセット
						$("#txtSetTimeE_" + jInputRow).val(apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime);
						xLoopBreak = true;
						break;
					}
					$("#txtSetTimeE_" + jInputRow).val(apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime1);

					jInputRow = afShiftPatternReflectTime(jInputRow,apShiftPatternData.shiftPatternData[xShiftPatternRow].restEndTime1)
					break;
				case 2:
					//休憩2ｾｯﾄ
					if (apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime2 == ""){
						//休憩2が空の場合は、終了時間をセット
						$("#txtSetTimeE_" + jInputRow).val(apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime);
						xLoopBreak = true;
						break;
					}
					$("#txtSetTimeE_" + jInputRow).val(apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime2);

					jInputRow = afShiftPatternReflectTime(jInputRow,apShiftPatternData.shiftPatternData[xShiftPatternRow].restEndTime2)
					break;
				case 3:
					//休憩3ｾｯﾄ
					if (apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime3 == ""){
						//休憩3が空の場合は、終了時間をセット
						$("#txtSetTimeE_" + jInputRow).val(apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime);
						xLoopBreak = true;
						break;
					}
					$("#txtSetTimeE_" + jInputRow).val(apShiftPatternData.shiftPatternData[xShiftPatternRow].restStartTime3);
					
					jInputRow = afShiftPatternReflectTime(jInputRow,apShiftPatternData.shiftPatternData[xShiftPatternRow].restEndTime3)
					//終了時間ｾｯﾄ
					$("#txtSetTimeE_" + jInputRow).val(apShiftPatternData.shiftPatternData[xShiftPatternRow].shiftEndTime);
					break;
			}					
			
		}
		
		//テキストクリア(設定値以降)
		for(jRow = jInputRow +1; jRow <= jMaxRow; jRow++){
			$("#txtSetTimeS_" + jRow).val("");
			$("#txtSetTimeE_" + jRow).val("");
		}
		jMaxRow = $("[name=trShiftSet_Time]").length;
		if(jInputRow == jMaxRow){
			//設定値が一番下のテキストの場合、テキスト追加
			asAddShiftSetTimeText();
		}
	}
	
	//初期開始終了時間設定
	var xIniStartTime;
	var xIniEndTime;
	
	xIniStartTime = afGetStartEndtime(0);
	xIniEndTime = afGetStartEndtime(1);
	$("#hidShiftStartTimeMin_ShiftJikanSettei").val(xIniStartTime);
	$("#hidShiftEndTimeMax_ShiftJikanSettei").val(xIniEndTime);
				
}
<%
'************************************************************************
'*  JS関数名    : afShiftPatternReflectTime
'*  機能概要    : シフトパターン反映(変更時)開始時間設定処理
'*  引数        : rInputRow 入力行
'*              : vTime 反映時刻(時：分)
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22 新規作成 by tamura
'************************************************************************
%>
function afShiftPatternReflectTime(rInputRow,vTime){
	
	var jMaxRow = $("[name=trShiftSet_Time]").length;
	var jRow;
	var xValue;	
	var xId;
	
	for(jRow = rInputRow + 1; jRow <= jMaxRow; jRow++){
		//対象行がテキストか判断
		if($("#txtSetTimeE_" + jRow).size() != 0){
			//テキストであれば、値設定
			$("#txtSetTimeS_" + jRow).val(vTime);
			return jRow;
		}
	}
	//テキストがない場合
	//テキスト行追加
	asAddShiftSetTimeText()
	jMaxRow = jMaxRow + 1;
	//値設定
	xId = "txtSetTimeS_" + jMaxRow
	$("#" + xId).val(vTime);
	
	return jMaxRow;
}

<%
'************************************************************************
'*  JS関数名    : asChangeSelKinmuKubun
'*  機能概要    : 勤務区分変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22 新規作成 by tamura
'************************************************************************
%>
function asChangeSelKinmuKubun(){
    //シフトパターン活性制御
	asToggleShiftPattern($("select[name=selKinmuKubun]").val().indexOf('O',0) > -1);

	return true;
}

<%
'************************************************************************
'*  JS関数名    : asToggleShiftPattern
'*  機能概要    : シフトパターン部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22 新規作成 by tamura
'************************************************************************
%>
function asToggleShiftPattern(vFlg) {
	var jMaxRow = $("[name=trShiftSet_Time]").length;
	var jRow;
	for(jRow = 0; jRow <= jMaxRow; jRow++){
		$("#txtSetTimeS_" + jRow).prop("disabled", vFlg)
		$("#txtSetTimeE_" + jRow).prop("disabled", vFlg)
	}
	$("#selShiftPattern_JikanSettei").prop("disabled", vFlg)
	if(vFlg){
		$("#imgSubAddtion").toggle(false);
	}else{
		$("#imgSubAddtion").toggle(true);
	}
	
}
<%
'************************************************************************
'*  JS関数名    : afChkStartEndtimeChange
'*  機能概要    : シフト時間テキスト入力後、開始、終了時間が変わったか判断する処理
'*  引数        : vStartEndFlag：0:開始時間、1:終了時間
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22 新規作成 by tamura
'************************************************************************
%>
function afChkStartEndtimeChange(vStartEndFlag) {

	if($("#hidChangeStartEndTime_ShiftJikanSettei").val() != 1){
	//すでに警告を出すようになっている場合は、処理スルー
		var xCompareTimeMoto;
		var xCompareTimeSaki;
		var xTemp;
		var xTemp2;
		if(vStartEndFlag == 0){
		//比較対象が開始時間
			xTemp   = $("#hidShiftStartTimeMin_ShiftJikanSettei").val();
		}else{
		//比較対象が終了時間
			xTemp   = $("#hidShiftEndTimeMax_ShiftJikanSettei").val();
		}
		
		if((vStartEndFlag == 0 && xTemp < $("#hidShiftStartTime").val()) || (vStartEndFlag == 1 && xTemp <= $("#hidShiftStartTime").val())){
		//シフト開始時間より小さい場合は、24を足す(例)シフト開始時間 05:00 の場合、 02:00 は 26:00 と判断)
			xTemp2 = ((xTemp.substr(0,2) -0) + 24);
			xTemp  = xTemp2 + xTemp.substr(2,3);
		}
		xCompareTimeMoto = xTemp;
		
		//シフト時間の開始時間または終了時間を取得
		xCompareTimeSaki = afGetStartEndtime(vStartEndFlag);
		if(xCompareTimeSaki != xCompareTimeMoto){
			//シフトパターン変更時アラートフラグセット
			$("#hidChangeStartEndTime_ShiftJikanSettei").val(1);
		}
	}
}
<%
'************************************************************************
'*  JS関数名    : afGetStartEndtime
'*  機能概要    : 画面表示しているシフト時間から開始時間または終了時間を求める
'*  引数        : vStartEndFlag：0:開始時間、1:終了時間
'*  戻り値      : 開始時間または終了時間
'*  備考        : 無し
'*  更新履歴    : Rev 14.10.22 新規作成 by tamura
'************************************************************************
%>
function afGetStartEndtime(vStartEndFlag) {
	var xCompareTimeMoto;
	var xCompareTimeSakiId;
	
	if(vStartEndFlag == 0){
	//比較対象が開始時間
		xCompareTimeMoto   = $("#hidShiftStartTimeMin_ShiftJikanSettei").val();
		xCompareTimeSakiId = "SetTimeS_";
	}else{
	//比較対象が終了時間
		xCompareTimeMoto   = $("#hidShiftEndTimeMax_ShiftJikanSettei").val();
		xCompareTimeSakiId = "SetTimeE_";
	}
			
	var xTrRow;
	var xCompareTimeSaki;	//比較対象値（開始時間は最小、終了時間は最大時間となる）
	var xTemp;				//一時計算値1
	var xTemp2;				//一時計算値2
	var xMaxRow = $("[name=trShiftSet_Time]").length;
			
	for (xTrRow = 0; xTrRow <= xMaxRow; xTrRow++){
		xTemp = "";
		if(xTrRow != 0){
			//xTrRow の行がテキストか判断(応援データは省く)
			if($("#txt" + xCompareTimeSakiId + xTrRow).size() != 0){
			//テキスト
				xTemp = $("#txt" + xCompareTimeSakiId + xTrRow).val();
				if(xTemp != ''){
				//空じゃない場合のみ処理を行う
					if((vStartEndFlag == 0 && xTemp < $("#hidShiftStartTime").val()) || (vStartEndFlag == 1 && xTemp <= $("#hidShiftStartTime").val())){
					//シフト開始時間より小さい場合は、24を足す(例)シフト開始時間 05:00 の場合、 02:00 は 26:00 と判断)
						xTemp2 = ((xTemp.substr(0,2) -0) + 24);
						xTemp  = xTemp2 + xTemp.substr(2,3);
					}
					if(xCompareTimeSaki != ''){
					
						if(vStartEndFlag == 0){
						//開始時間チェック
							if(xCompareTimeSaki > xTemp){
								//開始時間が小さいものをセット
								xCompareTimeSaki = xTemp
							}
						}else{
						//終了時間チェック
							if(xCompareTimeSaki < xTemp){
								//終了時間が大きいものをセット
								xCompareTimeSaki = xTemp
							}
						}
					}else{
						xCompareTimeSaki = xTemp
					}
				}
			}
		}else{
			//xTrRow の行がテキストか判断(応援データは省く)
			if($("#txt" + xCompareTimeSakiId + xTrRow).size() != 0){
			//テキスト
				xTemp = $("#txt" + xCompareTimeSakiId + xTrRow).val();
				if((vStartEndFlag == 0 && xTemp < $("#hidShiftStartTime").val()) || (vStartEndFlag == 1 && xTemp <= $("#hidShiftStartTime").val())){
				//シフト開始時間より小さい場合は、24を足す(例)シフト開始時間 05:00 の場合、 02:00 は 26:00 と判断)
					xTemp2 = ((xTemp.substr(0,2) -0) + 24);
					xTemp  = xTemp2 + xTemp.substr(2,3);
				}
			}
			xCompareTimeSaki = xTemp;
		}
	}
	
	return xCompareTimeSaki;

}
//-->
</script>
<%
End Sub
%>