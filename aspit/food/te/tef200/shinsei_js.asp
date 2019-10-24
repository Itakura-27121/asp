<!-- shinsei_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: shinsei_js.asp
'*  機能概要　　　: 申請入力部JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Shinsei()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Shinsei()
'*  機能概要　　: 申請入力画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.9.5 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//勤務区分により、時間のdisabled制御
	asSetDisabledTime_ByKinmuList($('#idSelKinmuKubun').val());


    // ポップアップ閉じるオブジェクト押下時処理
    $(".PopupCloser").click(function(){
        cfClosePopup();
        asSetAllButton(true);
    })

	//------------------------------------------------
	// 追加押下時処理
	//------------------------------------------------
	$("#imgSubAddtion").click(function () {

		//テキスト追加
		asAddShiftSetTimeText();
		//勤務区分により、時間のdisabled制御
		asSetDisabledTime_ByKinmuList($('#idSelKinmuKubun').val());
	});

	//------------------------------------------------
	// リセット押下時処理
	//------------------------------------------------
	$("#imgSubReset").click(function () {

		document.frmShinsei.reset();
	});


	//------------------------------------------------
	// 保存押下時処理
	//------------------------------------------------
	$("#imgSubSave").click(function () {

		//入力チェック
		if (afCheckShinseiInput()==false){return false;}
		//処理実行
		asShinseiUpdateExecute('<%= P_CON_PHASE_SHINSEI_UPDATE %>');
	});

	//------------------------------------------------
	// コメント保存押下時処理
	//------------------------------------------------
	$("#imgSubCommentSave").click(function () {

		//入力チェック
		if (afCheckCommentInput()==false){return false;}
		//処理実行
		asShinseiUpdateExecute('<%= P_CON_PHASE_COMMENT_UPDATE %>');
	});


	//------------------------------------------------
	// 勤務区分セレクト変更時処理
	//------------------------------------------------
	$('#idSelKinmuKubun').live("change", function(){

		asSetDisabledTime_ByKinmuList($(this).val());
	});

	//------------------------------------------------
	// 時間セレクト変更時処理
	//------------------------------------------------
	$('.tdSiftSet select').live("change", function(){

		asSetKinmuKubun_ByTimeList($(this).val());
	});


	//------------------------------------------------
	// 範囲コメントのonfocusのときに、最後の文字にカーソルセット
	//------------------------------------------------
	$('#idTxtShinseiComment').focus(function () {

		var elm = document.getElementById('idTxtShinseiComment'); // テキストエリアのelement取得
		elm.focus(); // Operaの為(IEでは無くても大丈夫)

		if (elm.createTextRange) {
			var range = elm.createTextRange();
			range.move('character', elm.value.length);
			range.select();
		} else if (elm.setSelectionRange) {
			setTimeout( function() {
				$('#idTxtShinseiComment').scrollTop($('#idTxtShinseiComment').attr('scrollHeight'));
				$('#idTxtShinseiComment')[0].setSelectionRange($('#idTxtShinseiComment').val().length, $('#idTxtShinseiComment').val().length);
			}, 100);
		}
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
		+ '	<td class="cell_field cell_left tdSiftSet">'
		+ '		<select id="idSelShinseiShukkinHour_' + jMaxRow + '" class="selNum3" '
		+ '      onchange=asAutoSetMinuteFromHour("idSelShinseiShukkinHour_' + jMaxRow + '","idSelShinseiShukkinMinute_' + jMaxRow + '") >'
		+ '			<option value="99" selected></option>'
<%	Dim xIdx
	For xIdx = 0 To 23%>
		+ '			<option value="<%= Right("0" & xIdx, 2) %>"><%= Right("0" & xIdx, 2) %></option>'
<%	Next%>
		+ '		</select>'
		+ '		<label>：</label>'
		+ '		<select id="idSelShinseiShukkinMinute_' + jMaxRow + '" class="selNum3">'
		+ '			<option value="99"></option>'
		+ '			<option value="00">00</option>'
		+ '			<option value="15">15</option>'
		+ '			<option value="30">30</option>'
		+ '			<option value="45">45</option>'
		+ '		</select>'
<%	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
		+ '		<br>'
<%	Else%>
		+ '		<label>～</label>'
<%	End If%>
		+ '		<select id="idSelShinseiTaikinHour_' + jMaxRow + '" class="selNum3" '
		+ '      onchange=asAutoSetMinuteFromHour("idSelShinseiTaikinHour_' + jMaxRow + '","idSelShinseiTaikinMinute_' + jMaxRow + '") >'
		+ '			<option value="99" selected></option>'
<%	For xIdx = 0 To 23%>
		+ '			<option value="<%= Right("0" & xIdx, 2) %>"><%= Right("0" & xIdx, 2) %></option>'
<%	Next%>
		+ '		</select>'
		+ '		<label>：</label>'
		+ '		<select id="idSelShinseiTaikinMinute_' + jMaxRow + '" class="selNum3">'
		+ '			<option value="99"></option>'
		+ '			<option value="00">00</option>'
		+ '			<option value="15">15</option>'
		+ '			<option value="30">30</option>'
		+ '			<option value="45">45</option>'
		+ '		</select>'
		+ '	</td>'
		+ '</tr>'
	);
}

//勤務区分を入力後、時間のdisabled制御
function asSetDisabledTime_ByKinmuList(vKinmuVal){

	if ( afGetShubetuFromKubun(vKinmuVal)=='1' ){
		//欠勤の場合、disabled制御
		$('.tdSiftSet select').attr('disabled','disabled');
		$('.tdSiftSet select').val('99');
	}else{
		//出勤の場合、disabled解除
		$('.tdSiftSet select').attr('disabled','');
	}
}

//時間を入力後、勤務区分を自動セット
function asSetKinmuKubun_ByTimeList(vTimeVal){

	if (vTimeVal!='99'){
	//入力されている
		//種別をセット
		var jShubetu
		jShubetu = afGetShubetuFromKubun($('#idSelKinmuKubun').val());//[種別 0:出勤/1:欠勤]
		if (jShubetu=='1'){
			//欠勤の場合、勤務区分を自動で"通常"にセット
			$('#idSelKinmuKubun').val(0);
		}
	}
}

//時を入力後、分を自動設定
function asAutoSetMinuteFromHour(vHourId, vMinuteId){

	if ($('#' + vHourId).val()=='99'){
		//時間が空白なら、分は自動的に空白セット
		$('#' + vMinuteId).val('99');
	}else{
		//時間が入力され、分が空白の場合、'00'にセット
		if ($('#' + vMinuteId).val()=='99'){
			$('#' + vMinuteId).val('00');
		}
	}
}


//入力チェック(申請入力)
function afCheckShinseiInput(){

//修正可否チェック
	if ( $('#idhidChangeEnabled').val()=='1' ){
		alert('申請期限が過ぎているので、変更できません。');
		return false;
	}

//出勤時間・退勤時間
	var jMaxIdx = $('[name=trShiftSet_Time]').length;
	var jChkTimeAryS;
	var jChkTimeAryE;
	jChkTimeAryS = new Array(jMaxIdx);
	jChkTimeAryE = new Array(jMaxIdx);
	var jShukkinCSV = '';
	var jTaikinCSV = '';

	//種別をセット
	var jShubetu
	jShubetu = afGetShubetuFromKubun($('#idSelKinmuKubun').val());//[種別 0:出勤/1:欠勤]
	var jIdx;

	for (jIdx=0; jIdx<=jMaxIdx; jIdx++){

		//配列の初期化
		jChkTimeAryS[jIdx] = '';
		jChkTimeAryE[jIdx] = '';
		//時間のセット
		var jSTime = $('#idSelShinseiShukkinHour_' + jIdx).val() + ':' + $('#idSelShinseiShukkinMinute_' + jIdx).val();
		var jETime = $('#idSelShinseiTaikinHour_' + jIdx).val() + ':' + $('#idSelShinseiTaikinMinute_' + jIdx).val();

		//妥当性チェック
		if (afCheckTime('idSelShinseiShukkinHour_' + jIdx, 'idSelShinseiShukkinMinute_' + jIdx)==false){return false;}
		if (afCheckTime('idSelShinseiTaikinHour_' + jIdx, 'idSelShinseiTaikinMinute_' + jIdx)==false){return false;}
		if ( (jSTime=='99:99' && jETime!='99:99') || (jSTime!='99:99' && jETime=='99:99') ){
			alert('時間を入力して下さい');
			if ( jSTime=='99:99' ){
				$('#idSelShinseiShukkinHour_' + jIdx).focus();
			}else{
				$('#idSelShinseiTaikinHour_' + jIdx).focus();
			}
			return false;
		}

		//出勤・退勤チェック
		if (String(jShubetu) != '0'){
			//休暇なので時間は空白
			if ( jSTime!='99:99' || jETime!='99:99' ){
				alert('勤務区分が休暇の場合は、時間を入力できません。');
				if ( jSTime!='99:99' ){
					$('#idSelShinseiShukkinHour_' + jIdx).focus();
				}else{
					$('#idSelShinseiTaikinHour_' + jIdx).focus();
				}
				return false;
			}
		}

		//シフト開始時間チェック
		if (jSTime != '99:99'){
			if (afCheckShiftStartOver(jSTime, jETime, '<%=apstrMStartTime%>')==false){
				alert('時間設定は、シフト開始時間(<%=apstrMStartTime%>)をまたがない範囲を入力してください');
				$('#idSelShinseiShukkinHour_' + jIdx).focus();
				return false;
			}
		}

		//重複チェック
		var jIndex;
		for (jIndex = 0; jIndex < jIdx; jIndex++){
			if (jChkTimeAryS[jIndex] != '99:99' && jSTime != '99:99'){
				if (afCheckOverLap(jChkTimeAryS[jIndex], jChkTimeAryE[jIndex], jSTime, jETime, '<%=apstrMStartTime%>')==false){
					alert('重複する時間は入力できません');
					$('#idSelShinseiShukkinHour_' + jIdx).focus();
					return false;
				}
			}
		}
		//配列のセット
		jChkTimeAryS[jIdx] = jSTime;
		jChkTimeAryE[jIdx] = jETime;

		//CSVのセット
		if (String(jShubetu) == '0'){
			//出勤
			if (jSTime!='99:99'){
				if (jShukkinCSV==''){
					jShukkinCSV = jSTime;
					jTaikinCSV  = jETime;
				}else{
					jShukkinCSV = jShukkinCSV + ',' + jSTime;
					jTaikinCSV  = jTaikinCSV + ',' + jETime;
				}
			}
		}else{
			//休暇
			jShukkinCSV = jSTime;
			jTaikinCSV  = jETime;
		}
	}

	//CSVの再セット
	if (String(jShubetu) == '0'){
		//出勤
		if (jShukkinCSV==''){
			//一日中OK→出勤時間=シフト開始時間 / 退勤時間=シフト終了時間 をセット
			jShukkinCSV = '<%= apstrMStartTime %>';
			jTaikinCSV  = '<%= apstrMEndTime %>';
			//出勤OKﾌﾗｸﾞをセット
			$('#idhidShukkinOKFlag').val(1);
		}
	}

	$('#idhidShinseiShukkinCSV').val(jShukkinCSV);
	$('#idhidShinseiTaikinCSV').val(jTaikinCSV);


//コメント
	if ($('#idSelShinseiComment').length){
		//SQLチェック
		cfValidateSQL_ById('idSelShinseiComment');
		//桁数チェック	
		if ( cfValidateLength_ById('idSelShinseiComment', 100)==false ){return false;}
	}

	return true;
}


//時間の妥当性チェック
//引数 idHour   : 時のID名
//     idMinute : 分のID名
function afCheckTime(idHour, idMinute){

	if ($('#' + idHour).val()=='99' && $('#' + idMinute).val()!='99'){
		alert('時間を入力して下さい');
		$('#' + idHour).focus();
		return false;
	}else if($('#' + idHour).val()!='99' && $('#' + idMinute).val()=='99'){
		alert('時間を入力して下さい');
		$('#' + idMinute).focus();
		return false;
	}
	return true;
}

//時間重複チェック処理
//引数 vStartTime_1: 開始時間1(比較元)[hh:nn]
//     vEndTime_1  : 終了時間1(比較元)[hh:nn]
//     vStartTime_2: 開始時間2(比較先)[hh:nn]
//     vEndTime_2  : 終了時間2(比較先)[hh:nn]
//     vStartTime  : シフト開始時間
function afCheckOverLap(vStartTime_1, vEndTime_1, vStartTime_2, vEndTime_2, vStartTime){

	var jStartTime_1 = vStartTime_1;
	var jEndTime_1   = vEndTime_1;
	var jStartTime_2 = vStartTime_2;
	var jEndTime_2   = vEndTime_2;
	//チェック用に時間を設定
	if ('00:00' <= jStartTime_1 && jStartTime_1 < vStartTime){
		jStartTime_1 = String(Number(jStartTime_1.substr(0,2)) + 24) + jStartTime_1.substr(2,3)
	}
	if ('00:00' <= jEndTime_1 && jEndTime_1 <= vStartTime){
		jEndTime_1 = String(Number(jEndTime_1.substr(0,2)) + 24) + jEndTime_1.substr(2,3)
	}
	if ('00:00' <= jStartTime_2 && jStartTime_2 < vStartTime){
		jStartTime_2 = String(Number(jStartTime_2.substr(0,2)) + 24) + jStartTime_2.substr(2,3)
	}
	if ('00:00' <= jEndTime_2 && jEndTime_2 <= vStartTime){
		jEndTime_2 = String(Number(jEndTime_2.substr(0,2)) + 24) + jEndTime_2.substr(2,3)
	}

	//①24時間チェック
	if (jStartTime_1 == jEndTime_1 || jStartTime_2 == jEndTime_2){
		//開始時間1 = 終了時間1 の場合、24時間と見なすため必ずエラー
		return false;
	}
	//②開始1 <= 開始2 < 終了1　はエラー
	if (jStartTime_1 <= jStartTime_2 && jStartTime_2 < jEndTime_1){
		return false;
	}
	//③開始1 < 終了2 <= 終了1　はエラー
	if (jStartTime_1 < jEndTime_2 && jEndTime_2 <= jEndTime_1){
		return false;
	}
	//④開始2 <= 開始1 AND 終了1 <= 終了2　はエラー
	if (jStartTime_2 <= jStartTime_1 && jEndTime_1 < jEndTime_2){
		return false;
	}
	return true
}

//ｼﾌﾄ開始時間をまたいでないかのﾁｪｯｸ処理
function afCheckShiftStartOver(vStartValue,vEndValue,vStartTime){

	if (vStartValue==vEndValue && vStartValue!=vStartTime){
		//開始時間=終了時間 AND 開始時間<>シフト開始時間 の場合、跨いでいる
		return false;
	}

	if (vStartValue != '' && vEndValue != '' && vStartTime != ''){

		var jStart = afFormatTimeToMinute(vStartValue);
		var jEnd   = afFormatTimeToMinute(vEndValue);
		var jTime  = afFormatTimeToMinute(vStartTime);

		if (jStart <= jEnd){
			if (jStart < jTime && jTime < jEnd){return false;}
		}else{
			var jDefault = afFormatTimeToMinute('23:59');
			if (jStart < jTime && jTime < jDefault){return false;}
			if (0 <= jTime && jTime < jEnd){return false;}
		}
	}
	return true;
}

//HH:MMを○分に変換
//※vTimeはHH:MM形式であること
function afFormatTimeToMinute(vTime){

	var jHour    = vTime.substr(0, 2);
	var jMinutes = vTime.substr(3, 2);
	var jReturn  = Number(jHour) * 60 + Number(jMinutes);
	
	return jReturn
}

//勤務区分から種別を取得
function afGetShubetuFromKubun(vKubun){

var jIdx;
var jShubetu;

	for (jIdx=0; jIdx<=$('[name=hidSubKinmuKubun]').length; jIdx++){
		if ($('[name=hidSubKinmuKubun]').eq(jIdx).val()==vKubun){
			jShubetu = $('[name=hidSubKinmuShubetu]').eq(jIdx).val();
		}
	}
	return jShubetu;
}

//入力チェック(コメント入力)
function afCheckCommentInput(){

	//SQLチェック・必須チェック
	if ( cfValidateIsBlank_ById('idTxtShinseiComment', 'コメント')==false ){return false;}
	//桁数チェック	
	if ( cfValidateLength_ById('idTxtShinseiComment', 200)==false ){return false;}
}


//=================================================
// 更新処理
//=================================================
function asShinseiUpdateExecute(vPhase){

	//ボタン非表示
	asDisplayCommandImage(false);
	asSetVisibleMeisaiButton(false);
	$('#imgSubSave').css('visibility', 'hidden');
	$('#imgSubCommentSave').css('visibility', 'hidden');

	//Wait画像表示
	$('#Ajax_divWait_Second').show();
	//select非表示
	$('#divShinsei select').hide();

	//Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $('#divShinsei').load("shinsei.asp"
	, {
	 processing    : vPhase
	,KigyoCode     : $('#idhidKigyoCode').val()		//企業CD
	,ShainCode     : $('#idhidShainCode').val()		//社員CD
	,SelDateFrom   : $('#idhidSelDateFrom').val()	//選択年月日From
	,SelDateTo     : $('#idhidSelDateTo').val()		//選択年月日To
	//明細部
	,hidSessionId  : afGetValue('idhidSessionId')	//SESSIONID
	,hidCreateDate : afGetValue('idhidCreateDate')	//作成日時
	//申請画面
	,hidClickDate  : afGetValue('idhidShinseiClickDate')	//選択した年月日
	,SelKinmuKubun : $('#idSelKinmuKubun').val()			//勤務区分
	,SelShukkinCSV : $('#idhidShinseiShukkinCSV').val()		//出勤時間
	,SelTaikinCSV  : $('#idhidShinseiTaikinCSV').val()		//退勤時間
	,hidShukkinOK  : $('#idhidShukkinOKFlag').val()			//出勤OKﾌﾗｸﾞ
	,SelComment    : EscapeSJIS(afGetValue('idSelShinseiComment'))	//コメント(理由)
	,TxtComment    : EscapeSJIS(afGetValue('idTxtShinseiComment'))	//コメント
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
			//ボタン表示
			asDisplayCommandImage(true);
			asSetVisibleMeisaiButton(true);
			asSetEnabledPrevNextButton();
			//レイヤー非表示
			cfClosePopup();
			asSetAllButton(true);
			if (vPhase=='<%= P_CON_PHASE_SHINSEI_UPDATE %>'){
				//処理実行
				asLoadExecute("#divMeisai",<%= P_CON_PHASE_MEISAI %>);
			}
		}
		//Wait画像非表示
		$('#Ajax_divWait_Second').hide();
	})

}


//-->
</script>
<%
End Sub
%>