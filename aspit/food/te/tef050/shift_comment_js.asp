<!-- shift_comment_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: shift_comment_js.asp
'*  機能概要　　　: コメント設定画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.17 新規作成 by 神田
'*				  : Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'************************************************************************
%>

<%
Sub asJavaScript_Shift_Comment()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Shift_Comment()
'*  機能概要　　: シフトコメント設定画面のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*				: Rev 14.10.29 勤怠シフト改善３次対応：期間シフト入力帳票出力機能を追加 by森川
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓


	//曜日のセット
	asGetShinseiYoubi();


<%	Select Case apstrPhase
		Case P_CON_SHINSEI_TOUROKU, P_CON_SHINSEI_KOUSHIN, P_CON_SHINSEI_SAKUJO
			If apintErrCd <> P_CON_ERR_DB_ERROR Then %>
				//明細画面再読込
				if ($('#divMeisai').html()!=''){

					//従業員名称のリセット
					$('#idSyainNm').html('');

					//再読込フラグをセット
					$('#idhidReLoadFlag').val('1');

					if ( afGetValue('idhidPhaseToMeisaiFlag')=='1' ){
						//確認画面から申請明細へ遷移
						<%if apstrPhase = P_CON_SHINSEI_TOUROKU Then  
						'新規登録時は「apstrCommentDelShainCd」が空になるので現在表示されている社員CDのデータを再読み込みする%>
						    asLinkClick_ShiftKakunin($('#idhidClickShainCode').val());
						<%Else %>
						    asLinkClick_ShiftKakunin('<%=apstrCommentDelShainCd%>');
						<%End If %>
					}else{
						//処理実行
						asLoadExecute("#divMeisaiJouken",<%= P_CON_PHASE_SEARCH %>);
					}
				}

<%			End If
	End Select%>

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


	//------------------------------------------------
	// 閉じる押下時処理
	//------------------------------------------------
	$('#imgSubClose').click(function(){
	    cfClosePopup();
	})

	//------------------------------------------------
	// リセット押下時処理
	//------------------------------------------------
	$("#imgSubReset").click(function () {
		//リセット処理
		document.frmShinsei.reset();
		//曜日のセット
		asGetShinseiYoubi();
	});

	//------------------------------------------------
	// 保存押下時処理
	//------------------------------------------------
	$("#imgSubSave").click(function () {

		//入力チェック
		if (afCheckShiftComment()==false){return false;}

		//Ajaxチェック
		asCommentLoadExecute('#divShiftComment_Check', '<%= P_CON_SHINSEI_CHECK %>', 0);

	});

})


//対象年月日の曜日取得
function asGetShinseiYoubi(){

var jIdx;

	if ($('#idhidShinseiCommentCount').length){
		for (jIdx=0; jIdx<=$('#idhidShinseiCommentCount').val(); jIdx++){
			cfSetWeekdayName_ById('idSelShinseiYearFrom_' + jIdx, 'idSelShinseiMonthFrom_' + jIdx, 'idSelShinseiDayFrom_' + jIdx, 'fntShinseiYoubiFrom_' + jIdx);
			cfSetWeekdayName_ById('idSelShinseiYearTo_' + jIdx, 'idSelShinseiMonthTo_' + jIdx, 'idSelShinseiDayTo_' + jIdx, 'fntShinseiYoubiTo_' + jIdx);
		}
	}
}

//カレンダーの位置セット処理
//  タブレットの場合に設定
function asSetPositionCalenderForTablet(vObject){

	var jTop;

	if ( cfEqDeviceType(G_CON_DEVICE_PC)==false ){
	//タブレットの場合
		if ( $('body').scrollTop() > 0){
		//スクロール量が取得できる
			jTop = $('body').scrollTop()+10;

		}else{
		//スクロール量が取得できない
			var jBody = $('body').height();
			jTop = $(vObject).offset().top-100;
			if (jBody - jTop < $('#divCalender').height()){
				jTop = $('body').height() - $('#divCalender').height();
			}
		}
		$('#divCalender').css('top',jTop);
		$('#divCalender').css('left',200);
	}
}


//入力チェック
function afCheckShiftComment(){

var jIdx;

	for (jIdx=0; jIdx<=$('#idhidShinseiCommentCount').val(); jIdx++){
		if ( afCheckShiftCommentIndex(jIdx)==false ){return false;}
	}
	return true;

}

//入力チェック(件数ごと)
function afCheckShiftCommentIndex(vIndex){

//開始日終了日
	//妥当性チェック
	if ( cfValidateIsDate_ById('idSelShinseiYearFrom_' + vIndex, 'idSelShinseiMonthFrom_' + vIndex, 'idSelShinseiDayFrom_' + vIndex)==false ){return false;}
	if ( cfValidateIsDate_ById('idSelShinseiYearTo_' + vIndex, 'idSelShinseiMonthTo_' + vIndex, 'idSelShinseiDayTo_' + vIndex)==false ){return false;}

	//大小チェック
	if ( cfValidateDateCompare_ById('idSelShinseiYearFrom_' + vIndex, 'idSelShinseiMonthFrom_' + vIndex, 'idSelShinseiDayFrom_' + vIndex,
									'idSelShinseiYearTo_' + vIndex, 'idSelShinseiMonthTo_' + vIndex, 'idSelShinseiDayTo_' + vIndex)==false ){return false;}

//コメント
	//SQLチェック・必須チェック
	if ( cfValidateIsBlank_ById('idSelShinseiComment_' + vIndex, 'コメント')==false ){return false;}
	//桁数チェック	
	if ( cfValidateLength_ById('idSelShinseiComment_' + vIndex, 200)==false ){return false;}

	return true;
}

//削除ボタン押下処理
function asClickCommentDelete(vIdx){

	//確認メッセージ
	if (confirm(MSG_COMF004)==false){return false;}

	//処理実行
	asCommentLoadExecute('#divShinsei', '<%= P_CON_SHINSEI_SAKUJO %>', vIdx);

}


//Ajax入力チェック・保存ボタン・削除ボタン押下処理
function asCommentLoadExecute(vTarget, vPhase, vIdx){

	 //ボタン非表示

	//値の設定
	var jMotoDateFrom = '';
	if ($('input[name=selShinseiMotoFrom]').length){
		jMotoDateFrom = $('input[name=selShinseiMotoFrom]').val();
	}
	var jMotoDateTo = '';
	if ($('input[name=selShinseiMotoTo]').length){
		jMotoDateTo = $('input[name=selShinseiMotoTo]').val();
	}

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $(vTarget).load('shift_comment.asp'
	, {
	 processing  : vPhase
	//申請画面引継項目
	,hidPhase : afGetValue('idhidPhase')
	//入力した値
	,ShinseiShain     : $('[name=selShinseiShain]').val()			//社員CD
	,ShinseiDateFromY : $('select[name=selShinseiYearFrom]').val()	//日付From[yyyy]
	,ShinseiDateFromM : $('select[name=selShinseiMonthFrom]').val()	//日付From[mm]
	,ShinseiDateFromD : $('select[name=selShinseiDayFrom]').val()	//日付From[dd]
	,ShinseiDateToY   : $('select[name=selShinseiYearTo]').val()	//日付To[yyyy]
	,ShinseiDateToM   : $('select[name=selShinseiMonthTo]').val()	//日付To[mm]
	,ShinseiDateToD   : $('select[name=selShinseiDayTo]').val()		//日付To[dd]
	,ShinseiComment   : EscapeSJIS($('textarea[name=selShinseiComment]').val())//コメント
	//元の値
	,ShinseiMotoDateFrom : jMotoDateFrom	//日付From[yyyy/mm/dd]
	,ShinseiMotoDateTo   : jMotoDateTo		//日付To[yyyy/mm/dd]
	//選択した値(削除時)
	,ShinseiDelShain    : afGetValue('idSelShinseiShain_' + vIdx)	//社員CD
	,ShinseiDelDateFrom : afGetValue('idSelShinseiMotoFrom_' + vIdx)//日付From[yyyy/mm/dd]
	,ShinseiDelDateTo   : afGetValue('idSelShinseiMotoTo_' + vIdx)	//日付To[yyyy/mm/dd]
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
		}
	})
}


//-->
</script>
<%
End Sub
%>

<%
Sub asJavaScript_Shift_Comment_Check()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Shift_Comment_Check()
'*  機能概要　　: シフトコメント設定画面の入力チェックJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {


//読込処理↓↓↓↓↓↓↓↓↓↓↓↓

<%	If apintErrCd = 0 Then %>
	//エラー無し

		if ($('#idhidPhase').val()=='<%= P_CON_SHINSEI_NEW %>'){
			//新規登録
			if (confirm(MSG_COMF002)==false){return false;}
			asCommentLoadExecute('#divShinsei', '<%= P_CON_SHINSEI_TOUROKU %>', 0);
		}else{
			//更新処理
			if (confirm(MSG_COMF003)==false){return false;}
			asCommentLoadExecute('#divShinsei', '<%= P_CON_SHINSEI_KOUSHIN %>', 0);
		}

<%	ElseIf apintErrCd = P_CON_ERR_JUFUKU Then %>
	//重複エラー
		alert('重複する期間は入力できません。\n開始日:<%=apstrCommentJufukuDateFrom%>～終了日:<%=apstrCommentJufukuDateTo%>以外の日付を入力してください。');

<%	End If %>

//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


})



//-->
</script>
<%
End Sub
%>