<!-- command_js.asp -->
<%
'************************************************************************
'*  ファイル名  : command_js.asp
'*  機能概要    : コマンドボタンJavaScript関数を作成
'*  備考        :
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 12.11.19 iOS6,Android4対応 by 高木
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
%>

<%
Sub asJavaScript_Command()
'************************************************************************
'*  関数名      : Sub asJavaScript_Command()
'*  機能概要    : コマンド画面のJavaScript作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 12.8.17 新規作成 by 神田
'*              : Rev 12.11.19 iOS6,Android4対応 by 高木
'*              : Rev 21.7.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 21.10.13 No.243 勤怠シフトアプリの開発 アプリ通知対応 by 吉村
'************************************************************************
%>
<script Language="JavaScript">
<!--

/** 画面ロード時 **/
$(function () {

	//シフト入力から遷移時は、検索実行処理を行う
	if ( String($('#idhidBackFlag_tef06').val()) == 'True' ){
		$('#divMeisaiJouken').width('100%');
		//処理実行
		asLoadExecute("#divMeisaiJouken",<%= P_CON_PHASE_SEARCH %>);
	}

	//------------------------------------------------
	// 検索実行押下時処理
	//------------------------------------------------
	$("#imgSearch").click(function () {

		//入力チェック
		if ( afKensakuCheck()==false ){return false;}
		//店舗CD入力チェック
		if ( afCheckCommentType()==false ){return false;}

		//Cookie保存
		asSaveCookieData();

		//検索条件保存
		asSetToHiddenFromKensaku();

		//明細画面のリセット
		$('#divMeisai').html('');
		//従業員名称のリセット
		$('#idSyainNm').html('');
		//処理実行
		asLoadExecute("#divMeisaiJouken",<%= P_CON_PHASE_SEARCH %>);
	});

	//------------------------------------------------
	// 新規登録押下時処理
	//------------------------------------------------
	$("#imgInsert").click(function () {

		switch ($('input[name=rdoOutputType]:checked').val()){
			case '1':
			//申請状況を確認
				alert('出力条件が"申請状況を確認"の場合は、新規登録出来ません。');
				return false;
				break;
		}

		//入力チェック
		if ( afKensakuCheck()==false ){return false;}
		//店舗CD入力チェック
		if ( afCheckCommentType()==false ){return false;}

		//検索条件保存
		asSetToHiddenFromKensaku();

		switch ($('input[name=rdoOutputType]:checked').val()){
			case '2':
			//申請内容を確認
				$('#divShinsei').width(600);
				asLinkLoadExecute('shift_shinsei.asp', '<%= P_CON_SHINSEI_NEW %>', 0);
				break;

			case '3':
			//コメント
				$('#divShinsei').width(800);
				asLinkLoadExecute('shift_comment.asp', '<%= P_CON_SHINSEI_NEW %>', 0);
				break;
		}

	});


	//------------------------------------------------
	// 定期メール送信押下時処理
	//------------------------------------------------
	$("#imgAutoMailSend").click(function () {

		//入力チェック
		if ( afKensakuCheck()==false ){return false;}

		//検索条件保存
		asSetToHiddenFromKensaku();
		$('#idhidOutputType').val('1');		//出力条件[1:申請状況を確認/2:申請内容を確認/3:コメント]
		$('#idhidShinseiData').val('3');	//申請データ[1:有/2:無/3:全て]
		$('#idhidKinmuKeitai').val('3');	//勤務形態[1:出勤/2:休暇/3:全て]
		$('#idhidCommentInput').val('3');	//コメント入力[1:有/2:無/3:全て]
		$('#idhidDisplayOrder').val('1');	//出力単位ラジオ[1:従業員/2:年月日]
		$('#idhidDisplayPage').val('');		//出力単位チェック[1:選択した出力単位で改頁する]

		//明細画面のリセット
		$('#divMeisaiJouken').html('');
		//明細画面のリセット
		$('#divMeisai').html('');
		//従業員名称のリセット
		$('#idSyainNm').html('');
		//処理実行
		asLoadExecute("#divMeisai",<%= P_CON_PHASE_MAILSEND %>);
	});

	//------------------------------------------------
	// メール送信押下時処理
	//------------------------------------------------
	$("#imgMailSend").click(function () {

		//入力チェック
		if (afCheckMailSendCheckBox()==false){return false;}

		 //ボタン非表示
		asDisplayCommandImage(false);

		//画面サイズを設定
		$('#divMail').width(600);

		//メール送信画面を表示
		asMailDisplayLoadExecute('#divMail', '<%= P_CON_MAIL_SEND_INPUT %>');
	});

})


//=================================================
// 検索処理
//=================================================
function asLoadExecute(vTarget, vPhase){

	 //ボタン非表示
	asDisplayCommandImage(false);
	//検索画面非表示
	if ($('#divKensakuFrame').is(':visible')){
		$('#imgSearchLayer').click();
	}
	//PDF画面の非表示
	$('#divMeisaiForPDF').hide();

	//明細条件情報
	var jMeisaiJouken = afGetValue('idSelMeisaiJouken');

	//明細画面のリセット
	$(vTarget).html('');
	if (vTarget=='#divMeisaiJouken'){
		$('#divMeisai').html('');
	}
	//明細条件の非表示
	if ($('#idhidOutputType').val()=='1'){
		//申請確認画面の場合は非表示にする(データ無しの対応のため)
		$('#divMeisaiJouken').hide();
	}else{
		$('#divMeisaiJouken').show();
	}


	//再画面表示の場合、明細条件情報を保持する
	if ($('#idhidReLoadFlag').val()!=''){
	}else{
		jMeisaiJouken = afGetValue('idSelMeisaiJouken');
	}


	//Wait画像表示
	$("#Ajax_divWait").show();

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $(vTarget).load("meisai.asp"
	, {
	 processing   : vPhase
	,hidShinseiType : $('#idhidShinseiType').val()	//[0:単日ｺﾒﾝﾄ/1:範囲ｺﾒﾝﾄ]
	,hidOutputType     : $('#idhidOutputType').val()	//出力条件[1:申請状況を確認/2:申請内容を確認/3:コメント]
	,hidKensakuJouken  : $('#idhidKensakuJouken').val()	//検索条件[1:年月日/2:月度]
	,hidSelDateGatsudo : $('#idhidSelDateGatsudo').val()//月度[yyyy/mm]
	,hidSelDateFrom    : $('#idhidSelDateFrom').val()	//年月日From[yyyy/mm/dd]
	,hidSelDateTo      : $('#idhidSelDateTo').val()		//年月日To[yyyy/mm/dd]
	,hidShinseiData    : $('#idhidShinseiData').val()	//申請データ[1:有/2:無/3:全て]
	,hidselTenpo       : $('#idhidselTenpo').val()		//検索店舗INDEX
	,hidselBusho       : $('#idhidselBusho').val()		//部署CD
	,hidKinmuKeitai    : $('#idhidKinmuKeitai').val()	//勤務形態[1:出勤/2:休暇/3:全て]
	,hidJugyouinKubun  : $('#idhidJugyouinKubun').val()	//従業員区分[1:社員/2:PA/3:全員]
	,hidShainCode      : $('#idhidShainCode').val()		//従業員CD
	,hidCommentInput   : $('#idhidCommentInput').val()	//コメント入力[1:有/2:無/3:全て]
	,hidDisplayOrder   : $('#idhidDisplayOrder').val()	//出力単位ラジオ[1:従業員/2:年月日]
	,hidDisplayPage    : $('#idhidDisplayPage').val()	//出力単位チェック[1:選択した出力単位で改頁する]
	,SelKigyo          : $('#idSelKigyo').val()
	,hidBackFlag_tef06 : $('#idhidBackFlag_tef06').val()	//シフト入力遷移フラグ[True:遷移している]
    ,hidUseAppApply    : $('#idhidUseAppApply').val()   //アプリ申請機能の利用企業の場合にTrue
	//明細部引継
	,hidKensakuTenpoCode : afGetValue('idhidKensakuTenpoCode')	//検索店舗CD
	,hidDateSpanFrom     : afGetValue('idhidDateSpanFrom')		//対象年月日範囲(From)
	,hidDateSpanTo       : afGetValue('idhidDateSpanTo')		//対象年月日範囲(To)
	,hidCreateDate       : afGetValue('idhidCreateDate')		//作成日時
	,hidSelMeisaiJouken  : jMeisaiJouken						//選択した明細条件情報
	//確認画面⇒明細画面
	,hidClickShainCode   : afGetValue('idhidClickShainCode')	//選択社員CD
	//帳票用Cookie項目
	,hidPage : csGetCookie('hidPage')
	,hidDate : csGetCookie('hidDate')
	,hidTime : csGetCookie('hidTime')
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
			if ($('#idDivMeisaiFrame').length){
				//ボタン表示
				asSetVisibleMeisaiButton(true);
				asSetEnabledPrevNextButton();
			}
		}
	})

}

//=================================================
// 新規登録 および リンク押下(共通)処理
//=================================================
function asLinkLoadExecute(vFileName, vPhase, vIdx){

	 //ボタン非表示
	asDisplayCommandImage(false);
	//画面のリセット
	$('#divShinsei').html('');

	//Wait画像表示
	$("#Ajax_divWait").show();

	//コメント
	var jComment = '';
	if ($('#idhidShinseiComment_' + vIdx).length){
		jComment = $('#idhidShinseiComment_' + vIdx).val();
	}

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $('#divShinsei').load(vFileName
	, {
	 processing  : vPhase
	,hidShinseiType    : $('#idhidShinseiType').val()	//[0:単日ｺﾒﾝﾄ/1:範囲ｺﾒﾝﾄ]
	//検索部項目
	,hidKensakuJouken  : $('#idhidKensakuJouken').val()	//検索条件[1:年月日/2:月度]
	,hidSelDateGatsudo : $('#idhidSelDateGatsudo').val()//月度[yyyy/mm]
	,hidSelDateFrom    : $('#idhidSelDateFrom').val()	//年月日From[yyyy/mm/dd]
	,hidSelDateTo      : $('#idhidSelDateTo').val()		//年月日To[yyyy/mm/dd]
	,hidselTenpo       : $('#idhidselTenpo').val()		//検索店舗INDEX
	,hidselBusho       : $('#idhidselBusho').val()		//部署CD
	,hidJugyouinKubun  : $('#idhidJugyouinKubun').val()	//従業員区分[1:社員/2:PA/3:全員]
	,hidShainCode      : $('#idhidShainCode').val()		//従業員CD
	//明細部項目
	,hidKensakuTenpoCode : afGetValue('idhidKensakuTenpoCode')	//検索店舗CD
	,hidDateSpanFrom : afGetValue('idhidDateSpanFrom')		//対象年月日範囲(From)
	,hidDateSpanTo   : afGetValue('idhidDateSpanTo')		//対象年月日範囲(To)
	//明細部項目(各社員データ)
	,hidShinseiDate    : afGetValue('idhidShinseiDate_' + vIdx)
	,hidShinseiShukkin : afGetValue('idhidShinseiShukkin_' + vIdx)
	,hidShinseiTaikin  : afGetValue('idhidShinseiTaikin_' + vIdx)
	,hidShinseiShain   : afGetValue('idhidShinseiShain_' + vIdx)
	,hidShinseiShainNm : EscapeSJIS(afGetValue('idhidShinseiShainNm_' + vIdx))
	,hidShinseiKinmu   : afGetValue('idhidShinseiKinmu_' + vIdx)
	,hidShinseiTenpo   : afGetValue('idhidShinseiTenpo_' + vIdx)
	,hidShinseiBusho   : afGetValue('idhidShinseiBusho_' + vIdx)
	,hidShinseiComment : EscapeSJIS(jComment)
	,hidShinseiDateFrom : afGetValue('idhidshinseiDateFrom_' + vIdx)
	,hidShinseiDateTo   : afGetValue('idhidshinseiDateTo_' + vIdx)
	,hidShinseiShukkinOKFlg : afGetValue('idhidShinseiShukkinOKFlg_' + vIdx)
	}
	, function(text, status) {
		if (asExecute_CallBack(text, status)==true){

			if ( cfEqDeviceType(G_CON_DEVICE_PC)==true ){
			//PCの場合
				cfOpenPopup('divShinsei');
			}else{
			//タブレットの場合
				//Android2.x 対応
				if (vPhase=='<%= P_CON_SHINSEI_NEW %>'){
					agOpenPopupHideIdName = 'divKensakuMeisai';
				}else{
					agOpenPopupHideIdName = 'divMeisai';
				}
				if ( $('body').scrollTop() > 0 || vPhase=='<%=P_CON_SHINSEI_NEW%>'){
				//スクロール量が取得できる or 新規登録時
					cfOpenPopup('divShinsei');
				}else{
				//スクロール量が取得できない
					var jBody = $('body').height();
					var jWindow = 400;
					var jTop = $('#idAHref_' + vIdx).position().top-40;
					if (jBody - jTop < jWindow){
						jTop = jBody - jWindow;
					}
					cfOpenPopup('divShinsei', jTop);
				}
			}
		}
	})
}


//メール送信の入力チェック
function afCheckMailSendCheckBox(){

	if ($('input[name=chkMailSend]').length){
		if ($('input[name=chkMailSend]:checked').length){
			//チェックされているものが存在
			return true;
		}
	}
	alert('送信対象がありません。');
	return false;
}

//=================================================
// メール送信画面表示処理
//=================================================
function asMailDisplayLoadExecute(vTarget, vPhase){

	//値セット
	var jCheckShain = $('input[name=chkMailSend]').map(function(){
														if ($(this).attr('checked')){
															return $(this).val();
														}else{
															return '';
														}
														}).get().join(',');
	var jhidShain   = $('input[name=hidChkMailSendShainCD]').map(function(){ return $(this).val(); }).get().join(',');
	var jAddress = afGetValue('idTxtSourceAddress');
	var jText    = afGetValue('idTxtSendMailText');
	var jWeek    = afGetValue('idSelMailWeek');
	var jTime    = afGetValue('idSelMailTime');
	var jCheckDate = '';
	if ($('input[name=chkSendDate]').length){
		jCheckDate = $('input[name=chkSendDate]').map(function(){
														if ($(this).attr('checked')){
															return $(this).val();
														}else{
															return '';
														}
														}).get().join(',');
	}

	//画面のリセット
	$(vTarget).html('');

	//Wait画像表示
	if ($("#Ajax_divWait_Second").length){
		$('#divMail').height(200);
	}
	$("#Ajax_divWait_Second").show();

	// Ajax処理実行  timeoutの設定は3分
	$.ajaxSetup({ timeout: 180000, type: "GET" });

	 //Ajax処理
	 $(vTarget).load('mail_send.asp'
	, {
	 processing  : vPhase
	//検索画面の引継
	,selTenpo    : $('#idhidselTenpo').val()	//検索店舗INDEX
	//明細画面の引継
	,chkMailSend    : jCheckShain	//チェックの値
	,hidMailShain   : jhidShain		//全社員CD
	,hidSelDateGatsudo : $('#hidSelDateGatsudo').val()//月度[yyyy/mm]
	,hidSelDateFrom : $('#hidDate_F').val()	//年月日From[yyyy/mm/dd]
	,hidSelDateTo   : $('#hidDate_T').val()	//年月日To[yyyy/mm/dd]
    ,hidUseAppApply : $('#idhidUseAppApply').val()  //アプリ申請機能の利用企業の場合にTrue
	//メール画面の引継
	,TxtSourceAddress : jAddress			//ﾒｰﾙｱﾄﾞﾚｽ
	,TxtSendMailText  : EscapeSJIS(jText)	//ﾒｰﾙ本文
	,chkSendDate      : jCheckDate			//送信日付
	,SelMailWeek      : jWeek				 //送信曜日
	,SelMailTime      : jTime				//送信時間
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)==true){
			//Android2.x 対応
			agOpenPopupHideIdName = 'idDivMain';
			//レイヤ表示
			cfOpenPopup('divMail',10);
			//レイヤ背景高さが低くなるバグ修正
			$('#divMail').height('auto');
		}
	})
}



//-->
</script>
<%
End Sub
%>