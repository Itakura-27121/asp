<!-- mail_send_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: mail_send_js.asp
'*  機能概要　　　: メール送信画面JavaScript関数
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.17 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_MailSend()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_MailSend()
'*  機能概要　　: メール送信画面のJavaScript作成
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


//読込処理↑↑↑↑↑↑↑↑↑↑↑↑


	//------------------------------------------------
	// 閉じる押下時処理
	//------------------------------------------------
	$('.PopupCloser').click(function(){
	    cfClosePopup();
	})


	//------------------------------------------------
	// リセット押下時処理
	//------------------------------------------------
	$("#imgSubMailReset").click(function () {
		//リセット処理
		document.frmMailSend.reset();
	});


	//------------------------------------------------
	// 送信押下時処理
	//------------------------------------------------
	$("#imgSubSend").click(function () {

		//入力チェック
		if (afCheckMailSendInput()==false){return false;}

		//確認メッセージ
		if (confirm('送信してよろしいですか？')==false){return false;}

		//処理実行
		asMailDisplayLoadExecute('#divMailSendMeisai', '<%= P_CON_MAIL_SEND %>');
		window.scroll(0,0);
	});


	//------------------------------------------------
	// 保存押下時処理
	//------------------------------------------------
	$("#imgSubMailSave").click(function () {

		//入力チェック
		if (afCheckMailSendInput()==false){return false;}

		//確認メッセージ「更新してよろしいですか？」
		if (confirm(MSG_COMF003)==false){return false;}

		//処理実行
		asMailDisplayLoadExecute('#divMailSendMeisai', '<%= P_CON_MAIL_SAVE %>');
		window.scroll(0,0);
	});


	//------------------------------------------------
	// 定型文コピーボタン押下時処理
	//------------------------------------------------
	$("#imgSubTeikeiCopy").click(function () {

		if (confirm('送信メール本文に、定型文をコピーしてよろしいですか？')==false){return false;}
		$('#idTxtSendMailText').val($('#idTxtSendMailTeikei').val());
	});

	//------------------------------------------------
	// 前回本文コピーボタン押下時処理
	//------------------------------------------------
	$("#imgSubZenkaiCopy").click(function () {

		if (confirm('送信メール本文に、前回メール本文をコピーしてよろしいですか？')==false){return false;}
		$('#idTxtSendMailText').val($('#idTxtSendMailBack').val());
	});


})


//入力チェック
function afCheckMailSendInput(){

//送信日時・送信曜日
	//必須チェック
	var jDateFlag = true;	//[true:OK false:NG]
	var jWeekFlag = true;	//[true:OK false:NG]
	var jTimeFlag = true;	//[true:必須チェック無し false:必須チェック有]
	if ($('input[name=chkSendDate]').length){
		if ($('input[name=chkSendDate]:checked').length==0){
			jDateFlag = false;
		}
	}
	if ($('#idSelMailWeek').length){
		if ($('#idSelMailWeek').val()=='0'){
			jWeekFlag = false;
		}
	}
	if ($('#idSelMailTime').length){
		if ($('#idSelMailTime').val()!='99:99'){
			jTimeFlag = false;
		}
	}
	if (jDateFlag==false && jWeekFlag==false && jTimeFlag==false){
		alert('送信日付または送信曜日を選択してください。');
		return false;
	}


	if ($('#idSelMailTime').length==0){
		jTimeFlag = false
	}

//アドレス
	//全角を半角へ
	cfConvertToHankaku_ById('idTxtSourceAddress');
	//英数値チェック(かつ必須チェック)
	if ( cfValidateIsSyokuzaiCd_ById('idTxtSourceAddress','送信元アドレス',jTimeFlag)==false ){return false;}
	//文字数チェック
	if ( cfValidateLength_ById('idTxtSourceAddress',50)==false ){return false;}
	//アドレス妥当性チェック
	if ($('#idTxtSourceAddress').val()!=''){
		if ( cfValidateIsMailAddress_ById('idTxtSourceAddress','送信元アドレス')==false ){
			$('#idTxtSourceAddress').focus();
			return false;
		}
	}

//メール本文
	//SQLチェック
	cfValidateSQL_ById('idTxtSendMailText');
	//桁数チェック	
	if ( cfValidateLength_ById('idTxtSendMailText', 500)==false ){return false;}
	//必須チェック
	if (jTimeFlag==false){
		if ( $('#idTxtSendMailText').val()=='' ){
			alert('メール本文を入力してください。');
			$('#idTxtSendMailText').focus();
			return false;
		}
	}

	return true;
}


//-->
</script>
<%
End Sub
%>
