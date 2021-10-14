<!-- mail_js.asp -->
<%
'************************************************************************
'*	ファイル名　: mail_js.asp
'*  機能概要　　: メール送信画面のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.9.14 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_MailSend()
'************************************************************************
'*  関数名　　: Sub asJavaScript_MailSend()
'*  機能概要　: メール送信画面のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.14 新規作成 by 神田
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

	//ﾘｾｯﾄ処理
	$('#imgSubMailClear').click(function (){
		document.frmMailSend.reset();
	});

	//前回本文コピーボタン押下時処理
	$("#imgSubZenkaiCopy").click(function () {
		if (confirm('送信メール本文に、前回メール本文をコピーしてよろしいですか？')==false){return false;}
		$('#idTxtSendMailText').val($('#idTxtSendMailBack').val());
	});

	//送信処理
	$('#imgSubMailSend').click(function (){
		//入力チェック
		if (afCheckMailSend()==false){return false;}

		//実行処理
		asMailExecute();
	});


	//検索ﾎﾞﾀﾝ・メール送信ﾎﾞﾀﾝ・戻るﾎﾞﾀﾝ表示
	$('#imgSearch').show();
	$('#imgMailSend').show();
	$('#imgBackToPreURL').show();

})


//入力チェック処理
function afCheckMailSend(){

//アドレス
	//全角を半角へ
	cfConvertToHankaku_ById('idTxtSourceAddress');
	//英数値チェック(かつ必須チェック)
	if ( cfValidateIsSyokuzaiCd_ById('idTxtSourceAddress','送信元アドレス',false)==false ){return false;}
	//文字数チェック
	if ( cfValidateLength_ById('idTxtSourceAddress',50)==false ){return false;}
	//アドレス妥当性チェック
	if ( cfValidateIsMailAddress_ById('idTxtSourceAddress','送信元アドレス')==false ){
		$('#idTxtSourceAddress').focus();
		return false;
	}

//メール本文
	//SQLチェック
	cfValidateSQL_ById('idTxtSendMailText');
	//桁数チェック	
	if ( cfValidateLength_ById('idTxtSendMailText', 500)==false ){return false;}
	//必須チェック
	if ( $('#idTxtSendMailText').val()=='' ){
		alert('メール本文を入力してください。');
		$('#idTxtSendMailText').focus();
		return false;
	}
}

//送信実行処理
function asMailExecute(){

	if (confirm('送信してよろしいですか？')==false){
		return false;
	}

	//チェックした社員CDをセット
	var jCheckShain = $('input[name=chkMailSend]:checked').map(function(){return $(this).val();}).get().join(',');

	// 送信ボタン非表示
	$('#imgSubMailSend').hide();
	// Wait画像表示
	$("#Ajax_divWait_Second").show();

	 //Ajax処理
	 $("#divMailSend").load("../tef060/mail.asp"
	, {
	 hidPhase         : '1'	//フェーズ
	,selKigyo         : document.frmMailList.selKigyo.value			//選択企業CD
	,selShain         : jCheckShain									//選択社員CD
	,TxtSourceAddress : $('#idTxtSourceAddress').val()				//ﾒｰﾙｱﾄﾞﾚｽ
	,TxtSendMailText  : EscapeSJIS($('#idTxtSendMailText').val())	//ﾒｰﾙ本文
	,hidDateFrom      : document.frmMailList.hidDateFrom.value		//対象日付(from)
	,hidDateTo        : document.frmMailList.hidDateTo.value		//対象日付(to)
    ,hidUseAppApply   : document.frmSearch.hidUseAppApply.value     //アプリ申請機能の利用企業の場合に1

//	,hidMailKigyoCd : $('input[name=hidMailKigyoCd]').val()
//	,hidMailShainCd : $('input[name=hidMailShainCd]').val()
//	,hidMailDate    : $('input[name=hidMailDate]').val()
//	,hidMailTenpoCd : $('input[name=hidMailTenpoCd]').val()
//	,txtMailAddress : $('input[name=txtMailAddress]').val()
//	,chkMailSend    : $('input[name=chkMailSend]').val()
	}
	, function(text, status) {
	    if (asExecute_CallBack(text, status)){
			//処理正常
		}
	})
}


//-->
</script>
<%
End Sub
%>