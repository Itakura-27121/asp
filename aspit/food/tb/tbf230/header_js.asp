<!-- header_js.asp -->
<%
'************************************************************************
'*	ファイル名　: header_js.asp
'*  機能概要　　: ヘッダー部のJavaScript関数
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>

<%
Sub asJavaScript_Header()
'************************************************************************
'*  関数名　　: Sub asJavaScript_Header()
'*  機能概要　: ヘッダー部のJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

//読込処理
$(function () {

	//コマンド部を隠すボタン押下処理
	$('#IDimgHeaderCommandSwitch').click(function (){
		asSwitchHeaderCommandDisplay();
		
		//スクロール再セット
		asTableScrollSet();
	});


	//画面再表示押下処理
	$('#imgDisplayReload').click(function (){
		document.frmReload.submit();
	});

	//ログオフ押下処理
	$('#imgLogoff').click(function (){

		//確認メッセージ1
		if (confirm(cfReplaceMessage(MSG_COMF001, 'タイムレコーダー'))==false){return false;}

		//確認メッセージ2
		if (confirm('タイムレコーダーを終了します。' + '\n' + 
					'次回ご利用はASPITログオン画面よりログオン処理を行うか、' + '\n' + 
					'現在起動中のメニューより当画面を選択してください。')==false){return false;}

		//クッキー削除(※クッキー値に""を入れる)
		csSetCookie('CookieTimeRecorderId', '');

		//引継ぎ情報
		document.frmLogoff.hidKigyoCode.value = document.frmMain.hidKigyoCode.value	//企業CD
		document.frmLogoff.hidTenpoCode.value = document.frmMain.hidTenpoCode.value	//店舗CD
		document.frmLogoff.hidCookieId.value  = document.frmMain.hidCookieId.value	//クッキーID情報
		document.frmLogoff.hidPhase.value     = 1;	//フェーズ

		//更新処理
		document.frmLogoff.submit();
	});


	//終了押下処理
	$('#imgEnd').click(function (){

		if (confirm('ログイン情報を保持し、タイムレコーダーを終了します。' + '\n' + 
					'次回は当画面のURL直接起動にてご利用いただけます。')==false){return false;}

		//引継ぎ情報
		document.frmLogoff.hidPhase.value = 0;	//フェーズ

		//更新処理
		document.frmLogoff.submit();
	});

})


//ヘッダーコマンド部の表示・非表示処理
function asSwitchHeaderCommandDisplay(){

	if ($('#divHeaderCommand').css('display')=='none'){
		//表示させる
		asSetHeaderCommandDisplay(true);
	}else{
		//非表示にする
		asSetHeaderCommandDisplay(false);
	}
}

//ヘッダーコマンド部の表示・非表示処理
function asSetHeaderCommandDisplay(vFlg){

	if (vFlg == true){
		$('#divHeaderCommand').show();
		//画像はCLOSEの画像に
		document.imgHeaderCommandSwitch.src = '<%=G_CON_IMG_BTN_PORTAL_TOGGLE_UP%>'
		document.imgHeaderCommandSwitch.alt = '画面上部を隠す'
	}else{
		$('#divHeaderCommand').hide();
		//画像はOPENの画像に
		document.imgHeaderCommandSwitch.src = '<%=G_CON_IMG_BTN_PORTAL_TOGGLE_DW%>'
		document.imgHeaderCommandSwitch.alt = '画面上部を表示'
	}
}

//-->
</script>
<%
End Sub
%>