<!-- common_js.asp -->
<%
'************************************************************************
'*  ファイル名　　: common_js.asp
'*  機能概要　　　: 共通JavaScript関数を作成
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　      : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
%>

<%
Sub asJavaScript_Common()
'************************************************************************
'*  関数名　　　: Sub asJavaScript_Common()
'*  機能概要　　: 共通のJavaScript作成
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.8.17 新規作成 by 神田
'*  　　　　      : Rev 15.8.20 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'************************************************************************
%>
<script Language="JavaScript">
<!--

//ID名から値を取得(オブジェクトの存在可否チェック有り)
function afGetValue(vId){

var jValue = '';

	if ($('#' + vId).length){
		jValue = $('#' + vId).val();
	}
	return jValue;
}

//全選択・全選択解除の関数
function asCheckChangeValue(vObjName, vFlag){

	var jIdx;

	if ( $('[name=' + vObjName + ']').length ){
		$('[name=' + vObjName + ']:enabled').attr('checked',vFlag);
	}
}


//カレンダークラスの変更
function asChangeCalenderClass(vFlag){

	if (vFlag==true){
		$('#divCalender').removeClass('PopupWrapperSecond');
		$('#divCalender').addClass('PopupWrapper');
	}else{
		$('#divCalender').removeClass('PopupWrapper');
		$('#divCalender').addClass('PopupWrapperSecond');
	}
}

//コマンド部画像の表示非表示処理
function asDisplayCommandImage(vFlag){

	if (vFlag){
	//表示する
		// 検索画像表示
		$("#imgSearch").show();
		// 新規登録画像表示
		$('#imgInsert').show();
		// 定期メール送信画像表示
		$('#imgAutoMailSend').show();
		// メール送信画像表示
		if ($('#btnSelectShinseiNone').length && $('#idhidShinseiNoneCount').length){
			$('#imgMailSend').show();
		}
	}else{
	//非表示にする
		$('#imgSearch').hide();
		$('#imgInsert').hide();
		$('#imgAutoMailSend').hide();
		$('#imgMailSend').hide();
	}
}


//Ajax終了処理
function asExecute_CallBack(text, status) {

	//Ajax用ｾｯｼｮﾝﾁｪｯｸ関数
	if (!csSessionCheck_Ajax(text)) {
		return false;
	}

	// Wait画像非表示
	$("#Ajax_divWait").hide();
	$("#Ajax_divWait_Second").hide();

	//コマンド画像の表示
	asDisplayCommandImage(true);

	//フラグのリセット
	$('#idhidReLoadFlag').val('');

	if (status == "success") {
		// 通信成功
		return true;
	} else if (status == "timeout") {
		// ﾀｲﾑｱｳﾄ
		asSetTimeOutHtml();
		return false;
	} else {
		// 通信失敗
		alert("非同期通信に失敗しました");
		return false;
	}
}

// ==========================================
// 機能概要: Ajaxﾀｲﾑｱｳﾄ時のｴﾗｰﾒｯｾｰｼﾞ表示
// ==========================================
function asSetTimeOutHtml(){
var jHtml = '';
	jHtml = jHtml + '<div id="divError" style="width:100%; min-height:200px; height: auto !important; height:200px;">'
	jHtml = jHtml + '<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">'
	jHtml = jHtml + '	<tr valign="center">'
	jHtml = jHtml + '		<td nowrap align="center">'
	jHtml = jHtml + '			<span class="color-red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></span>'
	jHtml = jHtml + '		</td>'
	jHtml = jHtml + '	</tr>'
	jHtml = jHtml + '</table>'
	jHtml = jHtml + '</div>'
	$("#divMeisai_jouken").html(jHtml);
	$("#divMeisai_meisai").html('');
}



//-->
</script>
<%
End Sub
%>