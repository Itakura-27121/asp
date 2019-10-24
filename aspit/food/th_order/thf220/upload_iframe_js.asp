<!-- upload_iframe_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_UploadIframe()
'************************************************************************
'*  関数名      : asCreateJavascriptHtml_UploadIframe() 
'*  機能概要    : インラインフレーム用のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
<script type="text/javascript">
<!--
    var apfrmUploadLayerParameter;

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------
	$("#idMeisaiTestLayer img.img_button").click(function(){
		
		<%'全画像ボタンをdisabled化 %>
		$(".img_button").attr("disabled", "true");
		
		<%'name属性からどの画像ボタンが押下されたかを判断 %>
		var xName = $(this).attr("name");
		switch (xName) {
			<%'今回は特にボタンが無い %>
		}
		
		<%'全画像ボタンのDisabled解除 %>
		$(".img_button").removeAttr("disabled");
		
	})

    //送信ボタンクリック時処理
	$("#idSend").click(function(){
        //送信処理
        asSend();
	})

    //入力リセットボタンクリック時処理
	$("#idReset").click(function(){
		frmUploadLayer.reset();

        //クッキー取得
        asLoadCookie();
	})

	<%'閉じる前の確認要求(共通関数を上書き) %>
	cfConfirmClosePopup = function() {
		var xFlgModify = false;
		if ($("#selList_MeisaiTest").val() !== cfConfirmClosePopup.mySelList) {
			xFlgModify = true;
		}
		if ($("#txtTest_MeisaiTest").val() !== cfConfirmClosePopup.myTxtTest) {
			xFlgModify = true;
		}
		<% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
		if ($("#idKigyoSelector_MeisaiTest").val() !== cfConfirmClosePopup.myKigyo) {
			xFlgModify = true;
		}
		<% End If %>
		if (xFlgModify) {
			if (!confirm(MSG_COMF010)) {
				return false;
			}
		}
		cfConfirmClosePopup = function() {return true};
		return true;
	};
	cfConfirmClosePopup.mySelList = $("#selList_MeisaiTest").val();
	cfConfirmClosePopup.myTxtTest = $("#txtTest_MeisaiTest").val();
	<% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
	cfConfirmClosePopup.myKigyo = $("#idKigyoSelector_MeisaiTest").val();
	<% End If %>

    //クッキー取得
    asLoadCookie();
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

<%
'************************************************************************
'*  JS関数名    : asLoadCookie
'*  機能概要    : クッキー取得処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
function asLoadCookie(){
    //メール送信
    $("#idMailSend").attr("checked", 1 == [csLoadCookie("idMailSend", 1)]);
}

<%
'************************************************************************
'*  JS関数名    : asSend
'*  機能概要    : 送信処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*              : Rev 18.2.15  【保守対応】送信ボタン連打で複数回送信できる不具合を修正(help-2147) by 末永
'************************************************************************
%>
function asSend(){
    $("#divSend").hide();
    apfrmUploadLayerParameter = cfCreateParameterObj("frmUploadLayer");
    apfrmUploadLayerParameter.addCookieDef("idMailSend");

	//クッキー保存
	apfrmUploadLayerParameter.saveCookie();

    //入力チェック
	if (!afValidateInput()) {
	    $("#divSend").show();
        return false;
    }

    //アップロード処理
    asUpload();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力チェック
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
function afValidateInput(){

    //ブランクチェック
    if (!cfValidateIsBlank_jQueryObj($("#idFilePath"),'送信ファイル')) {
        return false;
    }

    //拡張子(csv)チェック
    var jExtension = $("#idFilePath").val().slice(-4);  //後ろから4文字取得
    jExtension = jExtension.toLowerCase();              //小文字に変換
    if (jExtension != '.csv') {
        //ファイル名が<***.csv>ではありません
        alert('<%=MSG_ERR056%>');
        return false;
    }

    //チェックOK
    return true;
}

<%
'************************************************************************
'*  JS関数名    : asUpload
'*  機能概要    : アップロード(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'************************************************************************
%>
function asUpload() {
    document.frmUploadLayer.submit();
    return;
}

<%
'************************************************************************
'*	JS関数名    : submitStop
'*	機能概要    : Enter、Backspaceによるsubmit制御
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'***************************************************f*********************
%>
function submitStop(e){
	return false;
}
// -->
</script>
<%end sub%>