<!-- upload_iframe_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_UploadIframe()
'************************************************************************
'*  関数名      : asCreateJavascriptHtml_UploadIframe() 
'*  機能概要    : インラインフレーム用のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){
	//---------------------------------------------------
	// 画像ボタン押下イベントに処理をバインド
	//---------------------------------------------------

    //送信ボタンクリック時処理
	$("#idSend").click(function(){
	    //送信処理
        asSend();
	})

    //入力リセットボタンクリック時処理
	$("#idReset").click(function(){
		frmUploadLayer.reset();

	})


})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>



<%
'************************************************************************
'*  JS関数名    : asSend
'*  機能概要    : 送信処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
function asSend(){

    //入力チェック
    if (!afValidateInput()) {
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
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
function afValidateInput(){
    var apFile;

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

    // ファイル名パス名を'\'で分割して取得
    apFile = $("#idFilePath").val();
    apTemp = apFile.split('\\');

    // 取得できた配列の要素数を取得
    apCount = apTemp.length - 1;

    if (apCount==0) {
        alert("パスを指定してください");
        return false;
    }

    return true;
}

<%
'************************************************************************
'*  JS関数名    : asUpload
'*  機能概要    : アップロード(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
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
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'***************************************************f*********************
%>
function submitStop(e){
	return false;
}
// -->
</script>
<%end sub%>