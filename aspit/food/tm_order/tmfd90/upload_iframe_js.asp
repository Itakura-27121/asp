<!-- upload_iframe_js.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateJavascriptHtml_UploadIframe_tmfd90()
'************************************************************************
'*  関数名      : asCreateJavascriptHtml_UploadIframe_tmfd90() 
'*  機能概要    : インラインフレーム用のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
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
    $("#idImgSend_upload").click(function(){
        //送信処理
        asSendUploadIframe();
    })

    //入力リセットボタンクリック時処理
    $("#idImgReset_upload").click(function(){
        frmUploadLayer.reset();

    })


})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>



<%
'************************************************************************
'*  JS関数名    : asSendUploadIframe
'*  機能概要    : 送信処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function asSendUploadIframe(){

    //入力チェック
    if (!afValidateInput()) {
        return false;
    }

    //アップロード処理
    asUploadJishaKanriCodeCsv();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力チェック
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198）新規作成 by 村山
'************************************************************************
%>
function afValidateInput(){

    //ブランクチェック
    if (!cfValidateIsBlank_jQueryObj($("#idFilePath"),'送信ファイル')) {
        return false;
    }

    var xList = $("#idFilePath").val().split("\\");
    if (xList[xList.length - 1] !== "<%=P_CON_UPLOAD_FILENAME%>") {
        alert("ファイル名が<<%=P_CON_UPLOAD_FILENAME%>>ではありません");
        return false;
    }

    return true;


    
}

<%
'************************************************************************
'*  JS関数名    : asUploadJishaKanriCodeCsv
'*  機能概要    : アップロード(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'************************************************************************
%>
function asUploadJishaKanriCodeCsv() {
    document.frmUploadLayer.submit();
    return;
}

<%
'************************************************************************
'*  JS関数名    : submitStop
'*  機能概要    : Enter、Backspaceによるsubmit制御
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 16.1.12 No.15_041 メニューマスタアップロード機能統合 by 佐藤
'***************************************************f*********************
%>
function submitStop(e){
    return false;
}
// -->
</script>
<%end sub%>