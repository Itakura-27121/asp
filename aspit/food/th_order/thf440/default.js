history.forward();
_.mixin(_.str.exports());

// Ajaxエンコーディング用Javascriptの読み込み
$(function(){
    var script_tag     = document.createElement("script");
    script_tag.type    = "text/javascript";
    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
    $("body").append(script_tag);
});
// moment.jsに日本語の曜日を設定
moment.lang("ja", {
    weekdays: ["日曜日","月曜日","火曜日","水曜日","木曜日","金曜日","土曜日"],
    weekdaysShort: ["日","月","火","水","木","金","土"]
});

/*
'************************************************************************
'*  JS関数名    : asShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function asShowLayer(vLayerId) {
    cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}
/*
'************************************************************************
'*  JS関数名    : asShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : ----------
'************************************************************************
*/
function asShowMessage(vMessage) {
    $("#spanJyokenMessage").html(vMessage);
    $("#idCommonMessageBlock").show();
    afAjaxWaitHide();
}
/*
'************************************************************************
'*  JS関数名    : asHideMessage
'*  機能概要    : メッセージを非表示にする
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function asHideMessage() {
    $("#spanJyokenMessage").html("");
    $("#idCommonMessageBlock").hide();
}
/*
'************************************************************************
'*  JS関数名    : asShowMessage_FileChk
'*  機能概要    : 指定メッセージを表示する(ファイルチェック結果)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : ----------
'************************************************************************
*/
function asShowMessage_FileChk(vMessage) {
    $("#spanFileCheckMessage").html(vMessage);
    $("#idFileCheckMessageBlock").show();
    afAjaxWaitHide();
}
/*
'************************************************************************
'*  JS関数名    : asHideMessage
'*  機能概要    : メッセージを非表示にする(ファイルチェック結果)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function asHideMessage_FileChk() {
    $("#spanFileCheckMessage").html("");
    $("#idFileCheckMessageBlock").hide();
}
/*
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : メッセージ表示部を非表示に
'*  更新履歴    : ----------
'************************************************************************
*/
function afAjaxWaitShow() {
    $("#imgAjaxWait").show();
    $("#idAjaxWaitBlock").width($(document).width())
                         .height($(document).height())
                         .show();
    $("#idCommonMessageBlock").hide();
}
/*
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function afAjaxWaitHide() {
    $("#imgAjaxWait").hide();
    $("#idAjaxWaitBlock").hide();
}
/*
'************************************************************************
'*  JS関数名    : asDebugShowMap
'*  機能概要    : 連想配列の中身をalert表示する(agblnDebugMode=True時のみ)
'*  引数        : vMap : 連想配列
'*              : vTitle : タイトル(任意)
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function asDebugShowMap(vMap, vTitle) {
    if (agblnDebugMode) {
        var xKey;
        var xMsg = cfNullToDefault(vTitle, "") +  "\n{\n  ";
        var xFlg = true;
        for (xKey in vMap) {
            if (xFlg) {
                xMsg += xKey + " : " + vMap[xKey]
                xFlg = false;
            } else {
                xMsg += "\n, " + xKey + " : " + vMap[xKey]
            }
        }
        xMsg += "\n}"
        if (xMsg) {
            alert(xMsg);
        }
    }
    asConsoleLog(vMap, vTitle)
}
/*
'************************************************************************
'*  JS関数名    : asConsoleLog
'*  機能概要    : F12開発者ツールのコンソールにログを出力する
'*  引数        : vObj   : メッセージ
'*              : vTitle : タイトル(任意)
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
*/
function asConsoleLog(vObj, vTitle) {
    if (window.console) {
        if (window.console.log) {
            var xTime = "[" + (+new Date()) + "]";
            if (vTitle) {
                window.console.log(xTime, vTitle, vObj);
            } else {
                window.console.log(xTime, vObj);
            }
        }
    }
}
