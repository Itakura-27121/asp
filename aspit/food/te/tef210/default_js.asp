<!-- default_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Default()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Default()
'*  機能概要    : 必要なJavascriptの読込制御
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*  更新履歴    : Rev 15.9.03  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
    
    '--------------------------------------------------
    ' 全機能共通JS
    '--------------------------------------------------
    Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
    'IE=Edge対応したら、underscore.js・moment.jsの読込はcsIncludeCommonJavaScriptHtml()に任せる'
%>
<script type="text/javascript" src="../../../food/common/javascript/underscore-1.6.0.min.js"></script>
<script type="text/javascript" src="../../../food/common/javascript/moment.min.2.5.1.js"></script>
<script type="text/javascript">
<!--
history.forward();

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

// -->
</script>

<%
    '--------------------------------------------------
    ' プログラム共通JS
    ' (必要な関数を追加・削除してください)
    '--------------------------------------------------
    
    'デバッグモード向け共通処理呼出
    Call csWriteJavaScriptDebugInformation(apblnConst_DebugMode, apDebugInformation)
%>
<script type="text/javascript">
<!--
<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 タブレットの場合、中央表示するように朱末井 by 吉村
'************************************************************************
%>
function afShowLayer(vLayerId) {
    cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
    if (cfEqDeviceType(G_CON_DEVICE_TABLET)) {
        asCenteringLayer(vLayerId);
    }
}
<%
'************************************************************************
'*  JS関数名    : asCenteringLayer
'*  機能概要    : レイヤーを中央配置する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 15.1.15  No.14_003 勤怠シフト改修５次 タブレットの場合、中央表示するように朱末井 by 吉村
'************************************************************************
%>
function asCenteringLayer(vLayerId) {
    var $xLayer = $("#" + vLayerId);
    var xWidth = $xLayer.width();
    var xHeight = $xLayer.height();
    if (isFinite(xWidth) && isFinite(xHeight)) {
        $xLayer.css("top", "50%");
        $xLayer.css("left", "50%");
        $xLayer.css("margin-left", ($("body").scrollLeft() - (xWidth / 2)) + "px");
        $xLayer.css("margin-top", ($("body").scrollTop() - (xHeight / 2)) + "px");
    } else {
        var xLeftMinLimit = ($(window).scrollLeft() + 20);
        var xLeftMaxLimit = ($(window).scrollLeft() + $(window).width() - 20 - $xLayer.attr("offsetWidth"));
        var xNewLeft = xBounds.left + 5;
        if (xNewLeft < xLeftMinLimit) { xNewLeft = xLeftMinLimit }
        if (xNewLeft > xLeftMaxLimit) { xNewLeft = xLeftMaxLimit }
        $xLayer.css("left", xNewLeft + "px");
    }
}
<%
'************************************************************************
'*  JS関数名    : asShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asShowMessage(vMessage) {
    $("#spanJyokenMessage").html(vMessage);
    $("#idCommonMessageBlock").show();
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asHideMessage
'*  機能概要    : メッセージを非表示にする
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asHideMessage() {
    $("#spanJyokenMessage").html("");
    $("#idCommonMessageBlock").hide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : メッセージ表示部を非表示に
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#imgAjaxWait").show();
    $("#idAjaxWaitBlock").show();
    $("#idCommonMessageBlock").hide();
}
<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function afAjaxWaitHide() {
    $("#imgAjaxWait").hide();
    $("#idAjaxWaitBlock").hide();
}
<%
'************************************************************************
'*  JS関数名    : asDebugShowMap
'*  機能概要    : 連想配列の中身をalert表示する(apblnConst_DebugMode=True時のみ)
'*  引数        : vMap : 連想配列
'*              : vTitle : タイトル(任意)
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
function asDebugShowMap(vMap, vTitle) {
<% If apblnConst_DebugMode Then %>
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
<% End If %>
    <%'F12開発者ツールのコンソールに内容を出力 %>
    asConsoleLog(vMap, vTitle)
}

<%
'************************************************************************
'*  JS関数名    : asConsoleLog
'*  機能概要    : F12開発者ツールのコンソールにログを出力する
'*  引数        : vObj   : メッセージ
'*              : vTitle : タイトル(任意)
'*  備考        : 
'*  更新履歴    : Rev 14.9.17  No.14_003 勤怠シフト改修 新規作成 by 吉村
'************************************************************************
%>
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

// -->
</script>
<%
    '--------------------------------------------------
    ' 画面別JS
    '--------------------------------------------------
    If apintDefault_ErrCd = 0 Then
        '画面表示前処理でエラーが発生していない場合のみ読み込み実行
        Select Case apintDefault_ShoriMode
            Case P_CON_SHORI_MODE_MEISAI
                Call asCreateJavascriptHtml_Meisai()
        End Select
    End If
    
End Sub
%>
