<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    End If
%>

<script type="text/javascript" src="../../../food/common_t/js_ajax_escape.js"></script>
<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apMeisaiParameter;
var apDelInsParameter;
var apDisplayDateFrom;
var apDisplayDateTo;
var apRangeDateFrom;

<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apDisplayDateFrom = cfCreateDateObj("dateDisplayDateFrom", "更新日付(From)");
    apDisplayDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apDisplayDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apDisplayDateTo = cfCreateDateObj("dateDisplayDateTo", "更新日付(To)");
    apDisplayDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apDisplayDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $(document).on("click", "img.img_button", function() {
        
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
        case "imgCmdSearch":    <%'『検索実行』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'表示初期化処理 '%>
    asInitialize(false);
})

<%
'******
'*----- 検索画面のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    <%'表示制御 '%>
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();

        <%If apblnIsTenpo Then %>
            <%'検索実行を初期表示で行う '%>
            $("img[name=imgCmdSearch]").click();
        <%End If %>
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
function afValidateInput(){
    <%'更新日付：日付妥当性チェック・大小比較チェック '%>
    var $xFromY = $("#dateDisplayDateFrom_Y");
    var $xFromM = $("#dateDisplayDateFrom_M");
    var $xFromD = $("#dateDisplayDateFrom_D");
    var $xToY = $("#dateDisplayDateTo_Y");
    var $xToM = $("#dateDisplayDateTo_M");
    var $xToD = $("#dateDisplayDateTo_D");
    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
    }
    if ($xToY.val() != "" && $xToM.val() != "" && $xToD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
            return false;
        }
        if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
            if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
                return false;
            }
        }
    }
    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmff60/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        <%'明細Div・コマンドボタンを表示 '%>
        $("#divMeisai").show();
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
        apMeisaiParameter.initialize();
        apMeisaiParameter.addFormDefById("hidTenpoCode");
        apMeisaiParameter.addFormDefById("strSourceId");
        asConsoleLog("明細ParameterObjの初期化完了");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiCalendarSearch
'*  機能概要    : 店休日設定カレンダー表示(ajax)
'*  引数        : vNengetsu : 選択年月
'*              : vMode 1:検索時 2:カレンダー押下時
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
function asMeisaiCalendarSearch(vNengetsu, vMode) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["strSelectNengetsu"] = vNengetsu;
    if (vMode == <%cwStr(P_CON_KENSAKU_MODE_CALENDAR)%>){
        xDataMap["hidTenpoCode"] = $("#hidTenpoCode_Second").val();
    }
    asDebugShowMap(xDataMap, "asMeisaiCalendarSearch");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmff60/KensakuLoad_Calendar.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiCalendarSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asMeisaiCalendarSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("strSourceId");
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplayCalendar
'*  機能概要    : カレンダー再表示
'*  引数        : vNengetsu     : 選択年月
'*              : vMessageDate  :メッセージ用日付
'*              : vMode 1: 登録処理 2:削除処理 3:年月遷移時
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
function asReDisplayCalendar(vNengetsu, vMessageDate, vMode) {
    var xNengetsu
    //カレンダー日付押下時メッセージ表示
    if (vMode != <%cwStr(P_CON_CALENDAR_DISPLAY_MODE_MOVE)%>){        
        if (!confirm(vMessageDate)) {
            return;
        }else{
            xNengetsu = String(vNengetsu).substr(0,7)
            asTenkyubi_Delete_Insert(vNengetsu, vMode);
        
        }
    }else{
        asMeisaiCalendarSearch(vNengetsu, <%cwStr(P_CON_KENSAKU_MODE_CALENDAR)%>);
    }
    
}

<%'
'************************************************************************
'*  JS関数名    : asTenkyubi_Delete_Insert
'*  機能概要    : 店休日登録or削除処理
'*  引数        : vNengetsu : 選択年月
'*              : vMode 1: 削除/登録処理 2:削除処理
'*  備考        : 無し
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
function asTenkyubi_Delete_Insert(vNengetsu, vMode) {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    apDelInsParameter = cfCreateParameterObj("frmMeisai");
    var xDataMap = apDelInsParameter.getDataMap();
    xDataMap["lngSelectTenpoCode"] = $("#hidTenpoCode_Second").val();
    xDataMap["strNengetsu"] = vNengetsu;
    xDataMap["lngMode"] = vMode;
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asTenkyubi_Delete_Insert");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
         name       : "asTenkyubi_Delete_Insert"
        ,url        : "../tmff60/kensakuAjax_DelIns.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    asMeisaiCalendarSearch(json.strNengetsu, <%cwStr(P_CON_KENSAKU_MODE_CALENDAR)%>);
                    break;
                default :
                    $("#divMeisai").html("")
                    asShowMessage(json.strResultMessage)
                    break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
