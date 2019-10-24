<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************

%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
<%'ParameterObj'%>
var apKensakuParameter;
var apMeisaiParameter;
var apInsertParameter;
<%'DateObj'%>
<%'タイマー'%>
var apResizeTimer;
<%'編集フラグ'%>
var apblnModified;
<%'EXE処理中フラグ'%>
var apblnExeProcess=false;
<%'その他画面固有'%>
var apXxxxxxxxxxx;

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
    apKensakuParameter.addCookieDef("lngDisplayCount");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    
    <%
    '---------------------------------------------------'
    ' ウィンドウリサイズイベントに処理をバインド        '
    '---------------------------------------------------'
    %>
    $(window).resize(function() {
        if (apResizeTimer !== false) {
            clearTimeout(apResizeTimer);
        }
        apResizeTimer = setTimeout(function() {
            <%'コマンド部の横幅調整 '%>
            csSetCommandWidth();
        }, 200);
    });
    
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
        case "imgSearch":    <%'『検索実行』 '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }

            if (apblnModified) {
                if (!confirm("変更内容が破棄されますが、よろしいですか？")) {
                    break;
                }
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgCmdExpose":    <%' 『公開』 '%>

            asExpose("公開", <%cwStr(P_CON_COMMAND_BUTTON_EXPOSE)%>);

            break;
        case "imgCmdExposeResume":    <%' 『公開再開』 '%>

            asExpose("公開再開", <%cwStr(P_CON_COMMAND_BUTTON_EXPOSE_RESUME)%>);

            break;
        case "imgCmdExposeNewData":    <%' 『最新データで公開』 '%>

            asExpose("最新データで公開" ,<%cwStr(P_CON_COMMAND_BUTTON_EXPOSE_NEW_DATA)%>);

            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            asInitialize(true);
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    $("#idTenpoKensakuToggle").on("click",function(){
        asChangeTenpokensakuDisplay();
    });

    <%
    '---------------------------------------------------'
    ' ページ移動時確認関数の上書き                      '
    '---------------------------------------------------'
    %>
    cfConfirmForPageClosing = function() {
        if (apblnExeProcess) {
            if (!confirm("店舗公開用データの作成中です。画面を閉じてもよろしいですか？\n※作成処理は継続されます。")) {
                return false;
            }
        }else{
            if (apblnModified){
                if (!confirm("変更内容が破棄されますが、よろしいですか？")) {
                    return false;
                }
            }
        }
        return true;
    };
    
    <%
    '---------------------------------------------------'
    ' 編集フラグの有効可                                '
    '---------------------------------------------------'
    %>
    $(document).on("change", "#divResult_MeisaiSearch input, #divResult_MeisaiSearch select", function(){
        apblnModified = true;
    });

    <%
    '---------------------------------------------------'
    ' その他画面固有                                    '
    '---------------------------------------------------'
    %>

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
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
        
        <%'表示制御 '%>
        asToggleDivTenpoKensaku(true);
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    if (!vResetFlg) {
        <%'表示制御 '%>
        asToggleDivTenpoKensaku(false);
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
        
        <%'検索実行 '%>
        asMeisaiSearch(true);
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
function afValidateInput(){
    
    var $xObj;
    var $xObj2;

    <%'店舗CD：数値チェック(8,0) '%>
    $xObj = $("#idTenpoCodeFrom");
    $xObj2 = $("#idTenpoCodeTo");
    if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
        return false;
    }
    if (!cfValidateIsNumeric2_jQueryObj($xObj2, 4, 0)) {
        return false;
    }
    if ($xObj.val() != "" && $xObj2.val() != "") {
        if (!cfValidateNumCompare_jQueryObj($xObj, $xObj2)) {
            return false;
        }
    }

    <%'店舗名称：禁則チェック・全角文字数チェック(30) '%>
    $xObj = $("#idTenpoName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
        return false;
    }
    return true;
}
    
<%'
'************************************************************************
'*  JS関数名    : asChangeTenpokensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
function asChangeTenpokensakuDisplay(){
    asToggleDivTenpoKensaku($("#tblTenpoKensaku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivTenpoKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
function asToggleDivTenpoKensaku(vFlg) {
    $("#tblTenpoKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnTenpoSearchLayer").attr("title",(vFlg ? "店舗検索を閉じる" : "店舗検索を開く"))
                           .attr("alt",  (vFlg ? "店舗検索を閉じる" : "店舗検索を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_OPEN_SEARCH_LAYER : P_CON_IMG_BTN_CLOSE_SEARCH_LAYER));
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : vIsFirst : true:初回検索 それ以外:通常検索
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
function asMeisaiSearch(vIsFirst) {
    var xDataMap;

    apblnModified = false;
    apblnExeProcess = false;
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    if (vIsFirst) {
        xDataMap = {
            strLogName          : agstrLogName
            , lngDisplayCount   : $("#lngDisplayCount").val()
            , blnIsFirstSearch  : 1
        }
    }else{
        xDataMap = apKensakuParameter.getDataMap();
        xDataMap["blnIsFirstSearch"]    = 0;
    }
    xDataMap["hidChouriKouteihyoId"]    = $("#hidChouriKouteihyoId").val();
    xDataMap["hidChouriKouteiKubun"]    = $("#hidChouriKouteiKubun").val();
    xDataMap["hidGyotaiCode"]           = $("#hidGyotaiCode").val();
    xDataMap["hidNewOldKubun"]          = $("#hidNewOldKubun").val();
    xDataMap["hidMenuCd"]               = $("#hidMenuCd").val();
    xDataMap["hidMenuNewReserveDate"]   = $("#hidMenuNewReserveDate").val();
    xDataMap["hidExposeStatus"]         = $("#hidExposeStatus").val();
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tcf110/kensakuLoad_meisai.asp"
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
        $("#divKensaku").show();
        $("#idMenuHeader").show();
        $("#divMeisai").show();
        asExposeDiplayControl();
        apMeisaiParameter.initialize();
        apMeisaiParameter.addFormDefById("lngCurrentPage");
        apMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
        apMeisaiParameter.addFormDefById("strWorkCreateDate");
        apMeisaiParameter.addFormDefById("lngRecordCnt");
        apMeisaiParameter.addFormDefById("hidCurrentPage");
        apMeisaiParameter.addFormDefById("hidMaxPage");
        apMeisaiParameter.addFormDefById("strSourceId");
        apMeisaiParameter.addFormDefById("hidDisplayOpenDateTime");
        
        apMeisaiParameter.addFormDefById("hidChouriKouteihyoId");
        apMeisaiParameter.addFormDefById("hidChouriKouteiKubun");
        apMeisaiParameter.addFormDefById("hidGyotaiCode");
        apMeisaiParameter.addFormDefById("hidNewOldKubun");
        apMeisaiParameter.addFormDefById("hidMenuCd");

        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
        for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
            apMeisaiParameter.addFormDefById("hidMeisaiTenpoCode_" + xIdx);
            apMeisaiParameter.addFormDefById("lngExposeSetteiMethodMeisai_" + xIdx + "_1");
        }
        asConsoleLog("明細ParameterObjの初期化完了");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(P_CON_RESULT_CODE_EXPOSE_TENPO_NONE) %>:
        <%' 初回検索・データ無し '%>
        asShowMessage("<% Response.Write P_CON_MSG_ERR_TENPO_DATA_NONE %>");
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
    asToggleDivTenpoKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {


    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage").val(1);
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
            break;
        case "lngCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            break;
        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
            $("#hidCurrentPage").val(1);
            break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tcf110/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asExpose
'*  機能概要    : 公開処理
'*  引数        : vComButtonName  : 押下コマンドボタン名称
'*              : vComButtonValue : 押下コマンドボタン値
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
function asExpose(vComButtonName, vComButtonValue) {

    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);

    if (!confirm("<%cwStr(P_CON_MSG_COMF_START_PROCESS)%>".replace("{0}", vComButtonName))) {
        return;
    }

    apblnModified = false;
            
    <%'クッキー値保存 '%>
    apKensakuParameter.saveCookie();

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdExpose]").hide();
    $("img[name=imgCmdExposeResume]").hide();
    $("img[name=imgCmdExposeNewData]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngPushCommandButton"] = vComButtonValue;
    xDataMap["lngExposeStatus"] = $("#hidUpdateExposeStatus").val();
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divMeisai").html("");
    $("#idMenuHeader").html("");
    $("#divKensaku").hide();
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asExpose"
        ,url        : "../tcf110/kensakuAjax_expose.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if(json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %> ){
                $("#hidShoriID").val(json.lngShoriID);
                apblnExeProcess = true;
                asWatchingExecute(json.lngShoriID);
            }else{

                <%'エラーメッセージを表示'%>
                switch(json.lngResultCode) {
                case <%cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)%>:
                    asShowMessage_Expose("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                    break;
                case <%cwStr(G_CON_RESULT_CODE_NG)%>:
                    asShowMessage_Expose("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    break;
                case <%cwStr(P_CON_RESULT_CODE_NOW_EXPOSE)%>:
                    asShowMessage_Expose("<% Response.Write afGetMessage(P_CON_RESULT_CODE_NOW_EXPOSE) %>");
                    break;
                case <%cwStr(P_CON_RESULT_CODE_AFTER_UPDATE)%>:
                    asShowMessage_Expose("<% Response.Write afGetMessage(P_CON_RESULT_CODE_AFTER_UPDATE) %>");
                    break;
                case <%cwStr(P_CON_RESULT_CODE_FAILED_EXE_KICK)%>:
                    asShowMessage_Expose("<% Response.Write afGetMessage(P_CON_RESULT_CODE_FAILED_EXE_KICK) %>");
                    break;
                }
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Expose("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivTenpoKensaku(false);
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asWatchingExecute
'*  機能概要    : バッチ起動後、対象処理IDにおける処理ｽﾃｰﾀｽの監視
'*  引数        : vlngShoriID : 対象処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
function asWatchingExecute(vlngShoriID) {
    var xlngShoriID = vlngShoriID ? vlngShoriID : "0";

    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName : $("#strLogName").val()
        ,lngShoriID : xlngShoriID
    }
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asWatchingExecute"
        ,url        : "../tcf110/kensakuAjax_SearchExecute_Watching.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if(json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %> ){
                if (json.lngProcessStatus < 100) {
                    $("#divExposeMessage").show();
                    <%' ステータスが100未満の場合は、処理未完了のため、10秒後にリロード '%>
                    setTimeout(function(){asWatchingExecute(json.lngShoriID)}, 10000);
                }else{
                    $("#divExposeMessage").hide();
                    
                    switch(json.lngProcessStatus) {
                    case <%cwStr(P_CON_PROCESS_STATUS_SUCCESS)%>: <%' 正常終了'%>
                        asShowMessage_Expose("公開処理が正常に終了しました。");
                        break;
                    case <%cwStr(P_CON_PROCESS_STATUS_FAILED_ALL_TENPO)%>: <%' 全ての店舗失敗'%>
                        asShowMessage_Expose("公開処理に失敗しました。再度公開処理を行ってください。");
                        break;
                    case <%cwStr(P_CON_PROCESS_STATUS_TARGET_DATA_NONE)%>: <%' 対象店舗なし'%>
                        asShowMessage_Expose("公開対象が存在しません。（対象のメニューまたは半製品食材が削除された可能性があります） ");
                        break;
                    case <%cwStr(P_CON_PROCESS_STATUS_FAILED_PART_TENPO)%>: <%' 一部の店舗失敗'%>
                        var xMsg = "店舗への公開データ作成処理に失敗しました。</br>以下の店舗へは公開されていません。再度公開処理を行ってください。</br>"
                        asShowMessage_Expose(xMsg + json.strErrTenpoInfo);
                        break;
                    }
                    apblnExeProcess = false;
                    afAjaxWaitHide();
                }
            }else{

                <%'エラーメッセージを表示'%>
                switch(json.lngResultCode) {
                case <%cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE)%>:
                    asShowMessage_Expose("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                    break;
                case <%cwStr(G_CON_RESULT_CODE_NG)%>:
                    asShowMessage_Expose("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    break;
                }
                $("#divExposeMessage").hide();
                apblnExeProcess = false;
                afAjaxWaitHide();
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            $("#divExposeMessage").hide();
            asShowMessage_Expose("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : asExposeDiplayControl
'*  機能概要    : 公開コマンドボタンの表示制御
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
function asExposeDiplayControl() {
    var xExposeStatus = parseInt($("#hidExposeStatus").val(), 10);

    switch(xExposeStatus) {

    case <%cwStr(P_CON_EXPOSE_STATUS_NOT_EXPOSE)%>:                         <%'未公開'%>
        $("img[name=imgCmdExpose]").show();
        break;
    case <%cwStr(P_CON_EXPOSE_STATUS_NOW_EXPOSE)%>:                         <%'公開中'%>
        $("img[name=imgCmdExpose]").show();
        break;
    case <%cwStr(P_CON_EXPOSE_STATUS_NOT_EXPOSE_A_PART)%>:                  <%'一部非公開'%>
        $("img[name=imgCmdExpose]").show();
        break;
    case <%cwStr(P_CON_EXPOSE_STATUS_NOW_EXPOSE_EXIST_NEW_DATA)%>:          <%'公開中(最新未公開データ有)'%>
        $("img[name=imgCmdExpose]").show();
        $("img[name=imgCmdExposeNewData]").show();
        break;
    case <%cwStr(P_CON_EXPOSE_STATUS_NOT_EXPOSE_A_PART_EXIST_NEW_DATA)%>:   <%'一部非公開(最新未公開データ有)'%>
        $("img[name=imgCmdExpose]").show();
        $("img[name=imgCmdExposeNewData]").show();
        break;
    case <%cwStr(P_CON_EXPOSE_STATUS_STOP_EXPOSE_EXIST_NEW_DATA)%>:         <%'公開停止(最新未公開データ有)'%>
        $("img[name=imgCmdExposeResume]").show();
        $("img[name=imgCmdExposeNewData]").show();
        break;
    case <%cwStr(P_CON_EXPOSE_STATUS_STOP_EXPOSE)%>:                        <%'公開停止'%>
        $("img[name=imgCmdExposeResume]").show();
        break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Expose
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************
%>
function asShowMessage_Expose(vMessage) {
    $("#spanExposeMessage").html(vMessage);
    $("#idExposeMessageBlock").show();
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
