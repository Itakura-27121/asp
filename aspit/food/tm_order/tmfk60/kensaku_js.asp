<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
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
        Call csIncludeTenpoSelectHeader_Param("lngTenpo_Insert", agblnDebugMode)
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
var apShiiresakiKensakuParameter;
var apShiiresakiMeisaiParameter;
var apMeisaiParameter;
var apInsertParameter;
var apUpdateDateFrom;
var apUpdateDateTo;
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
    apShiiresakiKensakuParameter = cfCreateParameterObj("frmShiiresakiKensaku");
    apShiiresakiKensakuParameter.addCookieDef("lngDisplayCount");
    apMeisaiParameter = cfCreateParameterObj();
    apShiiresakiMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    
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
            asMeisaiSearch(1);
            break;
        case "imgCmdInsert":    <%'『新規登録』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
                        
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'レイヤ表示 '%>
            asOpenPopupInsertLayer(1, 0, 0, 0);
            break;
        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力値を検証する '%>
            if (!afValidateInput_MeisaiSearch()) {
                break;
            }
            if (!confirm(MSG_COMF003)) {
                break;
            }
            
            <%'明細更新実行 '%>
            asUpdate_Meisai();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        case "imgUpdate_ShiiresakiGroup":    <%'『更新』（新規登録レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Insert()) {
                break;
            }
            if (!confirm(MSG_COMF003)) {
                break;
            }
            <%'登録実行 '%>
            asInsert_Insert();
            break;
        case "imgInsert_ShiiresakiGroup":    <%'『登録』（新規登録レイヤ・ボタン） '%>
            <%'入力値を検証する '%>
            if (!afValidateInput_Insert()) {
                break;
            }
            if (!confirm(MSG_COMF002)) {
                break;
            }
            <%'登録実行 '%>
            asInsert_Insert();
            break;
        case "imgReset_Insert": <%' 『入力リセット』（新規登録レイヤ・ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize_Insert(true);
            }
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'コード・指定方法 '%>
    $(document).on("click", "#idGroupCodeShiteiMethod input[name=lngGroupCodeShiteiMethod]", asChangeGroupCodeShiteiMethod);
    
    <%'表示初期化処理 '%>
    asInitialize(false);
})

$("select#lngTenpo_Insert").change(function(){
    if ($("#hidKensakuMode").val() == 1){
        if(!confirm("店舗を変更する場合、再度検索からやり直してください。\n店舗を変更しますか？（仕入先の一覧はクリアされます）")) { 
 
            $(this).val($("#hidBeforeValue").val());
        }else{            
            asInsertReset(2);
        }
    }
 
});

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
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        $("#hidKensakuMode").val(0)
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    <%'表示制御 '%>
    asChangeGroupCodeShiteiMethod();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgCmdInsert]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
        
        <%'検索実行を初期表示で行う '%>
        asMeisaiSearch(0);
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function afValidateInput(){
    
    <%'コード：コードチェック・半角文字数チェック(4)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idGroupCodeShiteiMethod input[name=lngGroupCodeShiteiMethod]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#strGroupCodeFrom");
        $xObj2 = $("#strGroupCodeTo");
        cfValidateSQL_jQueryObj($xObj);
        cfConvertToHankaku_jQueryObj($xObj);
        if (!cfValidateIsCode_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 4)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            cfConvertToHankaku_jQueryObj($xObj2);
            if (!cfValidateIsCode_jQueryObj($xObj2)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj2, 4)) {
                return false;
            }
            if ($xObj.val() != "" && $xObj2.val() != "") {
                if (parseInt($xObj.val()) > parseInt($xObj2.val())) {
                    alert("コードの範囲指定が誤っています");
                    $xObj.focus();
                    return false;
                }
            }
        } else {
            $xObj2.val("");
        }
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        $xObj = $("#strGroupCode");
        $xObj2 = $("#strGroupCodeTemp");
        cfValidateSQL_jQueryObj($xObj);
        cfConvertToHankaku_jQueryObj($xObj);
        <%'空白削除・配列に分解'%>
        var xArray = $xObj.val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
        xArray = _.filter(xArray, function(str) {return (str != "")});
        $xObj.val(xArray.join("\n"));
        for (var xIdx in xArray) {
            var xTempValue = xArray[xIdx].trim();
            if (xTempValue != "") {
                $xObj2.val(xTempValue);
                if (!cfValidateIsCode_jQueryObj($xObj2)) {
                    $xObj.focus();
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
                    $xObj.focus();
                    return false;
                }
            } else {
                xArray.splice(xIdx, 1);
            }
        }
        if (xArray.length > <% cwStr(P_CON_MAX_CODE_MULTIPLE) %>) {
            alert("<% cwStr(P_CON_MAX_CODE_MULTIPLE) %>件まで指定可能です");
            $xObj.focus();
            return false;
        }
        $xObj.val(xArray.join("\n"));
        break;
    }
    <%'名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#strGroupName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    return true;
    }
<%
    '************************************************************************
    '*  JS関数名    : afShiiresakiValidateInput
    '*  機能概要    : 入力検索条件を検証する
    '*  引数        : 無し
    '*  戻り値      : true:チェックOK、false:チェックNG
    '*  備考        : 無し
    '*  更新履歴    : Rev 16.8.24 新規作成 by 力久
    '************************************************************************
    %>
    function afShiiresakiValidateInput(){
    
        $xObj = $("#idShiiresakiCodeFrom_Insert");
        $xObj2 = $("#idShiiresakiCodeTo_Insert");
        cfValidateSQL_jQueryObj($xObj);
        cfConvertToHankaku_jQueryObj($xObj);
        cfValidateSQL_jQueryObj($xObj2);
        cfConvertToHankaku_jQueryObj($xObj2);
        if (!cfValidateIsCode_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
            return false;
        }
        if (!cfValidateIsCode_jQueryObj($xObj2)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
            return false;
        }
        if ($xObj.val() != "" && $xObj2.val() != "") {
            if (parseInt($xObj.val()) > parseInt($xObj2.val())) {
                alert("コードの範囲指定が誤っています");
                $xObj.focus();
                return false;
            }
        }

        <%'名称：禁則チェック・全角文字数チェック(50) '%>
        $xObj = $("#strShiiresakiName_Insert");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            return false;
        }
        return true;
    }


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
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
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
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
'*  JS関数名    : asIsertProcess
'*  機能概要    : 仕入先検索処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asIsertProcess() {
    
    apShiiresakiKensakuParameter.saveCookie();
    if (!afShiiresakiValidateInput()) {
        return false;
    }
    asShiiresakiMeisaiSearch(1);
}
<%'
'************************************************************************
'*  JS関数名    : asChangeGroupCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asChangeGroupCodeShiteiMethod() {
    var xGroupCodeShiteiMethod = $("#idGroupCodeShiteiMethod input[name=lngGroupCodeShiteiMethod]:checked").val();
    switch (xGroupCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strGroupCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strGroupCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strGroupCode").prop("disabled", true).addClass("txtDisabled");
        $("#idGroupCodeTextArea").hide();
        $("#idGroupCodeText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strGroupCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strGroupCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strGroupCode").prop("disabled", false).removeClass("txtDisabled");
        $("#idGroupCodeText").hide();
        $("#idGroupCodeTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strGroupCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strGroupCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strGroupCode").prop("disabled", true).addClass("txtDisabled");
        $("#idGroupCodeTextArea").hide();
        $("#idGroupCodeText").show();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : vMode 0:初回起動時 1:その他
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asMeisaiSearch(vMode) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["hidKitenDay"] = $("#idSelect_Common_KitenDay").val();
    if (vMode == 0){
        //初回起動時、店舗セレクタの値がとれないため
        xDataMap["lngTenpo"] = <% cwStr(apTenpoIdx) %>
    }
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmfk60/kensakuLoad_meisai.asp"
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
        $("img[name=imgCmdUpdate]").show();
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
        apMeisaiParameter.initialize();
        apMeisaiParameter.addFormDefById("hidSearchTenpoCD");
        apMeisaiParameter.addFormDefById("hidDelShiiresakiGroupCD");
        apMeisaiParameter.addFormDefById("strSourceId");
        apMeisaiParameter.addFormDefById("hidKitenDay");
        break;
    case <% cwStr(P_CON_RESULT_CODE_DELETE) %>:
        <%'明細Div・コマンドボタンを表示 '%>
        $("#divMeisai").show();
        $("img[name=imgCmdUpdate]").show();
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
        apMeisaiParameter.initialize();
        apMeisaiParameter.addFormDefById("hidSearchTenpoCD");
        apMeisaiParameter.addFormDefById("hidDelShiiresakiGroupCD");
        apMeisaiParameter.addFormDefById("strSourceId");
        apMeisaiParameter.addFormDefById("hidKitenDay");
        asShowMessage("<% Response.Write MSG_INF002 %>");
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
'*  JS関数名    : asShiiresakiMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : vMode 1:検索時 2:仕入先ｸﾞﾙｰﾌﾟ選択時
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asShiiresakiMeisaiSearch(vMode) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divShiiresakiMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apShiiresakiKensakuParameter.getDataMap();
    var xDataMap_Second = apInsertParameter.getDataMap();
    xDataMap["lngTenpo_Insert"] = xDataMap_Second["lngTenpo_Insert"]
    xDataMap["hidMode"] = $("#hidMode").val();
    xDataMap["hidGroupCode"] = xDataMap_Second["idShiiresakiGroupCode_Insert"]
    asDebugShowMap(xDataMap, "asShiiresakiMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divShiiresakiKensaku").hide();
    $("#idMessageBlock_Insert").hide();
    $("#idMessageBlock_Insert_ALL").hide();
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divShiiresakiMeisai"
        ,name       : "asShiiresakiMeisaiSearch"
        ,url        : "../tmfk60/Shiiresaki_kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asShiiresakiMeisaiSearchMeisaiSearch_success
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(jqXHR.responseText);
            $("#idMessageBlock_Insert").show();
            <%End If%>
        }
        ,complete   : asShiiresakiMeisaiSearch_complete
    });
}
function asShiiresakiMeisaiSearchMeisaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidShiiresakiMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divShiiresakiMeisai").show();
            $("img[name=imgCmdUpdate]").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apShiiresakiMeisaiParameter.initialize();
            apShiiresakiMeisaiParameter.addFormDefById("lngCurrentPage");
            apShiiresakiMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
            apShiiresakiMeisaiParameter.addFormDefById("lngRecordCnt");
            apShiiresakiMeisaiParameter.addFormDefById("hidCurrentPage");
            apShiiresakiMeisaiParameter.addFormDefById("hidMaxPage");
            apShiiresakiMeisaiParameter.addFormDefById("strSourceId");
            apShiiresakiMeisaiParameter.addFormDefById("hidSelectShiiresaki");
            apShiiresakiMeisaiParameter.addFormDefById("hidInsert_KitenDay");
            apShiiresakiMeisaiParameter.addFormDefById("hidShiiresakiCodeFrom_Insert");
            apShiiresakiMeisaiParameter.addFormDefById("hidShiiresakiCodeTo_Insert");
            apShiiresakiMeisaiParameter.addFormDefById("hidShiiresakiName_Insert");
            apShiiresakiMeisaiParameter.addFormDefById("hidDisplayTarget");
            apShiiresakiMeisaiParameter.addFormDefById("hideSelectTenpoCode_Insert");
            <%'仕入先検索モードをたてる'%>
            $("#hidKensakuMode").val(1);
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_Insert("<% Response.Write MSG_INF007 %>");
            $("#idMessageBlock_Insert").show();
            $("#divShiiresakiMeisai").show();
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
            $("#idMessageBlock_Insert").show();
            $("#divShiiresakiMeisai").show();
            break;
        default:
            <%' エラー '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            $("#idMessageBlock_Insert").show();
            $("#divShiiresakiMeisai").show();
            break;
    }
}

function asShiiresakiMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var $xObj;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        <%'名称：禁則チェック・全角文字数チェック(30) '%>
        $xObj = $("#strPrototypeName_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
            return false;
        }
        <%'数量：数値チェック(8,0) '%>
        $xObj = $("#lngPrototypeAmount_" + xIdx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
            return false;
        }
        <%'倍率：数値チェック(4,3) '%>
        $xObj = $("#curPrototypeRate_" + xIdx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 3)) {
            return false;
        }
        <%'ファイル名：ファイル名禁則チェック・半角文字数チェック(100) '%>
        $xObj = $("#strPrototypeFileName_" + xIdx);
        if (!cfValidateFileName_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 100)) {
            return false;
        }
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asDelete_MeisaiSearch
'*  機能概要    : 明細削除処理
'*  引数        : vShiiresakiGroupCD : 削除仕入先ｸﾞﾙｰﾌﾟCD
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asDelete_MeisaiSearch(vShiiresakiGroupCD) {
    
    if (confirm("削除してよろしいですか？") == false){
        return false;
    }

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["hidDelShiiresakiGroupCD"] = vShiiresakiGroupCD;
    xDataMap["strSourceId"] = "idMeisaiDelete";
    asDebugShowMap(xDataMap, "asDelete_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asDelete_MeisaiSearch"
        ,url        : "../tmfk60/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_Shiiresaki_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
%>
function asReDisplay_Shiiresaki_MeisaiSearch(vObj) {

    $("#hidBeforeSelectShiiresaki").val($("#hidBeforeSelectShiiresaki").val() + $("#hidSelectShiiresaki").val());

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
    $("#divShiiresakiMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apShiiresakiMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apShiiresakiMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["idInsert_KitenDay"] = xDataMap["hidInsert_KitenDay"];    
    xDataMap["idShiiresakiCodeFrom_Insert"] = xDataMap["hidShiiresakiCodeFrom_Insert"];
    xDataMap["idShiiresakiCodeTo_Insert"] = xDataMap["hidShiiresakiCodeTo_Insert"];
    xDataMap["strShiiresakiName_Insert"] = xDataMap["hidShiiresakiName_Insert"];
    xDataMap["lngDisplayTarget"] = xDataMap["hidDisplayTarget"];
    var xDataMap_Second = apInsertParameter.getDataMap();
    xDataMap["lngTenpo_Insert"] = xDataMap_Second["lngTenpo_Insert"]
    xDataMap["hidMode"] = $("#hidMode").val();
    xDataMap["hidGroupCode"] = xDataMap_Second["idShiiresakiGroupCode_Insert"]
    asDebugShowMap(xDataMap, "asReDisplay_Shiiresaki_MeisaiSearch");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divShiiresakiMeisai"
        ,name       : "asReDisplay_Shiiresaki_MeisaiSearch"
        ,url        : "../tmfk60/Shiiresaki_kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asShiiresakiMeisaiSearchMeisaiSearch_success
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(jqXHR.responseText);
            $("#idMessageBlock_Insert").show();
            <%End If%>
            }
        ,complete   : asShiiresakiMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asUpdate_Meisai() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asUpdate_Meisai"
        ,url        : "../tmfk60/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            asShowMessage(json.strResultMessage);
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
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInsertLayer
'*  機能概要    : 新規登録レイヤ表示(ajax)
'*  引数        : vMode       : 1,新規登録 2,仕入先グループ選択
'*  　　        : vGroupCode  : 選択ｸﾞﾙｰﾌﾟCD
'*  　　        : vGroupName  : 選択ｸﾞﾙｰﾌﾟ名
'*  　　        : vTenpoCode  : 選択店舗CD
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
var apResultInsertLayer;
function asOpenPopupInsertLayer(vMode, vGroupCode, vGroupName, vTenpoCode) {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#divMain_Insert").hide();
    $("#divShiiresakiMeisai").hide();
    $("#divShiiresakiKensaku").hide();
    $("#idMessageBlock_Insert").hide();
    $("#idMessageBlock_Insert_ALL").hide();
    $("#lngDisplayTarget_1").prop('disabled', false);
    $("#lngDisplayTarget_2").prop('disabled', false);
    $("#hidMode").val(vMode);
    frmInsert.reset();
    frmShiiresakiKensaku.reset();
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>
    $("#divMeisai_Insert").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asOpenPopupInsertLayer"
        ,url        : "../tmfk60/kensakuAjax_registLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            apResultInsertLayer = json;
            switch (apResultInsertLayer.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                asInitialize_Insert(false);
                break;
            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                <%' エラー（リトライ可能） '%>
                asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
                break;
            default:
                <%' エラー '%>
                asShowMessage_Insert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                break;
            }
            if (vMode == 2){
                $("#lblShiiresakiGroupCode_Insert").text(vGroupCode);
                $("#idShiiresakiGroupCode_Insert").val(vGroupCode);
                $("#idShiiresakiGroupName_Insert").val(vGroupName);
                $("#hideSelectTenpoCode_Insert").val(vTenpoCode);
                $("#spanlngTenpo_Insert").text($("#hidSelectTenpoDisplayName").val());
                $("#lngTenpo_Insert").val($("#hidSelectTenpoDisplayCode").val());
                $("#tdidShiiresakiGroupCode_Insert").hide();
                $("#tdlblShiiresakiGroupCode_Insert").show();
                $("#tdlngTenpo_Insert").hide();
                $("#tblTenpoSelectHeader").hide();
                $("#tdlbllngTenpo_Insert").show();
                $("#tblTenpoLabelHeader").show();
                $("#hidInsertMode").val(2);
                $("#lngDisplayTarget_" + <% cwStr(P_CON_DISPLAY_TARGET_SELECT) %>).prop("checked", true);
                asShiiresakiMeisaiSearch(2);
            }else{                
                $("#lngDisplayTarget_1").prop('disabled', true);
                $("#lngDisplayTarget_2").prop('disabled', true);
                $("#lngDisplayTarget_3").prop('checked', true);
                $("#divShiiresakiKensaku").show();
                $("#tdidShiiresakiGroupCode_Insert").show();
                $("#tdlblShiiresakiGroupCode_Insert").hide();
                $("#tdlbllngTenpo_Insert").hide();
                $("#tblTenpoLabelHeader").hide();
                $("#tdlngTenpo_Insert").show();
                $("#tblTenpoSelectHeader").show();
                $("#hidInsertMode").val(1);
            }
            <%'仕入先検索モードをもどす'%>
            $("#hidKensakuMode").val(0);
            asShowLayer("divInsertLayer");
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}

<%
'******
'*----- 新規登録レイヤのJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize_Insert
'*  機能概要    : 新規登録レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asInitialize_Insert(vResetFlg) {
    <%'フォームコンポーネントの初期化(form.reset()は使えないので手動)'%>
    $("#lngGroupCode_Insert").val(apResultInsertLayer.lngGroupCode);
    $("#strPrototypeName_Insert").val(apResultInsertLayer.strPrototypeName);
    $("#lngPrototypeKubun_Insert input[name=lngPrototypeKubun_Insert]").val([apResultInsertLayer.lngPrototypeKubun]);
    $("#lngPrototypeAmount_Insert").val(apResultInsertLayer.lngPrototypeAmount);
    $("#curPrototypeRate_Insert").val(apResultInsertLayer.curPrototypeRate);
    $("#strPrototypeFileName_Insert").val(apResultInsertLayer.strPrototypeFileName);
    if (!vResetFlg) {
        <%'ParameterObj取得'%>
        apInsertParameter = cfCreateParameterObj("frmInsert");
        
        <%'閉じる前の確認要求(共通関数を上書き) '%>
        cfConfirmClosePopup = function() {
            var xFlgModify = false;
            if ($("#lngGroupCode_Insert").val() !== cfConfirmClosePopup.lngGroupCode_Insert) {
                xFlgModify = true;
            }
            if ($("#strPrototypeName_Insert").val() !== cfConfirmClosePopup.strPrototypeName_Insert) {
                xFlgModify = true;
            }
            if ($("input[name=lngPrototypeKubun_Insert]:checked").val() !== cfConfirmClosePopup.lngPrototypeKubun_Insert) {
                xFlgModify = true;
            }
            if ($("#lngPrototypeAmount_Insert").val() !== cfConfirmClosePopup.lngPrototypeAmount_Insert) {
                xFlgModify = true;
            }
            if ($("#curPrototypeRate_Insert").val() !== cfConfirmClosePopup.curPrototypeRate_Insert) {
                xFlgModify = true;
            }
            if ($("#strPrototypeFileName_Insert").val() !== cfConfirmClosePopup.strPrototypeFileName_Insert) {
                xFlgModify = true;
            }
            if (xFlgModify) {
                if (!confirm(MSG_COMF010)) {
                    return false;
                }
            }
            cfConfirmClosePopup = function() {return true};
            return true;
        };
        cfConfirmClosePopup.lngGroupCode_Insert = $("#lngGroupCode_Insert").val();
        cfConfirmClosePopup.strPrototypeName_Insert = $("#strPrototypeName_Insert").val();
        cfConfirmClosePopup.lngPrototypeKubun_Insert = $("input[name=lngPrototypeKubun_Insert]:checked").val();
        cfConfirmClosePopup.lngPrototypeAmount_Insert = $("#lngPrototypeAmount_Insert").val();
        cfConfirmClosePopup.curPrototypeRate_Insert = $("#curPrototypeRate_Insert").val();
        cfConfirmClosePopup.strPrototypeFileName_Insert = $("#strPrototypeFileName_Insert").val();
    }
    <%'表示制御'%>
    $("#divMain_Insert").show();
    $("#divShiiresakiKensaku").show();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_Insert
'*  機能概要    : 入力検索条件を検証する(新規登録レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function afValidateInput_Insert() {
    var $xObj;
    <%'コード：必須チェック・コードチェック・半角文字数チェック(4) '%>
    $xObj = $("#idShiiresakiGroupCode_Insert");
    cfConvertToHankaku_jQueryObj($xObj);
    if (!cfValidateIsBlank_jQueryObj($xObj, "仕入先グループコード ")) {
        return false;
    }
    if (!cfValidateIsCode_jQueryObj($xObj)) {
        return false;
    }
    if (!cfValidateHankakuLength_jQueryObj($xObj, 4)) {
        return false;
    }
    <%'名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#idShiiresakiGroupName_Insert");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateIsBlank_jQueryObj($xObj, "仕入先グループ名称")) {
        return false;
    }
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    <%'チェックボックス選択チェック '%>
    if ($("#hidSelectShiiresaki").val() == ""){
        alert("一つ以上選択してください。");
        return false;
    }

    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_Insert
'*  機能概要    : 登録処理（新規登録レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asInsert_Insert() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apInsertParameter.getDataMap();
    var xDataMap_Second = apShiiresakiMeisaiParameter.getDataMap();    
    xDataMap["hidSelectShiiresaki"] = xDataMap_Second["hidSelectShiiresaki"];
    xDataMap["hidInsertMode"] = $("#hidInsertMode").val();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asInsert_Insert");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asInsert_Insert"
        ,url        : "../tmfk60/kensakuAjax_insert.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'レイヤ内Divをクリア'%>
                $("#divMain_Insert").hide();
                $("#divShiiresakiMeisai").hide();
                cfConfirmClosePopup = function() {return true};
            }
            asShowMessage_Insert_All(json.strResultMessage);
            asMeisaiSearch(1);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert_All("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(jqXHR.responseText);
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
'*  JS関数名    : asAllCehckStatus
'*  機能概要    : 全選択ボタン押下時処理
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asAllCehckStatus() {
    var xShiiresakiCD = $("#hidAllCode").val().split("<% cwStr(P_CON_DELIMITER) %>")

    $('#divResult_MeisaiSearch input.blnShiiresakiSelect').prop('checked', true);

    $.each(xShiiresakiCD, function(index, elem) {
        if (index != 0){
            if ( $("#hidSelectShiiresaki").val().indexOf("<% cwStr(P_CON_DELIMITER) %>" + elem) == -1) {

                $("#hidSelectShiiresaki").val($("#hidSelectShiiresaki").val() + "<% cwStr(P_CON_DELIMITER) %>" + elem);

            }
        }
    })

}
<%'
'************************************************************************
'*  JS関数名    : asAllCehckStatus
'*  機能概要    : 全解除ボタン押下時処理
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asAllNotCehckStatus() {
    var xvaltemp;
    
    var xShiiresakiCD = $("#hidAllCode").val().split("<% cwStr(P_CON_DELIMITER) %>")

    $('#divResult_MeisaiSearch input.blnShiiresakiSelect').prop('checked', false);
    $.each(xShiiresakiCD, function(index, elem) {
        if (index != 0){
            if ( $("#hidSelectShiiresaki").val().indexOf("<% cwStr(P_CON_DELIMITER) %>" + elem) != -1) {
            
                xvaltemp = $("#hidSelectShiiresaki").val();
                $("#hidSelectShiiresaki").val(xvaltemp.replace("<% cwStr(P_CON_DELIMITER) %>" + elem, ""));

            }
        }
    })
}
<%'
'************************************************************************
'*  JS関数名    : asCehckStatusSave
'*  機能概要    : チェック状態保存処理
'*  引数        : vShiiresakiCD: 仕入先CD
'*  　　        : vischecked    : チェックボックスのチェック状態
'*  備考        : なし
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asCehckStatusSave(vShiiresakiCD, vischecked) {
    var xvaltemp;

    if( vischecked == true ) {
        // チェックが入っていたら有効化
        $("#hidSelectShiiresaki").val($("#hidSelectShiiresaki").val() + "<% cwStr(P_CON_DELIMITER) %>" + vShiiresakiCD);
    }
    else {
        // チェックが入っていなかったら無効化
        xvaltemp = $("#hidSelectShiiresaki").val();
        $("#hidSelectShiiresaki").val(xvaltemp.replace("<% cwStr(P_CON_DELIMITER) %>" + vShiiresakiCD, ""));
    }

}
<%'
'************************************************************************
'*  JS関数名    : asInsertReset
'*  機能概要    : 登録画面の項目リセット
'*  引数        : vMode 1:リセット処理 2:初期化処理
'*  備考        : なし
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asInsertReset(vMode) {

    if (vMode == 1){
        if (confirm(MSG_COMF016)) {
            frmShiiresakiKensaku.reset();
            <%'クッキー値の適用'%>
            $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
        }
    }else if (vMode == 2){        
        $("#divShiiresakiMeisai").hide();
        $("#divShiiresakiKensaku").show();
        <%'仕入先検索モードをもどす'%>
        $("#hidKensakuMode").val(0);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asLog
'*  機能概要    : 店舗セレクタの値を保持
'*  引数        : vValue : 店舗セレクタの値
'*  備考        : なし
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asLog(vValue) {
    $("#hidBeforeValue").val(vValue);
}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert_All
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.8.24 新規作成 by 力久
'************************************************************************
%>
function asShowMessage_Insert_All(vMessage) {
    $("#spanMessage_Insert_ALL").html(vMessage);
    $("#idMessageBlock_Insert_ALL").show();
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
