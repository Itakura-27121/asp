<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 21.11.2  No.215 スマレジとの売上連携対応（s-1091） by 西野
'*              : Rev 22.7.8  V2A9-395 売上データ取込設定複写時に機種名の設定がない場合チェックを省く(help-7979) by 川上
'*              : Rev 24.1.10 V2A9-999 スマレジ　エラー事象対応について(help-10772) by 横尾
'*              : Rev 25.9.17 V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    '企業セレクトを使用
    Call csIncludeKigyoSelectHeader_Param("idUsableKigyo", agblnDebugMode)
    Call csIncludeKigyoSearchHeader_Param(False, agblnDebugMode)
    '店舗セレクト・検索レイヤを使用
    Call csIncludeTenpo_tmfk10_SelectHeader_Param("idUsableTenpo", agblnDebugMode)
    Call csIncludeTenpo_tmfk10_SearchHeader_Param(False, agblnDebugMode)
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apPosLayerParameter;
var apCopyLayerParameter;
var apDownloadDocumentsParameter;
var apMeisaiParameter;
var apInsertParameter;
var apSearchDateFrom;
var apSearchDateTo;
var apLastShushinDay;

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
    apKensakuParameter.addCookieDef("nameYouto");
    apKensakuParameter.addCookieDef("idUsableKigyo");
    apKensakuParameter.addCookieDef("idUsableTenpo");
    apKensakuParameter.addCookieDef("nameSearch");
    apKensakuParameter.addCookieDef("idselMaker");
    apKensakuParameter.addCookieDef("idselFormat");
    apKensakuParameter.addCookieDef("idselKeiro");
    apKensakuParameter.addCookieDef("dateLastShushinDay");
    apKensakuParameter.addCookieDef("idselBeforeAfter");
    apKensakuParameter.addCookieDef("nameConfig");
    apKensakuParameter.addCookieDef("idchkConfig");
    apKensakuParameter.addCookieDef("nameOrder");
    apKensakuParameter.addCookieDef("lngDisplayCount");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apSearchDateFrom = cfCreateDateObj("dateSearchDateFrom", "検索日付(From)");
    apSearchDateTo = cfCreateDateObj("dateSearchDateTo", "検索日付(To)");
    apLastShushinDay = cfCreateDateObj("dateLastShushinDay", "最終集信日");
    apLastShushinDay.setWeekNameFunc = apLastShushinDay.setWeekName;
    
    $("#idDivProgressComment").css("display", "none");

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
            case "imgCmdInsert":    <%'『新規登録』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);

                <%'処理モード設定 '%>
                $("#hidShoriMode").val( "<% cwStr(P_CON_SHORI_MODE_TOUROKU) %>" );

                <%'切り替え（submit）%>            
                frmReload.submit();

                break;


            case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
                <%'一番上にスクロールさせる '%>
                $(window).scrollTop(0);

                <%'処理モード設定 '%>
                $("#hidShoriMode").val( "<% cwStr(P_CON_SHORI_MODE_KOUSHIN) %>" );

                <%'切り替え（submit）%>            
                frmReload.submit();

                break;

            case "imgCmdCsvDownload":    <%' 『CSVダウンロード』（コマンド） '%>
                afCsvDownload();
                break;

            case "imgCmdRegistrationPos":    <%' 『POS端末登録』（コマンド） '%>
                $("#idhidProcID").val("<% cwStr(SESSION("PROCID")) %>");
                asOpenPopupRegistrationPosLayer(0);
                break;

            case "imgCmdDownloadDocuments":    <%' 『資料DL』（コマンド） '%>
                asOpenPopupDownloadDocumentsLayer();
                break;

            case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
                asChangeKensakuDisplay();
                break;
            case "imgSearchDateFrom_Calender":  <%' 『更新日付(From)』（カレンダー） '%>
                apSearchDateFrom.showCalendar();
                break;
            case "imgSearchDateTo_Calender":    <%' 『更新日付(To)』（カレンダー） '%>
                apSearchDateTo.showCalendar();
                break;
            case "imgLastShusinDay_Calender":    <%' 『最終集信日』（カレンダー） '%>
                apLastShushinDay.showCalendar();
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

    <%'コード・指定方法 '%>
    $("#btnNarrowFormat").click(asRefreshUsableFormatWithMaker);
    $("input[name='nameConfig']").change(asChange_chkConfig_Disabled);
    $("input[name='nameYouto']").change(asControl_rdoOrder);
    
    <% 'POPUPのクローズ関数に機能追加' %>
    var funcOriginal = cfClosePopup;
    cfClosePopup = function() {
        if ($("#idhidCopyLayerWait").val() - 0 == 1){
            $("#idhidCopyLayerWait").val(0);
            $("#divRegistrationPosLayer").hide();
            afRefreshSelectBoxPosName_All();
            $("#divCopyAtOneTimeLayer").show();
        }
        else {
            funcOriginal();
        }
    }


    <%'表示初期化処理 '%>
    asInitialize(false);

    <%'検索結果を出力する場合の処理'%>
    asReDisplay_MeisaiSearchYet();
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
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
        <% 'フォーマットセレクトボックスは再取得' %>
        asRefreshUsableFormatWithMaker();
        <%'CSVダウンロード結果クリア'%>
        $("#idCSVDownloadResultCode").val(<% cwStr(P_CON_CSVDOWNLOAD_OK) %>);
    }
    <%'ロード時、検索済み情報（yetMode）が「検索済み（READY）」であれば、いったんクリア'%>
    if (csLoadCookie("SearchYetMode", <% cwStr(P_CON_SERCH_YET_MODE_OFF)%>) - 0 == <% cwStr(P_CON_SERCH_YET_MODE_READY) %> - 0){
        csSaveCookie("SearchYetMode", <% cwStr(P_CON_SERCH_YET_MODE_OFF)%>)
    }

    <%'表示制御 '%>
    apSearchDateFrom.setWeekName();
    apSearchDateTo.setWeekName();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdInsert]").show();
        $("img[name=imgCmdRegistrationPos]").show();
        $("img[name=imgCmdSearchAgain]").hide();
        $("img[name=imgCmdDownloadDocuments]").show();
        $("img[name=imgCmdCsvDownload]").hide();
        $("img[name=imgCmdBackToList]").hide();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }

    <%'クッキー値の適用 '%>
    asLoadCookies(); 
    
    <% '画面のオブジェクト活性非活性制御（Cookie値に対応した制御を実施）' %>
    asControl_rdoOrder();
    asChange_chkConfig_Disabled();

    <% 'CSVダウンロードのエラーメッセージ' %>
    if ($("#idCSVDownloadResultCode").val() - 0 == <% cwStr(P_CON_CSVDOWNLOAD_ERROR) %>) {
        alert("<% cwStr(P_CON_CSVDOWNLOAD_MSG_ERROR) %>");
    }
}

<%'
'************************************************************************
'*  JS関数名    : asLoadCookies
'*  機能概要    : クッキー値の一括ロード
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'************************************************************************
%>
function asLoadCookies(){

    <%'クッキー値の適用'%>
    $("input[name='nameYouto']").val([csLoadCookie("nameYouto", "0")]);
    
    $("input[name='nameSearch']").val([csLoadCookie("nameSearch", "0")]);
    $("input[name='nameConfig']").val([csLoadCookie("nameConfig", "1")]);
    $("#idchkConfig").prop("checked", csLoadCookie("idchkConfig", "0") + "" == "1");
    $("input[name='nameOrder']").val([csLoadCookie("nameOrder", "0")]);
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));

}

<%'
'************************************************************************
'*  JS関数名    : asChange_chkConfig_Disabled
'*  機能概要    : 「集信終了分を含む」チェックボックスの活性切替
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChange_chkConfig_Disabled(){
    if ($("#idrdoConfig_" + <% cwStr(P_CON_CONDITION_CONFIGURED) %>).prop("checked") == true) {
        $("#idchkConfig").prop("disabled", false);
        $("#idlblConfgCheck").prop("disabled", false);
    }
    else{
        $("#idchkConfig").prop("disabled", true);
        $("#idlblConfgCheck").prop("disabled", true);
    }
}


<%'
'************************************************************************
'*  JS関数名    : asControl_rdoOrder
'*  機能概要    : 用途切替時の、ソートラジオボタン制御
'*  引数        : なし
'*  備考        : 用途が「企業単位」の場合、ソート順に「最終集信」は不要
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asControl_rdoOrder(){
    if ($("#idrdoYouto_1").prop("checked") == true) {
        $("#idrdoOrder_2").prop("disabled", true);
        if ($("#idrdoOrder_2").prop("checked") == true){
            $("#idrdoOrder_0").prop("checked", true);
        }
    }
    if ($("#idrdoYouto_0").prop("checked") == true) {
        $("#idrdoOrder_2").prop("disabled", false);
    }
}

<%'
'************************************************************************
'*  JS関数名    : afCheckMultiSelect
'*  機能概要    : マルチ選択SELECTBOXの指定選択
'*  引数        : vstrObjectName        ：対象のセレクトボックスのID
'*              : vstrCSV               ：set対象CSV文字列
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afCheckMultiSelect(vstrObjectName, vstrCSV){
    var xIdxSelectBox;
    var xarrCSV = new Array();
    xarrCSV = vstrCSV.split(",");
    for (var xIdxArray in xarrCSV){
        for (xIdxSelectBox = 0; xIdxSelectBox < $("#" + vstrObjectName)[0].length; xIdxSelectBox++) {
            if (xarrCSV[xIdxArray] - 0 == $("#" + vstrObjectName)[0][xIdxSelectBox].value - 0) {
                $("#" + vstrObjectName)[0][xIdxSelectBox].selected = true;
            }
        }
    }
}


<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afValidateInput(){
    
    <% '店舗選択チェック' %>
    var xarrSelectedTenpo = $('select[id="idUsableTenpo"]').val();
    if (xarrSelectedTenpo != null) {
        <% 'NULLじゃないとき（選択あり時のみ）判定' %>
        for (var xIdx = 0; xIdx < xarrSelectedTenpo.length ; xIdx++) {
            if (xarrSelectedTenpo[xIdx] - 0 == -1 && xarrSelectedTenpo.length > 1) {
                alert("店舗「選択無し」は単独で選択してください");
                $("#idUsableTenpo").focus();
                return false ;
            }
        }
    }

    <% 'メーカー選択チェック' %>
    var xarrSelectedMaker = $('select[id="idselMaker"]').val();
    if (xarrSelectedMaker != null) {
        <% 'NULLじゃないとき（選択あり時のみ）判定' %>
        for (var xIdx = 0; xIdx < xarrSelectedMaker.length ; xIdx++) {
            if (xarrSelectedMaker[xIdx] == 0 && xarrSelectedMaker.length > 1) {
                alert("メーカー「選択無し」は単独で選択してください");
                $("#idselMaker").focus();
                return false ;
            }
        }
    }

    <% 'フォーマット選択チェック' %>
    var xarrSelectedFormat = $('select[id="idselFormat"]').val();
    if (xarrSelectedFormat != null) {
        <% 'NULLじゃないとき（選択あり時のみ）判定' %>
        for (var xIdx = 0; xIdx < xarrSelectedFormat.length ; xIdx++) {
            if (xarrSelectedFormat[xIdx] == -1 && xarrSelectedFormat.length > 1) {
                alert("フォーマット「選択無し」は単独で選択してください");
                $("#idselFormat").focus();
                return false ;
            }
        }
    }

    <% '日付妥当性チェック（いずれかに入力がある場合のみチェック）' %>
    var $xObjYear  = $("#dateLastShushinDay_Y");
    var $xObjMonth = $("#dateLastShushinDay_M");
    var $xObjDay   = $("#dateLastShushinDay_D");
    if ( $xObjYear.val() != "" || $xObjMonth.val() != "" || $xObjDay.val() != "" ) {
        if (!cfValidateIsDate_jQueryObj($xObjYear, $xObjMonth, $xObjDay)) {
            return false;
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
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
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
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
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
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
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
        ,url        : "../tmfk10/kensakuLoad_meisai.asp"
        ,data       : xDataMap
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
        apMeisaiParameter.addFormDefById("lngCurrentPage");
        apMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
        apMeisaiParameter.addFormDefById("strWorkCreateDate");
        apMeisaiParameter.addFormDefById("lngRecordCnt");
        apMeisaiParameter.addFormDefById("hidCurrentPage");
        apMeisaiParameter.addFormDefById("hidMaxPage");
        apMeisaiParameter.addFormDefById("strSourceId");

        <% '直接検索（戻る用）Cookie設定（検索が走るのでREADY状態）' %>
        csSaveCookie("SearchYetMode", <% cwStr(P_CON_SERCH_YET_MODE_READY)%>);

        if ($("#lngRecordCnt").val() - 0 != 0) {
            $("img[name=imgCmdCsvDownload]").show();
        }
        else{
            $("img[name=imgCmdCsvDownload]").hide();
        }

        asConsoleLog("明細ParameterObjの初期化完了");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        $("img[name=imgCmdCsvDownload]").hide();
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        $("img[name=imgCmdCsvDownload]").hide();
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write MSG_ERR057 %>");
        $("img[name=imgCmdCsvDownload]").hide();
        break;
    }
}

function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    $("img[name=imgCmdCsvDownload]").hide();
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <% '検索用のCookie値ロード' %>
    asLoadCookies();

    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}



<%'
'************************************************************************
'*  JS関数名    : asRefrshUsableFormatWithMaker
'*  機能概要    : フォーマット（POS種別）のSELECTBOXをメーカーで絞り込み(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asRefreshUsableFormatWithMaker(){
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    
    <%' パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["lngFormatMulti"] = 1;
    xDataMap["lngNoSelectNameOnOff"] = 1;
    xDataMap["strSelectBoxID"] = "idselFormat";
    asDebugShowMap(xDataMap, "asRefreshUsableFormatWithMaker");

    <%' 明細Divをクリア '%>
    $("#divUsableFormat").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divUsableFormat"
        ,name       : "asRefreshUsableFormatWithMaker"
        ,url        : "../tmfk10/refreshUsableFormatWithMaker_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            $("#divUsableFormat").html(responseText);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            $("#divUsableFormat").show();
            afAjaxWaitHide();
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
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
    xDataMap["lngCurrentPage"]  = xDataMap["hidCurrentPage"];
    xDataMap["nameYouto"]       = $("#hidYouto").val()
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tmfk10/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}


<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearchYet
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asReDisplay_MeisaiSearchYet() {
    var xlngCurrentPage ;
    var xlngDisplayCount ;
    if (csLoadCookie("SearchYetMode", <% cwStr(P_CON_SERCH_YET_MODE_OFF)%>) != <% cwStr(P_CON_SERCH_YET_MODE_ON)%> ) {
        return false;
    }
    <%'企業の初期値は検索前にセット（店舗セレクトの描画に使用するため）'%>
    $("#idUsableKigyo").val(csLoadCookie("idUsableKigyo", "0"));

    <% '検索開始' %>
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ値は自作（getDataMapは使用不可）'%>
    var xDataMap;

    xDataMap = {
        strLogName          : $("#strLogName").val() 
        , nameYouto         : csLoadCookie("nameYouto", "0")
        , idUsableKigyo     : csLoadCookie("idUsableKigyo", "0")
        , idUsableTenpo     : csLoadCookie("idUsableTenpo", "0")
        , nameSearch        : csLoadCookie("nameSearch", "0")
        , idselMaker        : csLoadCookie("idselMaker", "0")
        , idselFormat       : csLoadCookie("idselFormat", -1)
        , idselKeiro        : csLoadCookie("idselKeiro", "0")
        , dateLastShushinDay: csLoadCookie("dateLastShushinDay", "")
        , idselBeforeAfter  : csLoadCookie("idselBeforeAfter", "0")
        , nameConfig        : csLoadCookie("nameConfig", "1")
        , idchkConfig       : csLoadCookie("idchkConfig", "0")
        , nameOrder         : csLoadCookie("nameOrder", "0")
        , lngDisplayCount   : csLoadCookie("lngDisplayCount", "10")
        , lngCurrentPage    : csLoadCookie("lngCurrentPage", "1")
        , lngSearchYetMode  : <% cwStr(P_CON_SERCH_YET_MODE_ON)%>
    }

    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tmfk10/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });


}


<%'
'************************************************************************
'*  JS関数名    : afCsvDownload
'*  機能概要    : CSVダウンロード
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 検索後でないと使用不可（Validationを行うこと）
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afCsvDownload(){
    if (! afValidateCsvDownload() ){
        return false ;
    }
    <% 'CSVダウンロード用値を渡す' %>
    $("#hidCreateDate").val($("#strWorkCreateDate").val());
    $("#hidYoutoCSV").val($("#hidYouto").val());

    frmCsvDownload.submit();
    return  true ;

}

<%'
'************************************************************************
'*  JS関数名    : afValidateCsvDownload
'*  機能概要    : CSVダウンロードの入力チェック
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afValidateCsvDownload(){
    if ( $("#lngRecordCnt").val() - 0 == 0 ||!$("#lngRecordCnt").val() ) {
        alert("<% cwStr(P_CON_ALERT_MESSAGE_CSVDL_TARGET_NONE) %>");
        return false;
    }
    return true;
}

<%
'******
'*----- 集信履歴レイヤのJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : afValidateReceiveLayerFromLayer
'*  機能概要    : 入力チェック（集信履歴レイヤ、レイヤからの再表示時）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afValidateReceiveLayerFromLayer(){
    <% 'レイヤから呼び出された場合のValidate処理' %>

    <% '日付妥当性チェック（FROM、TO）' %>
    if (cfValidateIsDate_jQueryObj($("#dateSearchDateFrom_Y"), $("#dateSearchDateFrom_M"), $("#dateSearchDateFrom_D")) == false) {
        return false;
    }
    if (cfValidateIsDate_jQueryObj($("#dateSearchDateTo_Y"), $("#dateSearchDateTo_M"), $("#dateSearchDateTo_D")) == false) {
        return false;
    }
    
    <% '日付大小チェック' %>
    if (cfValidateDateCompare_jQueryObj($("#dateSearchDateFrom_Y"), $("#dateSearchDateFrom_M"), $("#dateSearchDateFrom_D"), $("#dateSearchDateTo_Y"), $("#dateSearchDateTo_M"), $("#dateSearchDateTo_D")) == false) {
        return false;
    }

    <% '範囲チェック（最大31日まで）' %>
    var xdateDateFrom = new Date($("#dateSearchDateFrom_Y").val(),$("#dateSearchDateFrom_M").val(), $("#dateSearchDateFrom_D").val());
    var xdateDateTo   = new Date($("#dateSearchDateTo_Y").val(),$("#dateSearchDateTo_M").val(), $("#dateSearchDateTo_D").val());
    var xdateDiffTime = xdateDateTo - xdateDateFrom;
    <% '86400000＝１日あたりのミリ秒' %>
    xdateDiffDate = xdateDiffTime / 86400000;   
    if (xdateDiffDate > 31) {
        alert("指定できる日付は最大31日間です");
        $("#dateSearchDateFrom_Y").focus();
        return false;
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asCallReceiveHistoryLayerFromList
'*  機能概要    : 集信履歴レイヤ表示呼び処理（一覧からのデータ選択）
'*  引数        : vKigyoCd：対象データの企業CD
'*              : vTenpoCd：対象データの店舗CD
'*              : vPosType：対象データのPOS種別
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asCallReceiveHistoryLayerFromList(vKigyoCd, vTenpoCd, vPosType){
    <%'一覧からCALLの場合、日付指定は無し'%>
    asOpenPopupReceiveHistoryLayer(vKigyoCd, vTenpoCd, vPosType, "", "")
}

<%'
'************************************************************************
'*  JS関数名    : asCallReceiveHistoryLayerFromLayer
'*  機能概要    : 集信履歴レイヤ表示呼び処理（再表示：日付取り直し）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asCallReceiveHistoryLayerFromLayer(){
    <%'レイヤからの再CALLの場合、日付指定あり'%>
    if (afValidateReceiveLayerFromLayer() == false) {
        return false;
    }
    var xstrDateFrom;
    var xstrDateTo;
    xstrDateFrom = $("#dateSearchDateFrom_Y").val() + "/" + $("#dateSearchDateFrom_M").val() + "/" + $("#dateSearchDateFrom_D").val();
    xstrDateTo   = $("#dateSearchDateTo_Y").val()   + "/" + $("#dateSearchDateTo_M").val()   + "/" + $("#dateSearchDateTo_D").val();
    asOpenPopupReceiveHistoryLayer($("#idKigyoCd").val(), $("#idTenpoCd").val(), $("#idPosType").val(), xstrDateFrom, xstrDateTo);
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupReceiveHistoryLayer
'*  機能概要    : 集信履歴レイヤ表示(ajax)
'*  引数        : vKigyoCd ：履歴表示対象の企業CD
'*              : vTenpoCd ：履歴表示対象の店舗CD
'*              : vPosType ：履歴表示対象のPOS種別
'*              : vDateFrom：履歴表示期間（FROM）
'*              : vDateTo  ：履歴表示期間（TO）
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asOpenPopupReceiveHistoryLayer(vKigyoCd, vTenpoCd, vPosType, vDateFrom, vDateTo){
    cfOpenPopup("divReceiveHistoyLayer", 0 , 0);
    <% 'レイヤの中身をいったん非表示' %>
    $("#divReceiveHistoyLayer").hide();
    $("#divMain_History").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    $("#idMessageBlock_History").hide();
    var xDataMap ;
    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idKigyoCd             : vKigyoCd
        , idTenpoCd             : vTenpoCd
        , idPosType             : vPosType
        , idWorkDateFrom        : vDateFrom
        , idWorkDateTo          : vDateTo
    }
    asDebugShowMap(xDataMap, "asOpenPopupReceiveHistoryLayer")
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divVariableField"
        ,name       : "asOpenPopupReceiveHistoryLayer"
        ,url        : "../tmfk10/openPopupReceiveHistoryLayer.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asOpenPopupReceiveHistoryLayer_success
        ,error      : asOpenPopupReceiveHistoryLayer_error
        ,complete   : asOpenPopupReceiveHistoryLayer_complete
    });
}

function asOpenPopupReceiveHistoryLayer_success(responseText, textStatus, jqXHR) {
    switch ($("#hidOpenPopupResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMain_History").show();

            <%'明細ParameterObjの初期化 '%>

            <%'changeの連結もここで定義 '%>
            
            $("#idSearchRedo").click(asCallReceiveHistoryLayerFromLayer);
            $("#dateSearchDateFrom_Y, #dateSearchDateFrom_M, #dateSearchDateFrom_D").change(apSearchDateFrom.setWeekName);
            $("#dateSearchDateTo_Y, #dateSearchDateTo_M, #dateSearchDateTo_D").change(apSearchDateTo.setWeekName);
            
            if ($("#hidOpenPopupResult").val() - 0 == <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>){
                asShowMessage_History("<% Response.Write MSG_INF007 %>");
            }
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_History("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_History("<% Response.Write MSG_ERR057 %>");
            break;
    }
}

function asOpenPopupReceiveHistoryLayer_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_History("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMain_History").html(responseText);
    $("#divMain_History").show();
    <%End If%>
}
function asOpenPopupReceiveHistoryLayer_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    $("#divReceiveHistoyLayer").show();
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asShowMessage_History
'*  機能概要    : 指定メッセージを表示する（集信履歴表示レイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asShowMessage_History(vMessage) {
    $("#spanMessage_History").html(vMessage);
    $("#idMessageBlock_History").show();
    afAjaxWaitHide();
}


<%
'******
'*----- 複写レイヤのJavascript関数
'******
%>
<%
'************************************************************************
'*  JS関数名    : afValidateCopyAtOneTimeLayer_Search
'*  機能概要    : 入力チェック（複写レイヤ検索時）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afValidateCopyAtOneTimeLayer_Search(){
    <% 'Validate処理' %>

    <% '企業SELECT' %>
    <% '必須選択' %>
    if ( $("#idUsableKigyoCopyLayer").val() == 0 ){
        alert("企業を選択してください");
        $("#idUsableKigyoCopyLayer").focus();
        return false ;
    }

    <% '店舗（選択しているradioの値によりチェック内容変更）' %>
    var xlngSelectedRadio = $("input[name='nameTenpoChoices']:checked").val();
    switch (xlngSelectedRadio - 0){
        case <% cwStr(P_CON_TENPO_CHOICES_SOLO) %> :
        case <% cwStr(P_CON_TENPO_CHOICES_FORWARDMATCH) %> :
        case <% cwStr(P_CON_TENPO_CHOICES_RANGE) %> :
            <% 'Fromのチェック' %>       
            <% '数値チェック(4,0) '%>
            $xObj = $("#idTenpoCdFrom");
            if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
                return false;
            }
            break;
    }
    switch (xlngSelectedRadio - 0) {
        case <% cwStr(P_CON_TENPO_CHOICES_RANGE) %> :
            <% 'Toのチェック' %>       
            <% '数値チェック(4,0) '%>
            $xObjFrom = $("#idTenpoCdFrom");
            $xObjTo = $("#idTenpoCdTo");
            if (!cfValidateIsNumeric2_jQueryObj($xObjTo, 4, 0)) {
                return false;
            }
            <% 'From-Toの大小チェック' %>
            if (!cfValidateNumCompare_jQueryObj($xObjFrom, $xObjTo) ){
                return false;
            }   
            break;
    }
    switch (xlngSelectedRadio - 0){
        case <% cwStr(P_CON_TENPO_CHOICES_MULTI) %> :
            <% 'Multiのチェック' %>       
            $xObj = $("#idTenpoCdMulti");
            var xtenpoSplit;
            var xIdx;
            xtenpoSplit = $xObj.val().split("\n");
            for (xIdx = 0; xIdx < xtenpoSplit.length ; xIdx++) {
                if ( !isFinite(xtenpoSplit[xIdx].trim()) ) {
                    alert("店舗複数指定の場合、１行につき１店舗（数値４桁）で入力してください");
                    $xObj.focus();
                    return false ;
                }
                if(  xtenpoSplit[xIdx].length > 4 || xtenpoSplit[xIdx].length == 0 ) {
                    alert("店舗複数指定の場合、１行につき１店舗（数値４桁）で入力してください");
                    $xObj.focus();
                    return false ;
                }
            }
            break;
    }

    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateCopyAtOneTimeLayer_Commit
'*  機能概要    : 入力チェック（複写レイヤ更新時）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
%>
function afValidateCopyAtOneTimeLayer_Commit(){
    <% 'Validate処理' %>
    var xIdx;
    var xIdxSub;
    var xResult;

    if ( $("#idListRowCount").val() == 0 ) {
        <% '対象無しのため終了' %>
        return false;
    }

    <% 'チェックボックス１つ以上チェックありか' %>
    xResult = false;
    for (xIdx = 0; xIdx < $("#idListRowCount").val() ; xIdx++) {
        if ( $("#idCheckCopyTo_" + xIdx).prop("checked") ){
            xResult = true;
            break;
        }
    }

    if (xResult == false) {
        alert("複写先を１つ以上選択してください");
        $("#idCheckCopyTo_0").focus();
        return false;
    }

    <% '端末番号についてのValidation' %>
    <% '数値チェック（シャープ、FA、Airレジは除外）' %>
    for (xIdx = 0; xIdx < $("#idListRowCount").val() ; xIdx++) {
        if ( $("#idCheckCopyTo_" + xIdx).prop("checked") ){
            switch ($("#idPosTypeCopyFrom").val() - 0) {
                case <% cwStr(P_CON_POSTYPE_SHARP) %>:
                case <% cwStr(P_CON_POSTYPE_FOODADDRESS) %>:
                case <% cwStr(P_CON_POSTYPE_AIRREG) %>:
                    break;
                default:
                    if ($("#idTextTanmatsuNo_" + xIdx)[0]) {
                        <% 'TRIMしてからチェック' %>
                        $("#idTextTanmatsuNo_" + xIdx).val($("#idTextTanmatsuNo_" + xIdx).val().trim());
                        if (!cfValidateIsNumeric2_jQueryObj($("#idTextTanmatsuNo_" + xIdx), 4, 0)) {
                            return false;
                        }
                    }
                    break;
            }
        }
    }
    switch ($("#idPosTypeCopyFrom").val() - 0) {
        case <% cwStr(P_CON_POSTYPE_SHARP) %>:
        case <% cwStr(P_CON_POSTYPE_FOODADDRESS) %>:
        case <% cwStr(P_CON_POSTYPE_CXD) %>:
        case <% cwStr(P_CON_POSTYPE_DEJIJAPAN) %>:
        case <% cwStr(P_CON_POSTYPE_SUMAREG) %>:
        case <% cwStr(P_CON_POSTYPE_AIRREG) %>:
            <% 'シャープ、FA、CXD、デジジャパン、スマレジ、Airレジ時のみ実施' %>

            <% '端末番号／POS店舗コードの名称確定' %>
            var xstrNameTanmatsuOrPosTenpo = "";
            var xstrNamePosKigyo = "";
            var xstrNamePosKigyoAndTanmatsu = "";
            switch ($("#idPosTypeCopyFrom").val() - 0) {
                case <% cwStr(P_CON_POSTYPE_SHARP) %>:
                case <% cwStr(P_CON_POSTYPE_FOODADDRESS) %>:
                    xstrNameTanmatsuOrPosTenpo = "端末番号";
                    break;
                case <% cwStr(P_CON_POSTYPE_SUMAREG) %>:
                    xstrNameTanmatsuOrPosTenpo = "スマレジ店舗ID";
                    break;
                case <% cwStr(P_CON_POSTYPE_AIRREG) %>:
                    xstrNameTanmatsuOrPosTenpo = "AirレジAPIトークン";
                    xstrNamePosKigyo = "AirレジAPIキー";
                    xstrNamePosKigyoAndTanmatsu = "AirレジAPIキー・APIトークン";
                    break;
                default:
                    xstrNameTanmatsuOrPosTenpo = "POS店舗コード";
                    break;
            }

            if ($("#idPosTypeCopyFrom").val() - 0 != <% cwStr(P_CON_POSTYPE_DEJIJAPAN) %>){
                for (xIdx = 0; xIdx < $("#idListRowCount").val() ; xIdx++) {
                    <% '複写対象に対するPOS企業CD/端末番号指定有無' %>
                    if ( $("#idCheckCopyTo_" + xIdx).prop("checked") ) {
                        if ( $("#idTextPosKigyoCd_" + xIdx).val() + "" == ""){
                            alert("複写する店舗の" + xstrNamePosKigyo + "を入力してください");
                            $("#idTextPosKigyoCd_" + xIdx).focus();
                            return false;

                        }else if ( $("#idTextTanmatsuNo_" + xIdx).val() + "" == ""){
                            alert("複写する店舗の" + xstrNameTanmatsuOrPosTenpo + "を入力してください");
                            $("#idTextTanmatsuNo_" + xIdx).focus();
                            return false;
                        }
                        <% 'マイナスチェック' %>
                        if ( cfValidateMinus_jQueryObj($("#idTextTanmatsuNo_" +xIdx)) == false ){ 
                            return false;
                        }
                    }
                }
            }

            <% 'コピー対象間の重複チェック（画面入力同士の重複チェック）' %>
            for (xIdx = 0; xIdx < $("#idListRowCount").val() ; xIdx++) {
                if ($("#idCheckCopyTo_" + xIdx).prop("checked")){
                    if ($("#idPosTypeCopyFrom").val() - 0 == <% cwStr(P_CON_POSTYPE_AIRREG) %>) {
                        for (xIdxSub = xIdx + 1; xIdxSub < $("#idListRowCount").val() ; xIdxSub++) {
                            if ($("#idCheckCopyTo_" + xIdxSub).prop("checked") 
                                && $("#idTextPosKigyoCd_" + xIdx).val() == $("#idTextPosKigyoCd_" + xIdxSub).val() && $("#idTextPosKigyoCd_" + xIdx).val() != ""
                                && $("#idTextTanmatsuNo_" + xIdx).val() == $("#idTextTanmatsuNo_" + xIdxSub).val() && $("#idTextTanmatsuNo_" + xIdx).val() != ""){
                                alert("入力したAirレジ" + xstrNamePosKigyoAndTanmatsu +"が重複しています");
                                $("#idTextPosKigyoCd_" + xIdxSub).focus();
                                return false;
                            }
                        }

                    } else {
                        for (xIdxSub = xIdx + 1; xIdxSub < $("#idListRowCount").val() ; xIdxSub++) {
                            if ($("#idCheckCopyTo_" + xIdxSub).prop("checked") && $("#idTextTanmatsuNo_" + xIdx).val() == $("#idTextTanmatsuNo_" + xIdxSub).val() && $("#idTextTanmatsuNo_" + xIdx).val() != ""){
                                alert("入力した" + xstrNameTanmatsuOrPosTenpo + "が重複しています");
                                $("#idTextTanmatsuNo_" + xIdxSub).focus();
                                return false;
                            }
                        }
                    }

                }
            }

            <% 'コピー対象と登録済み番号の重複チェック' %>
            for (xIdx = 0; xIdx < $("#idListRowCount").val() ; xIdx++) {
                if ($("#idCheckCopyTo_" + xIdx).prop("checked") && $("#idCheckCopyTo_" + xIdx).prop("checked") && $("#idhidTanmatsuNoCannotUse_" + xIdx).val() - 0 == 1){
                    if ($("#idPosTypeCopyFrom").val() - 0 == <% cwStr(P_CON_POSTYPE_AIRREG) %>) {
                        alert("入力した" + xstrNamePosKigyoAndTanmatsu + "はすでに使用されています");
                        $("#idTextPosKigyoCd_" + xIdx).focus();
                    } else {
                        alert("入力した" + xstrNameTanmatsuOrPosTenpo + "はすでに使用されています");
                        $("#idTextTanmatsuNo_" + xIdx).focus();
                    }
                    return false;
                }
            }

            break;
        default:
            break;
    }

    <% 'POS機種名が空白にならないようチェック（コピー元が「空白」で、選択が「変更なし」の場合をはじく）' %>
    <% 'POS端末登録がない場合は機種名が空白でも可 %>
    if ($("#PosNameCopyFrom").val() == "") {
        for (xIdx = 0; xIdx < $("#idListRowCount").val() - 0; xIdx++) {
            if ( $("#idCheckCopyTo_" + xIdx).prop("checked") && $("#idSelectPosRechoice_" + xIdx).val() == "" && $("#idSelectPosRechoice_" + xIdx).children().length > 1){
                alert("機種名を選択してください");
                $("#idSelectPosRechoice_" + xIdx).focus();
                return false;
            }
        }
    }

    return true;
}

<%
'************************************************************************
'*  JS関数名    : asOpenPopupCopyAtOneTimeLayer_Init
'*  機能概要    : 複写レイヤ表示（初期表示）
'*  引数        : vKigyoCd：コピー元企業CD
'*              : vTenpoCd：コピー元店舗CD
'*              : vPosType：コピー元POS種別
'*              : vPosType：コピー元ﾒｰｶｰCD
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asOpenPopupCopyAtOneTimeLayer_Init(vKigyoCd, vTenpoCd, vPosType, vMakerCd){
    <% '検索モードを設定して起動' %>
    $("#idSyoriMode").val(<% cwStr(P_CON_COPY_SYORIMODE_NORMAL) %>);
    asOpenPopupCopyAtOneTimeLayer(vKigyoCd, vTenpoCd, vPosType, vMakerCd)
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupCopyAtOneTimeLayer_Search
'*  機能概要    : 複写レイヤ表示（検索）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asOpenPopupCopyAtOneTimeLayer_Search(){
    if ( !afValidateCopyAtOneTimeLayer_Search() ) {
        return false;
    }

    <% '検索モードを設定して起動' %>
    $("#idSyoriMode").val(<% cwStr(P_CON_COPY_SYORIMODE_SEARCH) %>);
    asOpenPopupCopyAtOneTimeLayer($("#idKigyoCdCopyFrom").val(), $("#idTenpoCdCopyFrom").val(), $("#idPosTypeCopyFrom").val(), $("#idMakerCdCopyFrom").val());
}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupCopyAtOneTimeLayer_Commit
'*  機能概要    : 複写レイヤ表示_更新して再表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asOpenPopupCopyAtOneTimeLayer_Commit(){
    if ( !afValidateCopyAtOneTimeLayer_Commit() ){
        return false;
    }
    if (!confirm("一括複写を行います。\n設定済みの店舗の場合上書を行いますがよろしいですか？")) {
        return false;
    }

    $(window).scrollTop(0);
    <% '更新モードを設定して起動' %>
    $("#idSyoriMode").val(<% cwStr(P_CON_COPY_SYORIMODE_COMMIT) %>);
    asOpenPopupCopyAtOneTimeLayer($("#idKigyoCdCopyFrom").val(), $("#idTenpoCdCopyFrom").val(), $("#idPosTypeCopyFrom").val(), $("#idMakerCdCopyFrom").val());
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupCopyAtOneTimeLayer
'*  機能概要    : 複写レイヤ表示(ajax)
'*  引数        : vKigyoCd：企業CD（コピー元情報）
'*  引数        : vTenpoCd：店舗CD（コピー元情報）
'*  引数        : vPosType：POS種別（コピー元情報）
'*  引数        : vMakerCd：ﾒｰｶｰCD（コピー元情報）
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
%>
function asOpenPopupCopyAtOneTimeLayer(vKigyoCd, vTenpoCd, vPosType, vMakerCd){
    cfOpenPopup("divCopyAtOneTimeLayer", 0 , 0);
    <% 'レイヤの中身、メッセージを非表示' %>
    $("#divCopyAtOneTimeLayer").hide();
    $("#divMain_CopyAtOneTime").hide();
    $("#idMessageBlock_CopyAtOneTime").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();

    apCopyLayerParameter = cfCreateParameterObj("divMain_CopyAtOneTime");
    var xDataMap = apCopyLayerParameter.getDataMap();
    xDataMap["strLogName"]       = $("#strLogName").val();
    xDataMap["idKigyoCd"]        = vKigyoCd ;
    xDataMap["idTenpoCd"]        = vTenpoCd ;
    xDataMap["idPosType"]        = vPosType ;
    xDataMap["idMakerCd"]        = vMakerCd ;
    xDataMap["idSyoriMode"]      = $("#idSyoriMode").val();

    <%'POS機種名は全角文字でセレクトボックスのため、個別に全角処理'%>
    var xIdx;
    for (xIdx = 0; xIdx < $("#idListRowCount").val() - 0; xIdx++) {
        if ($("#idSelectPosRechoice_" + xIdx)[0]) {
            xDataMap["idSelectPosRechoice_" + xIdx] = afAjaxSearch_EscapeSJIS(xDataMap["idSelectPosRechoice_" + xIdx]);
        }
    }
    
    asDebugShowMap(xDataMap, "asOpenPopupCopyAtOneTimeLayer");
    <%' Ajax実行(初期とそれ以外で対象divが異なる) '%>
    if ($("#idSyoriMode").val() == <% cwStr(P_CON_COPY_SYORIMODE_NORMAL) %>) {
        csAspitLoad( {
            selector   : "#divVariableFieldCopy"
            ,name       : "asOpenPopupCopyAtOneTimeLayer"
            ,url        : "../tmfk10/openPopupCopyAtOneTimeLayer.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : asOpenPopupCopyAtOneTimeLayer_success
            ,error      : asOpenPopupCopyAtOneTimeLayer_error
            ,complete   : asOpenPopupCopyAtOneTimeLayer_complete
        });
    }else{
        csAspitLoad( {
            selector   : "#divsearchResult_Copy"
            ,name       : "asOpenPopupCopyAtOneTimeLayer"
            ,url        : "../tmfk10/openPopupCopyAtOneTimeLayer.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : asOpenPopupCopyAtOneTimeLayer_success
            ,error      : asOpenPopupCopyAtOneTimeLayer_error
            ,complete   : asOpenPopupCopyAtOneTimeLayer_complete
        });
    }
}

function asOpenPopupCopyAtOneTimeLayer_success(responseText, textStatus, jqXHR) {
    switch ($("#hidOpenPopupResultCopy").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMain_CopyAtOneTime").show();

            <%'明細ParameterObjの初期化 '%>

            <%'処理連結もここで定義 '%>
            if ($("#idSyoriMode").val() == <% cwStr(P_CON_COPY_SYORIMODE_NORMAL) %>) {
                $("#imgBtnCopySearch").click(asOpenPopupCopyAtOneTimeLayer_Search);
                $("#idTenpoChoices_0, #idTenpoChoices_1, #idTenpoChoices_2, #idTenpoChoices_3").change(asChange_TenpoTextBoxUsable);
            }

            if ($("#idSyoriMode").val() == <% cwStr(P_CON_COPY_SYORIMODE_SEARCH) %>) {
                $("#imgBtnCommit_top, #imgBtnCommit_bottom").click(asOpenPopupCopyAtOneTimeLayer_Commit);
                $("#imgBtnAllSelect").click(asCheckCopyToAllSelect);
                $("#imgBtnAllCancel").click(asCheckCopyToAllCancel);
                $("#imgBtnAddPos"   ).click(asOpenPopupRegistrationPosLayer_AtCopy);
            }
            if ($("#idSyoriMode").val() == <% cwStr(P_CON_COPY_SYORIMODE_COMMIT) %>){
                if ($("#idResultSotsu").val() - 0 == 0) {
                    asShowMessage_Copy("<% = (P_CON_COMMITMESSAGE_SOTSUERROR) %>");
                }
                else{
                    asShowMessage_Copy("<% Response.Write MSG_INF022 %>");
                }
            }

            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            $("#divMain_CopyAtOneTime").show();
            asShowMessage_Copy("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Copy("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Copy("<% Response.Write MSG_ERR057 %>");
            break;
    }
}

function asOpenPopupCopyAtOneTimeLayer_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_Copy("<% Response.Write MSG_ERR057 %>");
    <% If agblnDebugMode Then %>
    <%'エラー内容を明細部に表示 '%>
    $("#divMain_CopyAtOneTime").html(responseText);
    $("#divMain_CopyAtOneTime").show();
    <% End If %>
    }
function asOpenPopupCopyAtOneTimeLayer_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    $("#divCopyAtOneTimeLayer").show();
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupRegistrationPosLayer_AtCopy
'*  機能概要    : 複写レイヤからのPOS端末登録レイヤ表示処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asOpenPopupRegistrationPosLayer_AtCopy() {
    <% 'コピー画面からのレイヤ起動設定' %>
    $("#idhidCopyLayerWait").val(1);
    <% '自レイヤhidden' %>
    $("#divCopyAtOneTimeLayer").hide();
    asOpenPopupRegistrationPosLayer($("#idMakerCdCopyFrom").val());
}

<%'
'************************************************************************
'*  JS関数名    : asChange_TenpoTextBoxUsable
'*  機能概要    : 店舗テキストボックスの使用可不可を切り替え
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChange_TenpoTextBoxUsable() {
    var xlngSelectedRadio = $("input[name='nameTenpoChoices']:checked").val();
    switch (xlngSelectedRadio - 0)  {
        case 0:      <% '値指定' %>
            $("#idTenpoCdFrom" ).css("display", "inline");
            $("#idTenpoCdMulti").css("display", "none");
            $("#idTenpoCdTo"   ).css("display", "inline");
            $("#idTenpoCdFrom" ).prop("disabled", false);
            $("#idTenpoCdMulti").prop("disabled", true);
            $("#idTenpoCdTo"   ).prop("disabled", true);
            break;
        case 1:      <% '複数指定' %>
            $("#idTenpoCdFrom" ).css("display", "none");
            $("#idTenpoCdMulti").css("display", "inline");
            $("#idTenpoCdTo"   ).css("display", "inline");
            $("#idTenpoCdFrom" ).prop("disabled", true);
            $("#idTenpoCdMulti").prop("disabled", false);
            $("#idTenpoCdTo"   ).prop("disabled", true);
            break;
        case 2:      <% '前方一致' %>
            $("#idTenpoCdFrom" ).css("display", "inline");
            $("#idTenpoCdMulti").css("display", "none");
            $("#idTenpoCdTo"   ).css("display", "inline");
            $("#idTenpoCdFrom" ).prop("disabled", false);
            $("#idTenpoCdMulti").prop("disabled", true);
            $("#idTenpoCdTo"   ).prop("disabled", true);
            break;
        case 3:      <% '範囲指定' %>
            $("#idTenpoCdFrom" ).css("display", "inline");
            $("#idTenpoCdMulti").css("display", "none");
            $("#idTenpoCdTo"   ).css("display", "inline");
            $("#idTenpoCdFrom" ).prop("disabled", false);
            $("#idTenpoCdMulti").prop("disabled", true);
            $("#idTenpoCdTo"   ).prop("disabled", false);
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asCheckCopyToAllSelect
'*  機能概要    : 複写全選択
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asCheckCopyToAllSelect(){
    var xIdx = 0;
    for (var xIdx = 0; xIdx < $("#idListRowCount").val() ; xIdx++) {
        $("#idCheckCopyTo_" + xIdx).prop("checked", true);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asCheckCopyToAllCancel
'*  機能概要    : 複写全選択解除
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asCheckCopyToAllCancel(){
    var xIdx = 0;
    for (var xIdx = 0; xIdx < $("#idListRowCount").val() ; xIdx++) {
        $("#idCheckCopyTo_" + xIdx).prop("checked", false);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Copy
'*  機能概要    : 指定メッセージを表示する（複写レイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asShowMessage_Copy(vMessage) {
    $("#spanMessage_CopyAtOneTime").html(vMessage);
    $("#idMessageBlock_CopyAtOneTime").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asValidateTanmatsNoDuplicate
'*  機能概要    : 端末番号の重複チェック（対DB）（複写レイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asSetTanmatsuNoDuplicate(vIdx){
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap;
    if ($("#idTextTanmatsuNo_" + vIdx).val() + "" == ""){
        <% '未入力時は処理しない' %>
        <% 'POS種別がデジジャパンの場合、空白設定は重複無し扱い' %>
        if ($("#idPosTypeCopyFrom").val() - 0 == <% cwStr(P_CON_POSTYPE_DEJIJAPAN) %>){
            $("#idhidTanmatsuNoCannotUse_" + vIdx).val(0);
        }
        return false;
    }
    afAjaxWaitShow();

    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idKigyoCd             : $("#idHiddenKigyoCd_" + vIdx).val()
        , idTenpoCd             : $("#idHiddenTenpoCd_" + vIdx).val()
        , idPosType             : $("#idPosTypeCopyFrom").val()
        , idPosKigyoCd          : $("#idPosKigyoCdFrom").val()
        , idTanmatsuNoTarget    : $("#idTextTanmatsuNo_" + vIdx).val()
    }
    asConsoleLog("パラメータ取得完了");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asSetTanmatsuNoDuplicate"
        ,url        : "../tmfk10/checkTanmatsuNoDuplicate_ajax.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <% 'hiddenに値をもたせておく（エラーチェック時に使用する）' %>
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <% '重複なし' %>
                $("#idhidTanmatsuNoCannotUse_" + vIdx).val(0);
            }
            else if (json.lngResultCode == <% cwStr(P_CON_RESULT_COPY_CODE_DUPE) %>) {
                <% '重複あり' %>
                $("#idhidTanmatsuNoCannotUse_" + vIdx).val(1);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Copy("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            afAjaxWaitHide();
        }
    });
    
}

<%'
'************************************************************************
'*  JS関数名    : afRefreshSelectBoxPosName_All
'*  機能概要    : POS機種選択セレクトボックスの再描画
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
var xarrSelectedPosName = new Array();
function afRefreshSelectBoxPosName_All(){
    <% '選択しているPOS名を保持' %>
    for(var xIdx = 0; xIdx < $("#idListRowCount").val() - 0; xIdx++){
        xarrSelectedPosName[xIdx] = $("#idSelectPosRechoice_" + xIdx).val();
    }
    afRefreshSelectBoxPosName();
}

<%'
'************************************************************************
'*  JS関数名    : afRefreshSelectBoxPosName
'*  機能概要    : POS機種選択セレクトボックスの再描画（ajax処理、Callback）
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>

function afRefreshSelectBoxPosName(){
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap;

    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idMakerCd             : $("#idMakerCdCopyFrom").val()
    }
    asConsoleLog("パラメータ取得完了");
    asConsoleLog("Ajax実行");

    csAspitLoad({
        selector   : ".classSelectPosRechoice"
        ,name       : "afRefreshSelectBoxPosName"
        ,url        : "../tmfk10/refreshSelectBoxPosName_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : afRefreshSelectBoxPosName_success
        ,error      : afRefreshSelectBoxPosName_error
        ,complete   : afRefreshSelectBoxPosName_complete
    });
}

function afRefreshSelectBoxPosName_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <% '選択していたPOS名を復帰' %>
            for(var xIdx = 0; xIdx < $("#idListRowCount").val() - 0; xIdx++){
                $("#idSelectPosRechoice_" + xIdx).val(xarrSelectedPosName[xIdx]);
            }
            break;
        case <% cwStr(P_CON_RESULT_CODE_FINISH) %>:
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Copy("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Copy("<% Response.Write MSG_ERR057 %>");
            break;
    }
}

function afRefreshSelectBoxPosName_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_Copy("<% Response.Write MSG_ERR057 %>");
}
function afRefreshSelectBoxPosName_complete(responseText, textStatus, jqXHR) {
}

<%'
'************************************************************************
'*  JS関数名    : asSetPosKigyoCdTanmatsuNoDuplicate
'*  機能概要    : POS企業CDと端末番号の組み合わせ（Airレジ用）の重複チェック（対DB）（複写レイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'************************************************************************
%>
function asSetPosKigyoCdTanmatsuNoDuplicate(vIdx){
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    var xDataMap;
    if ($("#idTextPosKigyoCd_" + vIdx).val() + "" == "" || $("#idTextTanmatsuNo_" + vIdx).val() + "" == ""){
        <% '未入力時は処理しない' %>
        return false;
    }
    afAjaxWaitShow();

    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idKigyoCd             : $("#idHiddenKigyoCd_" + vIdx).val()
        , idTenpoCd             : $("#idHiddenTenpoCd_" + vIdx).val()
        , idPosType             : $("#idPosTypeCopyFrom").val()
        , idPosKigyoCdTarget    : $("#idTextPosKigyoCd_" + vIdx).val()
        , idTanmatsuNoTarget    : $("#idTextTanmatsuNo_" + vIdx).val()
    }
    asConsoleLog("パラメータ取得完了");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asSetPosKigyoCdTanmatsuNoDuplicate"
        ,url        : "../tmfk10/checkPosKigyoCdTanmatsuNoDuplicate_ajax.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <% 'hiddenに値をもたせておく（エラーチェック時に使用する）' %>
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <% '重複なし' %>
                $("#idhidTanmatsuNoCannotUse_" + vIdx).val(0);
            }
            else if (json.lngResultCode == <% cwStr(P_CON_RESULT_COPY_CODE_DUPE) %>) {
                <% '重複あり' %>
                $("#idhidTanmatsuNoCannotUse_" + vIdx).val(1);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Copy("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            afAjaxWaitHide();
        }
    });
    
}


<%
'******
'*----- 資料DLレイヤのJavascript関数
'******
%>
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupDownloadDocumentsLayer
'*  機能概要    : 資料DLレイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asOpenPopupDownloadDocumentsLayer(){

    $(window).scrollTop(0);
    $(window).scrollLeft(0);

    cfOpenPopup("divDownloadDocumentsLayer", 0 , 0);
    <% 'レイヤの中身、メッセージを非表示' %>
    $("#divDownloadDocumentsLayer").hide();
    $("#divMain_DownloadDocuments").hide();
    $("#idMessageBlock_DownloadDocuments").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();

    apDownloadDocumentsParameter = cfCreateParameterObj("divMain_DownloadDocuments");
    var xDataMap = apDownloadDocumentsParameter.getDataMap();

    asDebugShowMap(xDataMap, "asOpenPopupDownloadDocumentsLayer");
    <%' Ajax実行 '%>
    csAspitLoad( {
        selector   : "#divVariableFieldDownloadDocuments"
        ,name       : "asOpenPopupDownloadDocumentsLayer"
        ,url        : "../tmfk10/openPopupDownloadDocumentsLayer.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asOpenPopupDownloadDocumentsLayer_success
        ,error      : asOpenPopupDownloadDocumentsLayer_error
        ,complete   : asOpenPopupDownloadDocumentsLayer_complete
});
}

function asOpenPopupDownloadDocumentsLayer_success(responseText, textStatus, jqXHR) {
    switch ($("#hidOpenPopupResultDownload").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMain_DownloadDocuments").show();

            break;
        case <% cwStr(P_CON_RESULT_CODE_FINISH) %>:
            <% '完了' %>
            asShowMessage_Download("<% Response.Write MSG_INF001 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_Download("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage_Download("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Download("<% Response.Write MSG_ERR057 %>");
            break;
    }
}

function asOpenPopupDownloadDocumentsLayer_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage_Download("<% Response.Write MSG_ERR057 %>");
    <% If agblnDebugMode Then %>
    <%'エラー内容を明細部に表示 '%>
    $("#divMain_RegistrationDownload").html(responseText);
    $("#divMain_RegistrationDownload").show();
    <% End If %>
    }
function asOpenPopupDownloadDocumentsLayer_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    $("#divDownloadDocumentsLayer").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Download
'*  機能概要    : 指定メッセージを表示する（資料DLレイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asShowMessage_Download(vMessage) {
    $("#spanMessage_DownloadDocuments").html(vMessage);
    $("#idMessageBlock_DownloadDocuments").show();
    afAjaxWaitHide();
}


<%
'************************************************************************
'*  JS関数名    : asLoadTargetData
'*  機能概要    : 選択したデータで登録画面（更新画面）を開く
'*  引数        : vKigyoCd：企業CD
'*              : vTenpoCd：店舗CD
'*              : vPosType：POS種別
'*              : vKeiroCd：経路CD
'*  備考        : クッキーに値を渡して登録画面を「更新」モードでSUBMIT
'*              : クッキー値は登録画面側jsで読み込むこと
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asLoadTargetData(vKigyoCd, vTenpoCd, vPosType, vKeiroCd){
    csSaveCookie("selectedKigyoCd", vKigyoCd);
    csSaveCookie("selectedTenpoCd", vTenpoCd);
    csSaveCookie("selectedPosType", vPosType);
    csSaveCookie("selectedKeiroCd", vKeiroCd);

    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);

    <%'処理モード設定 '%>
    $("#hidShoriMode").val( "<% cwStr(P_CON_SHORI_MODE_KOUSHIN) %>" );

    <%'切り替え（submit）%>            
    frmReload.submit();

}

// -->
</script>
<%
End Sub
%>
