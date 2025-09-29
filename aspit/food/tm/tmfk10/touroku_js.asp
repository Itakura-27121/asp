<!-- touroku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : touroku_js.asp
'*  機能概要    : 登録画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 21.11.2  No.215 スマレジとの売上連携対応（s-1091） by 西野
'*              : Rev 25.9.17 V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'************************************************************************


Sub asCreateJavascriptHtml_Touroku(vLoadMode)
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Touroku() 
'*  機能概要    : 登録画面のJavascriptを出力する
'*  引数        : vLoadMode: 0：初期表示、1：ロードデータあり
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    '店舗セレクト・検索レイヤを使用
    Call csIncludeTenpo_tmfk10_SelectHeader_Param("idUsableTenpoNew", agblnDebugMode)
    Call csIncludeTenpo_tmfk10_SearchHeader_Param(False, agblnDebugMode)
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apTourokuParameter;
var apMeisaiParameter;
var apInsertParameter;
var apShushinEndDay;
var apNewTaxTypeStartDay;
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
    apTourokuParameter = cfCreateParameterObj("frmTouroku");
    apTourokuParameter.addCookieDef("lngDisplayCount");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apShushinEndDay = cfCreateDateObj("dateShushinEndDay", "集信終了日");
    apShushinEndDay.setWeekNameFunc = apShushinEndDay.setWeekName;
    apShushinEndDay.setWeekName = asChangeShushinEndDay;

    apNewTaxTypeStartDay = cfCreateDateObj("dateNewTaxTypeStartDay", "新税種類開始日");
    apNewTaxTypeStartDay.setWeekNameFunc = apNewTaxTypeStartDay.setWeekName;
    apNewTaxTypeStartDay.setWeekName = asChangeNewTaxTypeStartDay;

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
            break;

        case "imgCmdInsert":    <%'『新規登録』（コマンド） '%>
            if ($("#hidMeisaiSearchResult").val() - 0 == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %> ) {
                if (!confirm(MSG_COMF010)) {
                    break;
                }
            }
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'処理モード設定 '%>
            $("#hidShoriMode").val( "<% cwStr(P_CON_SHORI_MODE_TOUROKU) %>" );

            <%'切り替え（submit）%>            
            frmReload.submit();

            break;

        case "imgCmdSearchAgain": <%'『再検索』（コマンド）検索画面の初期表示' %>
            if ($("#hidMeisaiSearchResult").val() - 0 == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %> ) {
                if (!confirm(MSG_COMF010)) {
                    break;
                }
            }
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'処理モード設定 '%>
            $("#hidShoriMode").val( "<% cwStr(P_CON_SHORI_MODE_KENSAKU) %>" );

            <%'検索画面表示モードを「未検索」へ'%>
            asSetSearchYetMode_Off();

            <%'切り替え（submit）%>            
            frmReload.submit();

            break;

        case "imgCmdBackToList": <%'『一覧表示へ戻る』（コマンド）検索画面の検索結果表示' %>
            if ($("#hidMeisaiSearchResult").val() - 0 == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %> ) {
                if (!confirm(MSG_COMF010)) {
                    break;
                }
            }
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'処理モード設定 '%>
            $("#hidShoriMode").val( "<% cwStr(P_CON_SHORI_MODE_KENSAKU) %>" );

            <%'検索画面表示モードを「検索済み」へ'%>
            asSetSearchYetMode_On();

            <%'切り替え（submit）%>            
            frmReload.submit();

            break;

        case "imgCmdUpdateZenten":    <%'『更新』（コマンド全店準拠） '%>
            <%'明細更新実行 '%>
            asMeisaiSearch_touroku_CommitZenten();
            break;
            
        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'明細更新実行 '%>
            asMeisaiSearch_touroku_CommitSingle();
            break;

        case "imgCmdDelete":    <%'『削除』（コマンド） '%>
            <%'明細更新実行 '%>
            asMeisaiSearch_touroku_Delete();
            break;

        case "imgCmdRegistrationPos":    <%' 『POS端末登録』（コマンド） '%>
            $("#idhidProcID").val("<% cwStr(SESSION("PROCID")) %>");
            asOpenPopupRegistrationPosLayer(0);
            break;

        case "imgBtnPrev":
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            asMeisaiSearch_touroku_Prev();
            
            break;    
        case "imgBtnNext":
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            asMeisaiSearch_touroku_Next(0);

            break;    

        case "imgBtnZentenNext":
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            asMeisaiSearch_touroku_Next(1);

            break;    

        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeTourokuDisplay();
            break;
        case "imgShusinEndDay_Calender":  <%' 『更新日付(From)』（カレンダー） '%>
            apShushinEndDay.showCalendar();
            break;
        case "imgUpdateDateTo_Calender":    <%' 『更新日付(To)』（カレンダー） '%>
            break;
        case "imgNewTaxTypeStartDay_Calender":  <%' 『新税種類開始日』（カレンダー） '%>
            apNewTaxTypeStartDay.showCalendar();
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

    <%'表示初期化処理 '%>
    asInitialize(false);
    
    <%'表示メイン'%>
    asMeisaiSearch_touroku_Initial(<% cwStr(vLoadMode) %>);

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
        frmTouroku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    <%'表示制御 '%>

    apShushinEndDay.setWeekName();
    <% '検索条件div表示は不要' %>
    $("img[name=imgBtnSearchLayer]").hide();
    $("#idlblProgressComment").show();
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").hide();
        $("img[name=imgCmdInsert]").show();
        $("img[name=imgCmdSearchAgain]").show();
        $("img[name=imgCmdRegistrationPos]").show();
        $("img[name=imgCMdDownloadDocuments]").show();
        <% '「戻る」ボタンの表示ONOFFはCallbackで実施' %>
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }

}

<%'
'************************************************************************
'*  JS関数名    : asSetSearchYetMode_Off
'*  機能概要    : 検索画面再検索モード設定（設定OFF）
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asSetSearchYetMode_Off(){
    csSaveCookie("SearchYetMode", <% cwStr(P_CON_SERCH_YET_MODE_OFF)%>);
}

<%'
'************************************************************************
'*  JS関数名    : asSetSearchYetMode_On
'*  機能概要    : 検索画面検索モード設定（設定ON）
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asSetSearchYetMode_On(){
    if (csLoadCookie("SearchYetMode", <% cwStr(P_CON_SERCH_YET_MODE_OFF)%>) - 0 == <% cwStr(P_CON_SERCH_YET_MODE_READY) %> - 0 ) {
        csSaveCookie("SearchYetMode", <% cwStr(P_CON_SERCH_YET_MODE_ON)%>);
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
    
    <%'コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    <%'名称：禁則チェック・全角文字数チェック(30) '%>
    <%'更新日付：日付妥当性チェック・大小比較チェック '%>
    var $xFromY = $("#dateUpdateDateFrom_Y");
    var $xFromM = $("#dateUpdateDateFrom_M");
    var $xFromD = $("#dateUpdateDateFrom_D");
    var $xToY = $("#dateUpdateDateTo_Y");
    var $xToM = $("#dateUpdateDateTo_M");
    var $xToD = $("#dateUpdateDateTo_D");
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
'*  JS関数名    : asChangeTourokuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChangeTourokuDisplay() {
    asToggleDivTouroku($("#divTouroku").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivTouroku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asToggleDivTouroku(vFlg) {
    $("#divTouroku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_touroku_Initial
'*  機能概要    : 他画面から来た際の初期表示用（ﾃﾞｰﾀ指定有り時）
'*  引数        : byVal：vLoadMode：ロードモード（1：ロードデータ指定あり、0：なし）
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asMeisaiSearch_touroku_Initial(vLoadMode) {
    var xKigyoCd = 0;
    var xTenpoCd = 0;
    var xPosType = -1;
    var xKeiroCd = 0;

    <% 'vLoadMode=1…ロードデータあり' %>
    if (vLoadMode == "1") {
        xKigyoCd = csLoadCookie("selectedKigyoCd", 0);
        xTenpoCd = csLoadCookie("selectedTenpoCd", 0);
        xPosType = csLoadCookie("selectedPosType", -1);
        xKeiroCd = csLoadCookie("selectedKeiroCd", 0);
    }
    $("#idPrevNextMode").val(0);
    $("#idSourceGamenNo").val(0);
    $("#idKigyoCd").val(xKigyoCd);
    $("#idTenpoCd").val(xTenpoCd);
    $("#idPosType").val(xPosType);
    $("#idKeiroCd").val(xKeiroCd);
    
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' datamap作成 '%>
    var xDataMap ;

    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idPrevNextMode        : $("#idPrevNextMode").val() 
        , idSourceGamenNo       : $("#idSourceGamenNo").val() 
        , idCopyWithMode        : $("#idCopyWithMode").val() 
        , idGamenCountFromFirst : $("#idGamenCountFromFirst").val() 
        , idKigyoCd             : $("#idKigyoCd").val()
        , idTenpoCd             : $("#idTenpoCd").val()
        , idPosType             : $("#idPosType").val()
        , idKeiroCd             : $("#idKeiroCd").val()
        , idWorkCreateDate      : $("#idWorkCreateDate").val()
    }
    asDebugShowMap(xDataMap, "touroku_Initial");

    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");

    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asMeisaiSearch_touroku"
        ,url        : "../tmfk10/tourokuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asMeisaiSearch_touroku_success
        ,error      : asMeisaiSearch_touroku_error
        ,complete   : asMeisaiSearch_touroku_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_touroku_Prev
'*  機能概要    : 「前へ」ボタン押下時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asMeisaiSearch_touroku_Prev() {
    if (! afValidateJounalize()) {
        return true ;
    }
    <% '画面情報セット' %>
    asSetInformationsBeforeValidate();

    $("#idPrevNextMode").val(1);
    $("#idSourceGamenNo").val($("#idMyGamenNo").val());
    $("#idKigyoCd").val($("#idTargetKigyoCd").val());
    $("#idTenpoCd").val($("#idTargetTenpoCd").val());
    $("#idPosType").val($("#idTargetPosType").val());
    asMeisaiSearch_touroku();
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_touroku_Next
'*  機能概要    : 「次へ」ボタン押下時処理
'*  引数        : vIdx：全店設定準拠（0：そのまま、1：全店設定準拠に設定）
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asMeisaiSearch_touroku_Next(vIdx) {

    <% 'エラーチェック前設定値' %>
    $("#idPrevNextMode").val(2);
    $("#idSourceGamenNo").val($("#idMyGamenNo").val());

    if ( vIdx - 0 == 1 ){
        <% '全店設定準拠を設定' %>
        $("#idFollowZenten").val(1);        
        $("#idZentenCommitButton").val(1);
        $("#idZentenNextButton").val(1);
    }
    else {
        if ($("#idMyGamenNo").val() == <% cwStr(P_CON_GAMEN_NO_1) %> ){
            <% '画面１で全店でなく通常の「次へ」を選んだ場合は、通常設定を設定' %>
            $("#idZentenCommitButton").val(0);
            $("#idZentenNextButton").val(0);
        }
    }

    <% '画面情報セット' %>
    asSetInformationsBeforeValidate();

    <% '入力チェック' %>
    if (! afValidateJounalize()) {
        return true;
    }

    <% '新規画面の場合は、選択した企業CD,店舗CD、POS種別を使う' %>
    if ($("#idMyGamenNo").val() == 99) {
        $("#idKigyoCd").val($("#idUsableKigyoNew").val());
        $("#idTenpoCd").val($("#idUsableTenpoNew").val());
        $("#idPosType").val($("#idUsableFormat").val());
    } else {
        $("#idKigyoCd").val($("#idTargetKigyoCd").val());
        $("#idTenpoCd").val($("#idTargetTenpoCd").val());
        $("#idPosType").val($("#idTargetPosType").val());
    }


    asMeisaiSearch_touroku();
}


<%'
'************************************************************************
'*  JS関数名    : asSetInformationsBeforeValidate
'*  機能概要    : エラーチェック前の画面情報セット
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asSetInformationsBeforeValidate(){
    <% '画面１（新規）からの遷移の場合、コピーモードセット' %>
    if ( $("#idMyGamenNo").val() == <% cwStr(P_CON_GAMEN_NO_1) %> ) {   
        $("#idCopyWithMode").val($("input[name='nameCopyWithYesNo']:checked").val());
    }

    <% '詳細画面からの遷移の場合' %>
    if ($("#idMyGamenNo").val() == <% cwStr(P_CON_GAMEN_NO_6) %>) {
        var xlngCommon;
        var xlngUnique;
        var xIdxCommonWrite;
        var xIdxUniqueWrite;

        xlngCommon = $("#idCommonRow").val() - 0 ;
        xlngUnique = $("#idUniqueRow").val() - 0 ;
        for (xIdxCommonWrite = 0; xIdxCommonWrite < xlngCommon; xIdxCommonWrite++){
            if( $("#idDetailCommonStyle_" + xIdxCommonWrite).val() - 0 == <% cwStr(P_CON_DETAIL_TYPE_SELECT) %> ){
                <%'時間SELECTBOXの場合、選択値をhiddenへ渡す' %>
                $("#idDetailCommon_" + xIdxCommonWrite).val($("#idDetailCommonHour_" + xIdxCommonWrite).val() + ":" + $("#idDetailCommonMin_" + xIdxCommonWrite).val());
            }
        }
        for (xIdxUniqueWrite = 0; xIdxUniqueWrite < xlngUnique; xIdxUniqueWrite++){
            if( $("#idDetailUniqueStyle_" + xIdxUniqueWrite).val() - 0 == <% cwStr(P_CON_DETAIL_TYPE_SELECT) %> ){
                <%'時間SELECTBOXの場合、選択値をhiddenへ渡す' %>
                $("#idDetailUnique_" + xIdxUniqueWrite).val($("#idDetailUniqueHour_" + xIdxUniqueWrite).val() + ":" + $("#idDetailUniqueMin_" + xIdxUniqueWrite).val());
            }
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_touroku_Next_CopyWith
'*  機能概要    : 「次へ」ボタン押下時処理（コピー元あり指定）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asMeisaiSearch_touroku_Next_CopyWith() {

    $("#idPrevNextMode").val(2);
    $("#idSourceGamenNo").val($("#idMyGamenNo").val());
    $("#idCopyWithMode").val(1);
    if (! afValidateJounalize()) {
        return true;
    }
    asMeisaiSearch_touroku();
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_touroku_CommitZenten
'*  機能概要    : 確定処理（全店準拠）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asMeisaiSearch_touroku_CommitZenten(){
    <% '全店準拠を設定したうえで、更新処理' %>
    $("#idFollowZenten").val(1);        <% '全店設定準拠か設定' %>
    asMeisaiSearch_touroku_Commit();
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_touroku_CommitSingle
'*  機能概要    : 確定処理（各店舗単独）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asMeisaiSearch_touroku_CommitSingle(){
    <% '全店準拠を外したうえで、更新処理' %>
    $("#idFollowZenten").val(0);        <% '全店設定準拠か設定' %>
    asMeisaiSearch_touroku_Commit();
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_touroku_Commit
'*  機能概要    : 確定処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asMeisaiSearch_touroku_Commit() {

    if (! afValidateJounalize()) {
        return true;
    }

    if (!confirm(MSG_COMF003)) {
        return true;
    }
            
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
            
    $("#idCommitMode").val(<% cwStr(P_CON_COMMIT_MODE_COMMIT) %>);
    $("#idPrevNextMode").val(2);
    $("#idSourceGamenNo").val($("#idMyGamenNo").val());
    $("#idWithCopyMode").val(0);

    $("#idKigyoCd").val($("#idTargetKigyoCd").val());
    $("#idTenpoCd").val($("#idTargetTenpoCd").val());
    $("#idPosType").val($("#idTargetPosType").val());

    <% '削除ボタン、進捗メッセージは更新後は正常異常にかかわらず不要なため、消す' %>
    $("#idDivProgressComment").css("display", "none");
    $("img[name=imgCmdDelete]").hide();

    $("img[name=imgCmdUpdateZenten]").hide();
    $("#idBtnZentenNext").css("visibility", "hidden");

    asMeisaiSearch_touroku();
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_touroku_Delete
'*  機能概要    : 削除処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asMeisaiSearch_touroku_Delete() {

    <% '全店設定は消していいか判断' %>
    if ($("#idTargetTenpoCd").val() - 0 == 0 && $("#idFollowZentenOrNot").val() - 0 != 0) {
        alert("<% cwStr(P_CON_ALERTMESSAGE_FOLLOWTENPO_EXIST) %>");
        return true;
    }
    if (!confirm("表示データを" + MSG_COMF004)) {
        return true;
    }
    <% '削除時は入力チェック不要' %>

    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
            
    $("#idCommitMode").val(<% cwStr(P_CON_COMMIT_MODE_DELETE) %>);
    $("#idPrevNextMode").val(2);
    $("#idSourceGamenNo").val($("#idMyGamenNo").val());
    $("#idWithCopyMode").val(0);

    <% '削除ボタン、進捗メッセージは更新後は正常異常にかかわらず不要なため、消す' %>
    $("#idDivProgressComment").css("display", "none");
    $("img[name=imgCmdDelete]").hide();

    $("img[name=imgCmdUpdateZenten]").hide();
    $("#idBtnZentenNext").css("visibility", "hidden");

    asMeisaiSearch_touroku();
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch_touroku
'*  機能概要    : ajax問い合わせ処理（次へ、前へ、更新）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 25.9.17 V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'************************************************************************
%>
function asMeisaiSearch_touroku() {

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();

    <%' datamap作成 '%>
    var xDataMap ;
    apTourokuParameter.addCookieDef("idPosType");
    xDataMap = apTourokuParameter.getDataMap();
    <%'POS機種名は全角文字でセレクトボックスのため、個別に全角処理'%>
    if ($("#idUsablePosName")[0]) {
        xDataMap["idUsablePosName"] = afAjaxSearch_EscapeSJIS(xDataMap["idUsablePosName"]);
    }
    asDebugShowMap(xDataMap, "asMeisaiSearch_touroku");

    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");

    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asMeisaiSearch_touroku"
        ,url        : "../tmfk10/tourokuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : asMeisaiSearch_touroku_success
        ,error      : asMeisaiSearch_touroku_error
        ,complete   : asMeisaiSearch_touroku_complete
    });
}

function asMeisaiSearch_touroku_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            <% 'ボタンの表示ONOFF' %>
            if ($("#idUpdateButtonFlag").val() - 0 == 1 && $("#idZentenCommitButton").val() - 0 == 0) {
                $("img[name=imgCmdUpdate]").show();
            }
            if ($("#idNewOrUpdMode").val() - 0 == <% cwStr(P_CON_DISPLAY_MODE_UPDATE) %>) {
                $("img[name=imgCmdBackToList]").show();
                if ($("#aplngCommitMode").val() - 0 != <% cwStr(P_CON_COMMIT_MODE_DELETE) %> && ($("#idTargetPosType").val() - 0 == $("#idInitialPosType").val() - 0 || $("#idMyGamenNo").val() - 0 == 1)) {
                    <% '削除後でない場合かつPOSの変更がない場合は削除ボタン表示' %>
                    $("img[name=imgCmdDelete]").show();
                }else{
                    $("img[name=imgCmdDelete]").hide();
                }
            }
            <%'明細ParameterObjの初期化 '%>
            <%'changeの連結もここで定義 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apTourokuParameter.initialize();
            apTourokuParameter.addFormDefById("strLogName");
            apTourokuParameter.addFormDefById("idCommitMode");
            apTourokuParameter.addFormDefById("idPrevNextMode");
            apTourokuParameter.addFormDefById("idSourceGamenNo");
            apTourokuParameter.addFormDefById("idCopyWithMode");
            apTourokuParameter.addFormDefById("idFollowZenten");
            apTourokuParameter.addFormDefById("idGamenCountFromFirst");
            apTourokuParameter.addFormDefById("idKigyoCd");
            apTourokuParameter.addFormDefById("idTenpoCd");
            apTourokuParameter.addFormDefById("idPosType");
            apTourokuParameter.addFormDefById("idKeiroCd");
            apTourokuParameter.addFormDefById("idInitialPosType");
            apTourokuParameter.addFormDefById("idInitialKeiroCd");
            apTourokuParameter.addFormDefById("idWorkCreateDate");
            apTourokuParameter.addFormDefById("idNewOrUpdMode");
            apTourokuParameter.addFormDefById("idJissekiDispCount");
            apTourokuParameter.addFormDefById("idUriageDispCount");
            apTourokuParameter.addFormDefById("idNebikiDispCount");
            apTourokuParameter.addFormDefById("idZentenNextButton");
            apTourokuParameter.addFormDefById("idZentenCommitButton");
    
            <% '以下、画面ごとに違うパラメタ' %>
            switch ($("#idMyGamenNo").val() - 0){
                case 1:     <%'画面番号１：新規'%>
                    apTourokuParameter.addFormDefById("idUsableKigyoNew");
                    apTourokuParameter.addFormDefById("idUsableTenpoNew");
                    apTourokuParameter.addFormDefById("idUsableTenpo_SelectOrLabel");
                    apTourokuParameter.addFormDefById("idUsableMaker");
                    apTourokuParameter.addFormDefById("idUsableFormat");
                    apTourokuParameter.addFormDefById("idUsablePosName");
                    apTourokuParameter.addFormDefById("idShushinEndDay");
                    apTourokuParameter.addFormDefById("idCheckShushinEndDay");
                    apTourokuParameter.addFormDefById("idRadioShushinEndDay_0");
                    apTourokuParameter.addFormDefById("idTenpoComment");
                    
                    $("#idUsableKigyo").change(asChangeUsableKigyo);
                    $("#idUsableKigyoNew").change(asRefreshZentenInformation);
                    $("#idUsableTenpoNew").change(asChangeDisplayZentenNextButton);
                    $("#idUsableTenpoNew").change(asChangeUsableMaker);

                    $("#idUsableMaker").change(asChangeUsableMaker);
                    $("#idUsableMaker").change(asRefreshUsableFormatWithMaker);
                    $("#idUsableMaker").change(asChangeDeleteButtonShowHide);

                    $("#dateShushinEndDay_Y, #dateShushinEndDay_M, #dateShushinEndDay_D").change(apShushinEndDay.setWeekName);
                    $("#idCheckShushinEndDay").change(asCheckShushinEndDayChange);
                    $('input[name="nameRadioShushinEndDay"]:radio').change(asRadioShushinEndDayChange);

                    <% '再定義が必要な紐付' %>
                    $("#idUsableFormat").change(asChangeDeleteButtonShowHide);
                    $("#idUsableFormat").change(asRefreshZentenInformation);
                    $("#idUsableFormat").change(asChangeDisplayZentenNextButton);
                    $("#idUsableFormat").change(asCheck_NextButtonUsable);
                    <% '紐づけるのと同時に、ボタン表示制御も必要' %>
                    asCheck_NextButtonUsable();
                    break;
                case 2:     <%'画面番号２：コピー元選択'%>
                    apTourokuParameter.addFormDefById("idUsableKigyoCopyWith");
                    apTourokuParameter.addFormDefById("idUsableTenpoCopyWith");
                    $("#idUsableKigyoCopyWith").change(asChangeUsableKigyo_CopyWith);
                    break;
                case 3:     <%'画面番号３：経路'%>
                    apTourokuParameter.addFormDefById("idUsableKeiro");
                    apTourokuParameter.addFormDefById("idLoginID");
                    apTourokuParameter.addFormDefById("idPassword");
                    apTourokuParameter.addFormDefById("idServerFolder");
                    $("#idUsableKeiro").change(asChangeUsableKeiro);
                    break;
                case 4:     <%'画面番号４：売上実績取込設定'%>
                    var xIdxChohyo;
                    var xIdxJissekiWrite;
                    for (xIdxJissekiWrite = 0; xIdxJissekiWrite < $("#idJissekiWrite").val() - 0; xIdxJissekiWrite++) {
                        apTourokuParameter.addFormDefById("idJissekiNumber_" + xIdxJissekiWrite);
                        apTourokuParameter.addFormDefById("idJisseki_" + xIdxJissekiWrite);
                        for (xIdxChohyo = 0; xIdxChohyo < $("#idChohyoShurui").val() - 0; xIdxChohyo++) {
                            apTourokuParameter.addFormDefById("idCheckRowCol_" + xIdxJissekiWrite + "_" + xIdxChohyo );
                        }
                        <% '割り付けに加え、チェックボックスのONOFF処理を行う（実績に合わせてONOFF制御）' %>
                        asChangeJissekiSelection(xIdxJissekiWrite);
                    }
                    apTourokuParameter.addFormDefById("idJissekiWrite");
                    break;
                case 5:     <%'画面番号５：マスタ取込設定'%>
                    var xIdxMasterWrite;
                    for (xIdxMasterWrite = 0; xIdxMasterWrite < $("#idMasterWrite").val() - 0; xIdxMasterWrite++) {
                        apTourokuParameter.addFormDefById("idDBRow_" + xIdxMasterWrite);
                        apTourokuParameter.addFormDefById("idCheckMaster_" + xIdxMasterWrite);
                    }
                    apTourokuParameter.addFormDefById("idMasterWrite");
                    break;
                case 6:     <%'画面番号６：詳細設定'%>
                    var xlngCommon;
                    var xlngUnique;
                    var xIdxCommonWrite;
                    var xIdxUniqueWrite;
                    xlngCommon = $("#idCommonRow").val() - 0 ;
                    xlngUnique = $("#idUniqueRow").val() - 0 ;
                    apTourokuParameter.addFormDefById("idCommonRow");
                    apTourokuParameter.addFormDefById("idUniqueRow");
                    for (xIdxCommonWrite = 0; xIdxCommonWrite < xlngCommon; xIdxCommonWrite++){
                        apTourokuParameter.addFormDefById("idDetailCommonStyle_" + xIdxCommonWrite);
                        apTourokuParameter.addFormDefById("idDetailCommonValue_" + xIdxCommonWrite);
                        if ($("#idDetailCommonStyle_" + xIdxCommonWrite).val() - 0 == 0) {
                            apTourokuParameter.addFormDefById("idDetailCommon_" + xIdxCommonWrite + "_0");
                        }
                        else {
                            apTourokuParameter.addFormDefById("idDetailCommon_" + xIdxCommonWrite);
                        }
                    }
                    for (xIdxUniqueWrite = 0; xIdxUniqueWrite < xlngUnique; xIdxUniqueWrite++){
                        apTourokuParameter.addFormDefById("idDetailUniqueStyle_" + xIdxUniqueWrite);
                        apTourokuParameter.addFormDefById("idDetailUniqueValue_" + xIdxUniqueWrite);
                        if ($("#idDetailUniqueStyle_" + xIdxUniqueWrite).val() - 0 == 0) {
                            apTourokuParameter.addFormDefById("idDetailUnique_" + xIdxUniqueWrite + "_0");
                        }
                        else {
                            apTourokuParameter.addFormDefById("idDetailUnique_" + xIdxUniqueWrite);
                        }
                    }
                    apTourokuParameter.addFormDefById("idPosKigyoCd");
                    apTourokuParameter.addFormDefById("idPosTanmatsuNo");

                    <%'端末番号入力チェックの紐付'%>
                    $("#idPosKigyoCd, #idPosTanmatsuNo").change(asSetTanmatsuNoDuplicate);
                    <%'POS企業番号入力チェックの紐付'%>
                    $("#idPosKigyoCd, #idPosTanmatsuNo").change(asSetPosKigyoCdDuplicate);

                        //「詳細項目ﾌﾗｸﾞ」の表示制御を行う
                    asOnChangeServerPriority($(".clsServerPriority :checked").val()-0);
                    //TEC売上税抜計算端数処理区分の表示制御を行う
                    $(document).on("change", ".clsTecUriageTaxCalc_Common input, .clsTecUriageTaxCalc_Unique input", function () {
                        asOnChangeTecUriageTaxCalc($(this).val()-0, $(this).attr('class'));
                    });
                    asOnChangeTecUriageTaxCalc($(".clsTecUriageTaxCalc_Common :checked").val()-0, "clsTecUriageTaxCalc_Common");
                    asOnChangeTecUriageTaxCalc($(".clsTecUriageTaxCalc_Unique :checked").val()-0, "clsTecUriageTaxCalc_Unique");
                    break;
                case 7:     <%'画面番号７：売上区分設定'%>
                    apTourokuParameter.addFormDefById("idUriageRowCount");
                    apTourokuParameter.addFormDefById("idTicketUse");
                    apTourokuParameter.addFormDefById("idGaibuRenkei");
                    var xIdxRow;
                    var xIdxRowCount;
                    xIdxRowCount = $("#idUriageRowCount").val() - 0;
                    for (xIdxRow = 0; xIdxRow < xIdxRowCount; xIdxRow++){
                        asAddParameterUriageKubun(xIdxRow, $("#idTicketUse").val() - 0, $("#idGaibuRenkei").val() - 0);
                    }
                    break;
                case 8:     <%'画面番号８：値引区分設定'%>
                    apTourokuParameter.addFormDefById("idNebikiRowCount");
                    apTourokuParameter.addFormDefById("idTicketUse");
                    apTourokuParameter.addFormDefById("idGaibuRenkei");
                    var xIdxRow;
                    var xIdxRowCount;
                    xIdxRowCount = $("#idNebikiRowCount").val() - 0;
                    for (xIdxRow = 0; xIdxRow < xIdxRowCount; xIdxRow++){
                        asAddParameterNebikiKubun(xIdxRow, $("#idTicketUse").val() - 0, $("#idGaibuRenkei").val() - 0);
                    }
                    break;
                case 9:     <%'画面番号９：税種類設定'%>
                    apTourokuParameter.addFormDefById("idTaxTypeRowCount");
                    apTourokuParameter.addFormDefById("idrdoTaxType_<% cwStr(P_CON_TAX_TYPE_NOT_SET) %>"); <%'ラジオボタンは同じnameのどれか１つのid'%>
                    apTourokuParameter.addFormDefById("idNewTaxTypeStartDay");
                    var xIdx;
                    for (xIdx = 0; xIdx < $("#idTaxTypeRowCount").val() - 0; xIdx++) {
                        apTourokuParameter.addFormDefById("idTaxTypeCd_" + xIdx);
                        apTourokuParameter.addFormDefById("idTaxTypeName_" + xIdx);
                        apTourokuParameter.addFormDefById("idrdoTaxKubun_<% cwStr(P_CON_TAX_KUBUN_SOTOZEI) %>_" + xIdx); <%'ラジオボタンは同じnameのどれか１つのid'%>
                        apTourokuParameter.addFormDefById("idrdoTaxRateKubun_<% cwStr(P_CON_TAX_RATE_KUBUN_REDUCED) %>_" + xIdx); <%'ラジオボタンは同じnameのどれか１つのid'%>
                        apTourokuParameter.addFormDefById("idrdoTaxKubunNew_<% cwStr(P_CON_TAX_KUBUN_SOTOZEI) %>_" + xIdx); <%'ラジオボタンは同じnameのどれか１つのid'%>
                        apTourokuParameter.addFormDefById("idrdoTaxRateKubunNew_<% cwStr(P_CON_TAX_RATE_KUBUN_REDUCED) %>_" + xIdx); <%'ラジオボタンは同じnameのどれか１つのid'%>
                    }
                    $("#dateNewTaxTypeStartDay_Y, #dateNewTaxTypeStartDay_M, #dateNewTaxTypeStartDay_D").change(apNewTaxTypeStartDay.setWeekName);
                    apNewTaxTypeStartDay.setWeekName();
                    $(document).on("change", "input[name='nameTaxType']", function () {
                        asOnChangeTaxTypeSet($(this).val()-0);
                    });
                    asChangeNewTaxTypeStartDay();
                    //税種類設定項目の表示制御を行う
                    asOnChangeTaxTypeSet($("input[name='nameTaxType']:checked").val()-0);
                    break;
                default:
                    break;
            }

            <%'タイトル補正'%>
            asResetTitle();
            $("#idDivProgressComment").css("display", "block");

            asSetProgressComment();
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(P_CON_RESULT_CODE_FINISH) %>:
            <% '更新完了' %>
            <% '全店設定の場合、更新後の全店設定のボタン表示は不要' %>
            $("#idZentenCommitButton").val(0);
            $("#idZentenNextButton").val(0);

            <% 'メッセージ処理' %>
            if ($("#hidCommitMode").val() - 0 == <% cwStr(P_CON_COMMIT_MODE_DELETE) %>) {
                asShowMessage("<% Response.Write P_CON_COMMITMESSAGE_DELETE %>");
            }
            else{
                if ($("#hidSotsuResult").val() - 0 == <% cwStr(P_CON_SOTSU_RESULTCD_ERROR) %>) {
                    asShowMessage("<% Response.Write P_CON_COMMITMESSAGE_SOTSUERROR %>");
                }
                else{
                    asShowMessage("<% Response.Write P_CON_COMMITMESSAGE_COMMIT %>");
                }
            }
            <% 'alert処理' %>
            if ($("#idKengenConfirm").val() - 0 == 1 && $("#idKengenTargetPath").val() != "" ) {
                alert("フォルダ【"  + $("#idKengenTargetPath").val() + "】を作成しました。\n上記フォルダにアクセス権限を設定してください。");
            }

            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            break;
    }

}
function asMeisaiSearch_touroku_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asMeisaiSearch_touroku_complete(responseText, textStatus, jqXHR) {
    asControl_ZentenButtonVisible();
    asToggleDivTouroku(false);
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asControl_ZentenButtonVisible
'*  機能概要    : 全店準拠（更新、次へ）の両ボタンの表示制御
'*  引数        : 
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asControl_ZentenButtonVisible(){
    if ($("#idZentenCommitButton").val() - 0 == 1){
        $("img[name=imgCmdUpdateZenten]").show();
    }
    else{
        $("img[name=imgCmdUpdateZenten]").hide();
    }
    if ($("#idZentenNextButton").val() - 0 == 1){
        $("#idBtnZentenNext").css("visibility", "visible");
    }
    else{
        $("#idBtnZentenNext").css("visibility", "hidden");
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeDeleteButtonShowHide
'*  機能概要    : 削除ボタンの表示非表示切替（画面１用）
'*  引数        : 
'*  備考        : 更新時にPOS種別を切り替えられると、削除ができないので削除自体させない
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChangeDeleteButtonShowHide(){
    if ($("#idUsableFormat").val() - 0 == $("#idInitialPosType").val() - 0 ) {
        <% 'POS種別が一致の場合は削除OK' %>
        $("img[name=imgCmdDelete]").show();
    }else{
        <% 'POS種別が一致でない場合は削除NG' %>
        $("img[name=imgCmdDelete]").hide();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asValidateTanmatsNoDuplicate_atTouroku
'*  機能概要    : 端末番号の重複チェック（対DB）（登録処理画面６（詳細）用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 25.9.17 V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'************************************************************************
%>
function asSetTanmatsuNoDuplicate(){
    <%
    'POS種別による実施有無判定'
    '※POS店舗CD端末番号使用ﾌﾗｸﾞの値では「重複チェック不要のPOS種別（M_売上ﾃﾞｰﾀ取込管理を使用）」'
    'が入る可能性があるのでPOS種別自体で実施判定をする'
    %>
    switch ($("#idPosType").val() - 0){
        case <% cwStr(P_CON_POSTYPE_CXD) %>:
        case <% cwStr(P_CON_POSTYPE_SHARP) %>:
        case <% cwStr(P_CON_POSTYPE_FOODADDRESS) %>:
        case <% cwStr(P_CON_POSTYPE_DEJIJAPAN) %>:
        case <% cwStr(P_CON_POSTYPE_AIRREG) %>:
            break;
        default:
            <% '処理不要' %>
            return true;
    }

    <%'項目有無による実施判定'%>
    if ($("#idPosKigyoCd:input[type='text']")[0]) {
        if ($("#idPosKigyoCd").val() + "" == ""){
            <% '未入力時は処理しない' %>
            return true;
        }
    }
    if ($("#idPosTanmatsuNo:input[type='text']")[0]) {
        if ($("#idPosTanmatsuNo").val() + "" == ""){
            <% '未入力時は処理しない' %>
            return true;
        }
    }

    afAjaxWaitShow();

    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");

    var xDataMap;
    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idKigyoCd             : $("#idKigyoCd").val()
        , idTenpoCd             : $("#idTenpoCd").val()
        , idPosType             : $("#idPosType").val()
        , idPosKigyoCd          : $("#idPosKigyoCd").val()
        , idTanmatsuNoTarget    : $("#idPosTanmatsuNo").val()
    }
    asConsoleLog("パラメータ取得完了");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asSetTanmatsuNoDuplicate_atTouroku"
        ,url        : "../tmfk10/checkTanmatsuNoDuplicate_ajax.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <% 'hiddenに値をもたせておく（エラーチェック時に使用する）' %>
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <% '重複なし' %>
                $("#idhidTanmatsuNoCannotUse").val(0);
            }
        else if (json.lngResultCode == <% cwStr(P_CON_RESULT_COPY_CODE_DUPE) %>) {
            <% '重複あり' %>
            $("#idhidTanmatsuNoCannotUse").val(1);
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
'*  JS関数名    : asSetPosKigyoCdDuplicate
'*  機能概要    : POS企業CDの重複チェック（対DB）（登録処理画面６（詳細）用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 25.9.17 V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'************************************************************************
%>
function asSetPosKigyoCdDuplicate(){
    <%
    'POS種別による実施有無判定'
    %>
    switch ($("#idPosType").val() - 0){
        case <% cwStr(P_CON_POSTYPE_AIRREG) %>:
    break;
        default:
        <% '処理不要' %>
        return true;
    }

    <%'項目有無による実施判定'%>
    if ($("#idPosKigyoCd:input[type='text']")[0]) {
        if ($("#idPosKigyoCd").val() + "" == ""){
            <% '未入力時は処理しない' %>
            return true;
        }
    }
    if ($("#idPosTanmatsuNo:input[type='text']")[0]) {
        if ($("#idPosTanmatsuNo").val() + "" == ""){
            <% '未入力時は処理しない' %>
            return true;
        }
    }

    afAjaxWaitShow();

    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");

    var xDataMap;
    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idKigyoCd             : $("#idKigyoCd").val()
        , idTenpoCd             : $("#idTenpoCd").val()
        , idPosType             : $("#idPosType").val()
        , idPosKigyoCdTarget    : $("#idPosKigyoCd").val()
    }
    asConsoleLog("パラメータ取得完了");
    asConsoleLog("Ajax実行");
    csAspitAjaxJSON({
        name       : "asSetPosKigyoCdDuplicate"
        ,url        : "../tmfk10/checkPosKigyoCdDuplicate_ajax.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <% 'hiddenに値をもたせておく（エラーチェック時に使用する）' %>
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <% '重複なし' %>
                $("#idhidPosKigyoCdCannotUse").val(0);
            }
            else if (json.lngResultCode == <% cwStr(P_CON_RESULT_COPY_CODE_DUPE) %>) {
                <% '重複あり' %>
                $("#idhidPosKigyoCdCannotUse").val(1);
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
'************************************************************************
'*  JS関数名    : asResetTitle
'*  機能概要    : タイトル補正
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
%>
function asResetTitle(){
    var xstrAddTitle = "" ;
    switch ($("#idMyGamenNo").val() - 0) {
        case <% cwStr(P_CON_GAMEN_NO_1) %>:
            xstrAddTitle = "（新規作成データ選択）";
            break;
        case <% cwStr(P_CON_GAMEN_NO_2) %>:
            xstrAddTitle = "（参照元データ選択）";
            break;
        case <% cwStr(P_CON_GAMEN_NO_3) %>:
            xstrAddTitle = "（経路設定）";
            break;
        case <% cwStr(P_CON_GAMEN_NO_4) %>:
            xstrAddTitle = "（売上実績取込設定）";
            break;
        case <% cwStr(P_CON_GAMEN_NO_5) %>:
            xstrAddTitle = "（マスタ取込設定）";
            break;
        case <% cwStr(P_CON_GAMEN_NO_6) %>:
            xstrAddTitle = "（取込設定詳細）";
            break;
        case <% cwStr(P_CON_GAMEN_NO_7) %>:
            xstrAddTitle = "（売上区分設定）";
            break;
        case <% cwStr(P_CON_GAMEN_NO_8) %>:
            xstrAddTitle = "（値引区分設定）";
            break;
        case <% cwStr(P_CON_GAMEN_NO_9) %>:
            xstrAddTitle = "（税種類設定）";
            break;
        default:
            break;

    }
    var xElements = document.getElementsByClassName( "divTitleBox3" ) ;
    for (var xIdx = 0; xIdx < xElements.length; xIdx++){
        if (xElements[xIdx].innerText.slice(0, 9) == "売上データ取込設定"){
            var xlngFindKakko = xElements[xIdx].innerHTML.indexOf("）");
            if (xlngFindKakko - 0 < 0) {
                xElements[xIdx].innerHTML = "売上データ取込設定" + xstrAddTitle + xElements[xIdx].innerHTML.slice(9);
            }
            else{
                xElements[xIdx].innerHTML = "売上データ取込設定" + xstrAddTitle + xElements[xIdx].innerHTML.slice(xlngFindKakko + 1);
            }
        }
    }
}

<%
'************************************************************************
'*  JS関数名    : asSetProgressComment
'*  機能概要    : 進捗コメントにかかわる編集
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asSetProgressComment(){

    if ( $("#idMyGamenNo").val() - 0 == 1 ){
        idlblProgressComment.innerText ="基本情報を選択してください";
    }
    else if ($("#idGamenCountFromFirst").val() - 0 == $("#idTotalGamenCount").val() - 0) {
        idlblProgressComment.innerText ="更新を押して設定完了です";
    }
    else {
        idlblProgressComment.innerText ="設定終了まで残り" + ($("#idTotalGamenCount").val() - $("#idGamenCountFromFirst").val() - 0) + "ステップ";
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateJounalize
'*  機能概要    : 入力チェックの振り分け処理
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
%>
function afValidateJounalize() {
    var xlngMyGamenNo = $("#idMyGamenNo").val() - 0;
    var xbolReturnValue;
    xbolReturnValue = false;
    
    switch (xlngMyGamenNo){
        case 1:     <%'新規'%>
            xbolReturnValue = afValidateInput_New();
            break;
        case 2:     <%'コピー元選択'%>
            <% 'xbolReturnValue = afValidateInput_CopyWith(); なし ' %>
            xbolReturnValue = true;
            break;
        case 3:     <%'経路'%>
            xbolReturnValue = afValidateInput_Route();
            break;
        case 4:     <%'売上実績'%>
            xbolReturnValue = true;
            break;
        case 5:     <%'マスタ'%>
            xbolReturnValue = true;
            break;
        case 6:     <%'詳細設定'%>
            xbolReturnValue = afValidateInput_Detail();
            break;
        case 7:     <%'売上区分'%>
            xbolReturnValue = afValidateInput_UriageKubun();
            break;
        case 8:     <%'値引区分'%>
            xbolReturnValue = afValidateInput_NebikiKubun();
            break;
        case 9:     <%'税種類'%>
            xbolReturnValue = afValidateInput_TaxType();
            break;
        default:
            xbolReturnValue = false;
            break;
    }
    return xbolReturnValue;

}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_New
'*  機能概要    : 入力チェック（新規画面）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
%>
function afValidateInput_New() {
    
    if ($("#idNewOrUpdMode").val() - 0 == <% cwStr(P_CON_DISPLAY_MODE_NEW) %>){
        <% '「新規」のときのみ実施。「更新」の場合は、企業CD,店舗CD,メーカー,フォーマットはラベル表示のため入力チェック対象とはしない' %>

        if ( $("#idUsableKigyoNew").val() - 0 == 0 ){
            alert("企業を選択してください");
            $("#idUsableKigyoNew").focus();
            return false;
        }

        if ( $("#idUsableTenpoNew").val() - 0 == 0 ){
            if ( $("#idUsableZenten").val() - 0 == 0 ){
                alert("対象のフォーマットでは全店設定は使用できません");
                $("#idUsableTenpoNew").focus();
                return false;
            }
            if ( $("#idExistsZentenWithPosType").val() - 0 == 1 && $("#idNewOrUpdMode").val() - 0 == <% cwStr(P_CON_DISPLAY_MODE_NEW) %>){
                alert("対象の企業、フォーマットはすでに全店設定を登録済みです");
                $("#idUsableTenpoNew").focus();
                return false;
            }
        }

        if ( $("#idUsableMaker").val() - 0 == 0 ){
            alert("ＰＯＳメーカーを選択してください");
            $("#idUsableMaker").focus();
            return false;
        }

        if ( $("#idUsableFormat").val() - 0 == -1 ){
            alert("フォーマットを選択してください");
            $("#idUsableFormat").focus();
            return false;
        }
    }

    <% '機種名は更新時も再設定できるため、空白がありうる　よって、更新時もチェック要' %>
    if ( !$("#idUsablePosName").prop("disabled") && $("#idUsablePosName").val() == "" ){
        alert("機種名を選択してください");
        $("#idUsablePosName").focus();
        return false;
    }

    if ( $("#idFollowZenten").val() - 1 == 0 && $("#idCopyWithMode").val() - 0 == 1 ) {
        alert("全店設定準拠時は、コピー元の選択はできません");
        $("#idCopyWithYesNo_0").focus();
        return false;
    }

    <%'日付チェック'%>
    if ( $("#idCheckShushinEndDay").prop("checked") ){
        if (!$("#idRadioShushinEndDay_0").prop("checked") && !$("#idRadioShushinEndDay_1").prop("checked")){
            alert("集信終了日を指定する場合は、\n当日指定か日付指定のいずれかを選んでください");
            $("#idRadioShushinEndDay_0").focus();
            return false;
        }

        if ( $("#idRadioShushinEndDay_1").prop("checked") ){
            <%'集信終了選択で、日付指定の場合のみチェックする'%>
            if ( $("#dateShushinEndDay_Y").val() == "" ) {
                alert("集信終了日を指定してください");
                $("#dateShushinEndDay_Y").focus();
                return false;
            }
            if ( $("#dateShushinEndDay_M").val() == "" ) {
                alert("集信終了日を指定してください");
                $("#dateShushinEndDay_M").focus();
                return false;
            }
            if ( $("#dateShushinEndDay_D").val() == "" ) {
                alert("集信終了日を指定してください");
                $("#dateShushinEndDay_D").focus();
                return false;
            }
            if ( !cfValidateIsDate_jQueryObj($("#dateShushinEndDay_Y"), $("#dateShushinEndDay_M"), $("#dateShushinEndDay_D")) ) {
                return false;
            }
        }
    }
    return true ;

}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_Route
'*  機能概要    : 入力チェック（経路選択画面）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afValidateInput_Route() {
    
    if ( $("#idUsableKeiro").val() - 0 == 0 ){
        alert("経路を選択してください");
        return false;
    }

    <% 'その他の項目は、「表示あり」のときのみチェック' %>

    <% 'FTPとAirTriqで各制限が違うので判定' %>
    var xlngLengthID
    var xlnglengthPassword
    var xlngLengthPath
    if ( $("#idKeiroFtpOrAirtriq").val() - 0== 0 ) {
        <%'FTP'%>
        xlngLengthID       = 50;
        xlngLengthPassword = 50;
        xlngLengthPath     = 100;
    }
    else if ( $("#idKeiroFtpOrAirtriq").val() - 0 == 1 ) {
        xlngLengthID       = 20;
        xlngLengthPassword = 8;
        xlngLengthPath     = 50;
    }

    <% 'チェック（ID、パスワード）' %>
    if ( $("#idtblLoginIdPass").css("display") == "block" ) {
        <%'空白チェック'%>
        if ( cfValidateIsBlank_jQueryObj($("#idLoginID"), "ログインＩＤ") == false ){
            return false ;
        }
        <%'半角チェック'%>
        if ( cfValidateIsHankaku_jQueryObj($("#idLoginID")) == false ){
            return false ;
        }
        <%'文字数チェック'%>
        if ( cfValidateHankakuLength_jQueryObj($("#idLoginID"), xlngLengthID) == false ){
            return false ;
        }

        <%'空白チェック'%>
        if ( cfValidateIsBlank_jQueryObj($("#idPassword"), "パスワード") == false ){
            return false ;
        }
        <%'半角チェック'%>
        if ( cfValidateIsHankaku_jQueryObj($("#idPassword")) == false ){
            return false ;
        }
        <%'文字数チェック'%>
        if ( cfValidateHankakuLength_jQueryObj($("#idPassword"), xlngLengthPassword) == false ){
            return false ;
        }
    }

    <% 'チェック（相手サーバのフォルダパス）' %>
    if ( $("#idtblServerFolder").css("display") == "block" ) {
        <%'文字数チェック'%>
        if ( cfValidateHankakuLength_jQueryObj($("#idServerFolder"), xlngLengthPath) == false ){
            return false ;
        }
    }

    return true ;
}


<%
'************************************************************************
'*  JS関数名    : afValidateInput_Detail
'*  機能概要    : 入力チェック（詳細設定画面）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 25.9.17  V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'************************************************************************
%>
function afValidateInput_Detail() {

    <% 'POS企業CD/スマレジ契約ID/AirレジAPIキー' %>
    if ($("#idPosKigyoCd:input[type='text']")[0]) {
        <%'空白チェック'%>
        if ( cfValidateIsBlank_jQueryObj($("#idPosKigyoCd"), $("#idlblPosKigyoCd").text()) == false ){
            return false ;
        }
        <%'数値チェック スマレジ、Airレジは文字を許可'%>
        if ($("#idTargetPosType").val() - 0 != <% cwStr(P_CON_POSTYPE_SUMAREG) %> && $("#idTargetPosType").val() - 0 != <% cwStr(P_CON_POSTYPE_AIRREG) %>){
            <%'数値チェック'%>
            if ( cfValidateIsNumeric_jQueryObj($("#idPosKigyoCd")) == false ){
                return false;
            }
            <%'マイナスチェック'%>
            if ( cfValidateMinus_jQueryObj($("#idPosKigyoCd")) == false ){ 
                return false;
            }
        }
    }

    <% 'AirレジAPIキー' %>
    if ($("#idPosKigyoCd:input[type='text']")[0]) {

        if ($("#idTargetPosType").val() - 0 == <% cwStr(P_CON_POSTYPE_AIRREG) %>) {

            if ( cfValidateIsBlank_jQueryObj($("#idPosKigyoCd"), $("#idlblPosKigyoCd").text()) == false ){
                return false ;
            }
            <%'マイナスチェック'%>
            if ( cfValidateMinus_jQueryObj($("#idPosKigyoCd")) == false ){ 
                return false;
            }

            <%'重複チェック'%>
            if ($("#idhidPosKigyoCdCannotUse").val() - 0 == 1){
                alert("AirレジAPIキーが重複しています");
                $("#idPosKigyoCd").focus();
                return false ;
            }
        }
    }

    <% 'POS店舗CD／端末番号/スマレジ店舗ID/AirレジAPIトークン' %>
    if ($("#idPosTanmatsuNo:input[type='text']")[0]) {
        <%'数値チェック…CXD（M_ｼｽﾃﾑ連携企業変換）のみ数値制限あり'%>
        if ($("#idTargetPosType").val() - 0 == <% cwStr(P_CON_POSTYPE_CXD) %> || $("#idTargetPosType").val() - 0 == <% cwStr(P_CON_POSTYPE_DEJIJAPAN) %> || $("#idTargetPosType").val() - 0 == <% cwStr(P_CON_POSTYPE_SUMAREG) %>){
            <% 'TRIMしてからチェック' %>
            $("#idPosTanmatsuNo").val($("#idPosTanmatsuNo").val().trim());
            if ( cfValidateIsNumeric_jQueryObj($("#idPosTanmatsuNo")) == false){
                return false;
            }
        }
        switch ($("#idTargetPosType").val() - 0) {
            case <% cwStr(P_CON_POSTYPE_SHARP) %>:
            case <% cwStr(P_CON_POSTYPE_FOODADDRESS) %>:
        	case <% cwStr(P_CON_POSTYPE_CXD) %>:
        	case <% cwStr(P_CON_POSTYPE_AIRREG) %>:
                if ( cfValidateIsBlank_jQueryObj($("#idPosTanmatsuNo"), $("#idlblTanmatsuNo").text()) == false ){
                    return false ;
                }
                <%'マイナスチェック'%>
                if ( cfValidateMinus_jQueryObj($("#idPosTanmatsuNo")) == false ){ 
                    return false;
                }
                break;
            case <% cwStr(P_CON_POSTYPE_SUMAREG) %>:
                <%'空白チェック'%>
                if ( cfValidateIsBlank_jQueryObj($("#idPosTanmatsuNo"), $("#idlblTanmatsuNo").text()) == false ){
                    return false ;
                }
                break;
        }

        <%'重複チェック'%>
        if ($("#idhidTanmatsuNoCannotUse").val() - 0 == 1){
            switch ($("#idTargetPosType").val() - 0) {
                case <% cwStr(P_CON_POSTYPE_SHARP) %>:
                case <% cwStr(P_CON_POSTYPE_FOODADDRESS) %>:
                    alert("端末番号が重複しています");
                    $("#idPosTanmatsuNo").focus();
                    break;
                case <% cwStr(P_CON_POSTYPE_CXD) %>:
                    alert("POS企業コード、POS店舗コードが重複しています");
                    $("#idPosKigyoCd").focus();
                    break;
                case <% cwStr(P_CON_POSTYPE_DEJIJAPAN) %>:
                    alert("POS店舗コードが重複しています");
                    $("#idPosTanmatsuNo").focus();
                    break;
                case <% cwStr(P_CON_POSTYPE_AIRREG) %>:
                    alert("AirレジAPIトークンが重複しています");
                    $("#idPosTanmatsuNo").focus();
                    break;
            }
            return false ;
        }
    }

    var xstrCommonUnique = "";
    for (var xIdxCommonUnique = 0; xIdxCommonUnique < 2; xIdxCommonUnique++) {
        if (xIdxCommonUnique == 0){
            xstrCommonUnique = "Common"
        }
        else {
            xstrCommonUnique = "Unique"
        }
        <% '表示項目がラジオボタン、テキストボックス、時間セレクトボックスそれぞれのエラーチェック' %>
        for (var xIdx = 0 ; xIdx < $("#id" + xstrCommonUnique + "Row").val(); xIdx++) {
            switch ($("#idDetail" + xstrCommonUnique + "Style_" + xIdx).val()) {
                case "<% cwStr(P_CON_DETAIL_TYPE_RADIO) %>":
                    <% 'ラジオボタン' %>
                    switch($("input[name='idDetail" + xstrCommonUnique + "_" + xIdx + "']").attr("class")){
                        case "clsServerPriority":
                            <%'ｻｰﾊﾞ優先ﾌﾗｸﾞの整合性チェック'%>
                            //ｻｰﾊﾞ優先ﾌﾗｸﾞが「ASPIT上のマスタから取得」かつ詳細項目ﾌﾗｸﾞが３つとも「レジの情報から取得」のとき、アラートを出す
                            if($(".clsServerPriority :checked").val()-0 == <% cwStr(P_CON_SERVERPRIORITY_SERVER_DETAIL) %> && $("td.clsServerPriorityDetail").length == 3){
                                var xCnt = 0;
                                $(".clsServerPriorityDetail :checked").each( function() {
                                    //「レジの情報から取得」ならばカウントする
                                    if($(this).val()-0 == <% cwStr(P_CON_SERVERPRIORITY_LOCAL) %>){
                                        xCnt = xCnt + 1;
                                    }
                                });
                                //詳細項目ﾌﾗｸﾞが３つとも「レジの情報から取得」のとき、アラートを出す
                                if(xCnt == 3){
                                    alert("詳細項目で全て「レジの情報から取得」を選択する場合は「ｻｰﾊﾞ優先ﾌﾗｸﾞ」で「レジの情報から取得」を選択してください。");
                                    $(".clsServerPriority :radio").eq(0).focus();
                                    return false;
                                }
                            }
                            break;
                    }
                    break;
                case "<% cwStr(P_CON_DETAIL_TYPE_TEXT) %>":
                    <% 'テキストボックス' %>
                    <% '必須チェック' %>
                    if (! cfValidateIsBlank_jQueryObj($("#idDetail" + xstrCommonUnique + "_" + xIdx), $("#idDetail" + xstrCommonUnique + "Title_" + xIdx).val()) ) {
                        return false ;
                    }
                    <% '長さチェック' %>
                    if (! cfValidateHankakuLength_jQueryObj($("#idDetail" + xstrCommonUnique + "_" + xIdx),  $("#idDetail" + xstrCommonUnique + "Size_" + xIdx).val()) ) {
                        return false ;
                    }

                    break;
                case "<% cwStr(P_CON_DETAIL_TYPE_TEXTZENKAKU) %>":
                    <% 'テキストボックス全角可' %>
                    <% '必須チェック' %>
                    if (! cfValidateIsBlank_jQueryObj($("#idDetail" + xstrCommonUnique + "_" + xIdx), $("#idDetail" + xstrCommonUnique + "Title_" + xIdx).val()) ) {
                        return false ;
                    }
                    <% '長さチェック' %>
                    if (! cfValidateZenkakuLength_jQueryObj($("#idDetail" + xstrCommonUnique + "_" + xIdx),  $("#idDetail" + xstrCommonUnique + "Size_" + xIdx).val()) ) {
                        return false ;
                    }

                    break;
                case "<% cwStr(P_CON_DETAIL_TYPE_SELECT) %>":
                    <% '日付セレクトボックス' %>
                    if( $("#idDetail" + xstrCommonUnique + "Hour_" + xIdx).val().length == 0){
                        alert("時間を設定してください");
                        $("#idDetail" + xstrCommonUnique + "Hour_" + xIdx).focus();
                        return false ;
                    }
                    if( $("#idDetail" + xstrCommonUnique + "Min_" + xIdx).val().length == 0){
                        alert("時間を設定してください");
                        $("#idDetail" + xstrCommonUnique + "Min_" + xIdx).focus();
                        return false ;
                    }
                    break;
                default:
                    break;
            }
        }
    }
    return true ;
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_UriageKubun
'*  機能概要    : 入力チェック（売上区分）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afValidateInput_UriageKubun() {

    for (var xIdx = 0; xIdx < $("#idUriageRowCount").val() ; xIdx++) {
        <%'非活性の場合はチェックなし'%>
        if ( $("#idName_" + xIdx).prop("disabled") == true ){
            continue;
        }
        <%'No'%>
        <%'数値チェック'%>
        if ( cfValidateIsNumeric2_jQueryObj($("#idNumber_" + xIdx), 3, 0) == false ){
            return false;
        }
        <%'下限値チェック'%>
        if ( $("#idNumber_" + xIdx).val() != "" && $("#idNumber_" + xIdx).val() - 0 < $("#idUriageKagen").val() - 0 ){
            alert("指定フォーマットでは、No（売上区分CD）は「" + $("#idUriageKagen").val() + "」以上で入力してください");
            $("#idNumber_" + xIdx).focus();
            return false;
        }
        <%'上限値チェック'%>
        if ( $("#idNumber_" + xIdx).val() != "" && $("#idNumber_" + xIdx).val() - 0 > $("#idUriageJyogen").val() - 0 ){
            alert("指定フォーマットでは、No（売上区分CD）は「" + $("#idUriageJyogen").val() + "」以下で入力してください");
            $("#idNumber_" + xIdx).focus();
            return false;
        }
        <%'重複チェック'%>
        for (var xIdxSub = 0; xIdxSub < $("#idUriageRowCount").val(); xIdxSub++){
            if ($("#idNumber_" + xIdx).val() != "" && xIdx != xIdxSub && $("#idNumber_" + xIdx).val() == $("#idNumber_" + xIdxSub).val() ) {
                alert("No（売上区分CD）が重複しています");
                $("#idNumber_" + xIdx).focus();
                return false;
            }
        }

        <% '名称' %>
        <% '名称は「半角カンマ」を削除' %>
        $("#idName_" + xIdx).val($("#idName_" + xIdx).val().replace(/,/g, "")) ;

        <%'必須チェック（Numberとの相関チェックとなっているので、独自に長さを判定）'%>
        if ( $("#idName_" + xIdx).val() == "" ){
            if ( $("#idNumber_" + xIdx).val().length != 0 ) {
                alert(cfReplaceMessage(MSG_ERR001_1, "名称"));
                $("#idName_" + xIdx).focus();
                return false;
            }
        }
        <%'文字数チェック'%>
        if ( cfValidateZenkakuLength_jQueryObj($("#idName_" + xIdx), 30) == false ){
            return false;
        }

        <%'区分選択チェック'%>
        if (!$("input[name='idKubun_" + xIdx + "']:checked").val()) {
            alert("売上区分を選択してください");
            $("#idKubun0_" + xIdx).focus();
            return false;
        }

        <% '優先順位' %>
        if ( cfValidateIsNumeric2_jQueryObj($("#idPriority_" + xIdx), 2, 0) == false ) {
            return false;
        }
        if ( $("#idPriority_" + xIdx).val() != "" && ( $("#idPriority_" + xIdx).val() - 0 < 1 || $("#idPriority_" + xIdx).val() - 0 > 99 ) ) {
            alert("優先順位は1～99の間で入力してください");
            $("#idPriority_" + xIdx).focus();
            return false;
        }

        <% '外部システム連携コード（外部連携あり＋コード連携あり（２）の場合のみチェック）' %>
        if ( $("#idGaibuRenkei").val - 0 == 2 ){
            if ( $("#idGaibu_" + xIdx).val == "" ){
                alert("入力してください");
                $("#idGaibu_" + xIdx).focus();
                return false;
            }
            if ( cfValidateIsHankaku_jQueryObj($("#idGaibu_" + xIdx), 20) == false ) {
                return false;
            }
        }

    }

    for (var xIdx = 0; xIdx < $("#idUriageRowCount").val() ; xIdx++) {
        if ( $("#idNumber_" + xIdx).val() == "" ){
            if (! confirm("No（売上区分CD）を入力していない行は登録対象となりません\n続行しますか？")) {
                $("#idNumber_" + xIdx).focus();
                return false;
            }
            xIdx = $("#idUriageRowCount").val();
        }
    }
    
    return true ;

}


<%
'************************************************************************
'*  JS関数名    : afValidateInput_NebikiKubun
'*  機能概要    : 入力チェック（値引区分）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afValidateInput_NebikiKubun() {

    for (var xIdx = 0; xIdx < $("#idNebikiRowCount").val() ; xIdx++) {
        <%'非活性の場合はチェックなし'%>
        if ( $("#idName_" + xIdx).prop("disabled") == true ){
            continue;
        }
        <%'No'%>
        if ( cfValidateIsNumeric2_jQueryObj($("#idNumber_" + xIdx), 3, 0) == false ){
            return false;
        }
        if ( $("#idNumber_" + xIdx).val() != "" && $("#idNumber_" + xIdx).val() - 0 < $("#idNebikiKagen").val() - 0 ){
            alert("指定フォーマットでは、No（値引区分CD）は「" + $("#idNebikiKagen").val() + "」以上で入力してください");
            $("#idNumber_" + xIdx).focus();
            return false;
        }
        if ( $("#idNumber_" + xIdx).val() != "" && $("#idNumber_" + xIdx).val() - 0 > $("#idNebikiJyogen").val() - 0 ){
            alert("指定フォーマットでは、No（値引区分CD）は「" + $("#idNebikiJyogen").val() + "」以下で入力してください");
            $("#idNumber_" + xIdx).focus();
            return false;
        }
        for (var xIdxSub = 0; xIdxSub < $("#idNebikiRowCount").val(); xIdxSub++){
            if ($("#idNumber_" + xIdx).val() != "" && xIdx != xIdxSub && $("#idNumber_" + xIdx).val() == $("#idNumber_" + xIdxSub).val() ) {
                alert("No（値引区分CD）が重複しています");
                $("#idNumber_" + xIdx).focus();
                return false;
            }
        }

        <% '名称' %>
        <% '名称は「半角カンマ」を削除' %>
        $("#idName_" + xIdx).val($("#idName_" + xIdx).val().replace(/,/g, "")) ;
            
        if ( $("#idName_" + xIdx).val() == "" ){
            if ( $("#idNumber_" + xIdx).val().length != 0 ) {
                alert(cfReplaceMessage(MSG_ERR001_1, "名称"));
                $("#idName_" + xIdx).focus();
                return false;
            }
        }
        if ( cfValidateZenkakuLength_jQueryObj($("#idName_" + xIdx), 30) == false ){
            return false;
        }

        <%'区分選択チェック'%>
        if (!$("input[name='idKubun_" + xIdx + "']:checked").val()) {
            alert("値引区分を選択してください");
            $("#idKubun0_" + xIdx).focus();
            return false;
        }

        <% '優先順位' %>
        if ( cfValidateIsNumeric2_jQueryObj($("#idPriority_" + xIdx), 2, 0) == false ) {
            return false;
        }
        if ( $("#idPriority_" + xIdx).val() != "" && ( $("#idPriority_" + xIdx).val() - 0 < 1 || $("#idPriority_" + xIdx).val() - 0 > 99 ) ) {
            alert("優先順位は1～99の間で入力してください");
            $("#idPriority_" + xIdx).focus();
            return false;
        }

        <% '外部システム連携コード（外部連携あり＋コード連携あり（２）の場合のみチェック）' %>
        if ( $("#idGaibuRenkei").val - 0 == 2 ){
            if ( $("#idGaibu_" + xIdx).val == "" ){
                alert("入力してください");
                $("#idGaibu_" + xIdx).focus();
                return false;
            }
            if ( cfValidateIsHankaku_jQueryObj($("#idGaibu_" + xIdx), 20) == false ) {
                return false;
            }
        }

    }

    for (var xIdx = 0; xIdx < $("#idNebikiRowCount").val() ; xIdx++) {
        if ( $("#idNumber_" + xIdx).val() == "" ){
            if (! confirm("No（値引区分CD）を入力していない行は登録対象となりません\n続行しますか？")) {
                $("#idNumber_" + xIdx).focus();
                return false;
            }
            xIdx = $("#idNebikiRowCount").val();
        }
    }

    return true ;

}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_TaxType
'*  機能概要    : 入力チェック（税種類）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
%>
function afValidateInput_TaxType() {
    if ($("input[name='nameTaxType']:checked").val()-0 === <% cwStr(P_CON_TAX_TYPE_SET) %>) {
        //設定有無ラジオボタンで「税種類を設定する」選択時のみ実施
        //数値ﾁｪｯｸ（年）
        //範囲ﾁｪｯｸ（年）
        //日付ﾁｪｯｸ
        if ($("#dateNewTaxTypeStartDay_Y").val() != "" || $("#dateNewTaxTypeStartDay_M").val() != "" || $("#dateNewTaxTypeStartDay_D").val() != "") {
            if ( !cfValidateIsDate_jQueryObj($("#dateNewTaxTypeStartDay_Y"), $("#dateNewTaxTypeStartDay_M"), $("#dateNewTaxTypeStartDay_D")) ) {
                return false;
            }
        }
    }
    return true ;
}

<%
'************************************************************************
'*  JS関数名    : asRefreshZentenInformation
'*  機能概要    : 全店設定用のhidden項目更新（DBアクセスあり）
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asRefreshZentenInformation() {
    var xbolReturnValue;
    <%' パラメータ取得 '%>
    var xDataMap;
    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idKigyoCd             : $("#idUsableKigyoNew").val()
        , idPosType             : $("#idUsableFormat").val()
        , idWorkCreateDate      : $("#idWorkCreateDate").val()
    }
    <%' 明細Divをクリア '%>
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asRefreshZentenInformation"
        ,url        : "../tmfk10/refreshZentenInformation_ajax.asp"
        ,data       : xDataMap
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            $("#idUsableZenten").val(json.lngUsableZenten);
            $("#idExistsZentenWithPosType").val(json.lngExistsZenten);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <% '処理無し' %>
        }
    });
    return xbolReturnValue;
}


<%
'************************************************************************
'*  JS関数名    : asCheck_NextButtonUsable
'*  機能概要    : 「次へ」ボタンの使用有無を判定（POS種別から次の画面有無を判断）
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asCheck_NextButtonUsable(){
    <%' パラメータ取得 '%>
    var xDataMap;
    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idPosType             : $("#idUsableFormat").val()
        , idWorkCreateDate      : $("#idWorkCreateDate").val()
    }
    <%' 明細Divをクリア '%>
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asCheckNextGamenNo"
        ,url        : "../tmfk10/checkNextGamenNo_ajax.asp"
        ,data       : xDataMap
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            $("#idNextGamenNo").val(json.lngNextGamenNo);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <% 'ﾎﾞﾀﾝ表示制御' %>
            if ($("#idUsableFormat").val() - 0 != -1){
                switch ($("#idNextGamenNo").val() - 0) {
                    case 0:
                        $("img[name=imgCmdUpdate]").show();
                        $("img[name=imgBtnNext]").hide();
                        <% '全店表示ボタンは、changeの別処理で制御する' %>
                        break;
                    default:
                        $("img[name=imgCmdUpdate]").hide();
                        $("img[name=imgBtnNext]").show();
                        <% '全店表示ボタンは、changeの別処理で制御する' %>
                        break;
                }
            }
            else{
                $("img[name=imgCmdUpdate]").hide();
                $("img[name=imgBtnNext]").show();
            }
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
    $("img[name=imgCmdUpdate]").hide();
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
        ,url        : "../tmfk10/TourokuLoad_meisai.asp"
        ,data       : xDataMap
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}


<%
'************************************************************************
'*  JS関数名    : asChangeShushinEndDay
'*  機能概要    : 集信終了日のSELECT(YMD)を変更した際の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChangeShushinEndDay(){
    apShushinEndDay.setWeekNameFunc();
    $("#idShushinEndDay").val($("#dateShushinEndDay_Y").val() + "/" + $("#dateShushinEndDay_M").val() + "/" +$("#dateShushinEndDay_D").val() )
}


<%
'************************************************************************
'*  JS関数名    : asCheckShushinEndDayChange
'*  機能概要    : 集信終了日のチェックボックスONOFF処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asCheckShushinEndDayChange(){
    <%' 「チェックON」時 '%>
    if ( $("#idCheckShushinEndDay").prop("checked") ){
        $("#idRadioShushinEndDay_0").prop("disabled", false)
        $("#idRadioShushinEndDay_1").prop("disabled", false)
        asRadioShushinEndDayChange();
    }
    <%' 「チェックOFF」時 '%>
    else {
        $("#idRadioShushinEndDay_0").prop("disabled", true)
        $("#idRadioShushinEndDay_1").prop("disabled", true)
        $("#dateShushinEndDay_Y").prop("disabled", true)
        $("#dateShushinEndDay_M").prop("disabled", true)
        $("#dateShushinEndDay_D").prop("disabled", true)
        $("#dateShushinEndDay_Cal").prop("disabled", true)
    }
}

<%
'************************************************************************
'*  JS関数名    : asRadioShushinEndDayChange
'*  機能概要    : 集信終了日のラジオボタン切替処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asRadioShushinEndDayChange(){
    <%' 日付指定選択時 '%>
    if ( $("#idRadioShushinEndDay_1").prop("checked") ) {
        $("#dateShushinEndDay_Y").prop("disabled", false)
        $("#dateShushinEndDay_M").prop("disabled", false)
        $("#dateShushinEndDay_D").prop("disabled", false)
        $("#dateShushinEndDay_Cal").prop("disabled", false)
    }
    else{
        $("#dateShushinEndDay_Y").prop("disabled", true)
        $("#dateShushinEndDay_M").prop("disabled", true)
        $("#dateShushinEndDay_D").prop("disabled", true)
        $("#dateShushinEndDay_Cal").prop("disabled", true)
    }
    
}




<%
'************************************************************************
'*  JS関数名    : asChangeDisplayZentenNextButton
'*  機能概要    : 新規画面「企業」「POS種別」選択時の、「全店設定準拠次へ」ボタン表示有無
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChangeDisplayZentenNextButton(){
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    var xKigyoCd = $("#idUsableKigyoNew").val() 
    var xTenpoCd = $("#idUsableTenpoNew").val() 
    var xPosType = $("#idUsableFormat").val() 
    if (xTenpoCd - 0 == 0) {
        <% '店舗が「0」の場合は、そもそも全店設定準拠はありえない' %>
        $("#idZentenCommitButton").val(0);
        $("#idZentenNextButton").val(0);
        asControl_ZentenButtonVisible(); 
    }
    else {
        <%' ボタンの表示非表示設定 '%>

        <%' パラメータ取得 '%>
        var xDataMap;
        xDataMap = {
            strLogName              : $("#strLogName").val() 
            , idKigyoCd             : xKigyoCd
            , idPosType             : xPosType
            , idWorkCreateDate      : $("#idWorkCreateDate").val()
        }
        <%' 明細Divをクリア '%>
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
            name       : "asChangeDisplayZentenNextButton"
            ,url        : "../tmfk10/refreshZentenNextButton_ajax.asp"
            ,data       : xDataMap
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                if (json.lngZentenExist != <% cwStr(P_CON_ZENTEN_NOTHING) %>) {
                    <%'ボタン表示'%>
                    if (json.lngUsableNextButton - 0 == 1) {
                        $("#idZentenNextButton").val(1);
                    }
                    else{
                        $("#idZentenNextButton").val(0);
                    }
                    $("#idZentenCommitButton").val(1);
                }
                else {
                    $("#idZentenNextButton").val(0);
                    $("#idZentenCommitButton").val(0);
                }
                asControl_ZentenButtonVisible();
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage_Insert("<% Response.Write MSG_ERR057 %>");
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
}


<%
'************************************************************************
'*  JS関数名    : asChangeUsableKigyo
'*  機能概要    : 企業選択変更時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChangeUsableKigyo(){
    <% '店舗が一度リセットされるため、「全店準拠の次へボタン」はいったん消す' %>
    $("#idZentenCommitButton").val(0);
    $("#idZentenNextButton").val(0);
    asControl_ZentenButtonVisible();
}


<%
'************************************************************************
'*  JS関数名    : asChangeUsableMaker
'*  機能概要    : メーカー選択変更時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChangeUsableMaker(){
    <% 'POS種別が一度リセットされるため、「全店準拠の次へボタン」はいったん消す' %>
    $("#idZentenCommitButton").val(0);
    $("#idZentenNextButton").val(0);
    asControl_ZentenButtonVisible();

    var xNewValue = $("#idUsableMaker").val();
    if (xNewValue - 0 == 0) {
        $("#idUsablePosName").val(-1);
        $("#idUsablePosName").prop("disabled", true);
    }
    else {
        $("#idUsablePosName").prop("disabled", false); 
        
        <%' 機種SELECTの再描画 '%>
        $("#divUsablePosName").hide();
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow();
        <%' パラメータ取得 '%>
        var xDataMap;
        xDataMap = {
            strLogName              : $("#strLogName").val() 
            , idUsableMaker         : xNewValue
            , idUsableTenpo         : $("#idUsableTenpoNew").val()
            , idPosName             : ""
            , idWorkCreateDate      : $("#idWorkCreateDate").val()
            , idSearchMode          : 0
        }
        
        <%' 明細Divをクリア '%>
        $("#divUsablePosName").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#divUsablePosName"
            ,name       : "asRefresh_PosName"
            ,url        : "../tmfk10/refreshUsablePosName_ajax.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                $("#divUsablePosName").html(responseText);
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
                $("#divUsablePosName").show();
                afAjaxWaitHide();
            }
        });
    }
}


<%
'************************************************************************
'*  JS関数名    : asChangeUsableKigyo_CopyWith
'*  機能概要    : 企業選択変更時（コピー元選択）の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChangeUsableKigyo_CopyWith(){
    var xNewValue = $("#idUsableKigyoCopyWith").val()
    if (xNewValue - 0 == 0) {
        $("#idUsableTenpoCopyWith").val(0);
        $("#idUsableTenpoCopyWith").prop("disabled", true);
    }
    else {
        $("#idUsableTenpoCopyWith").prop("disabled", false); 
        
        <%' 店舗SELECTの再描画 '%>
        $("#divUsableTenpo_CopyWith").hide();
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow();
        <%' パラメータ取得 '%>
        var xDataMap;
        xDataMap = {
            strLogName              : $("#strLogName").val() 
            , idKigyoCd             : xNewValue
            , idPosType             : $("#idTargetPosType").val()
            , idWorkCreateDate      : $("#idWorkCreateDate").val()
        }
        <%' 明細Divをクリア '%>
        $("#divUsableTenpo_CopyWith").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#divUsableTenpo_CopyWith"
            ,name       : "asRefresh_UsableTenpo_CopyWith"
            ,url        : "../tmfk10/refreshUsableTenpo_CopyWith_ajax.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                $("#divUsableTenpo_CopyWith").html(responseText);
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
                $("#divUsableTenpo_CopyWith").show();
                afAjaxWaitHide();
            }
        });
    }
}


<%
'************************************************************************
'*  JS関数名    : asChangeUsableKeiro
'*  機能概要    : 経路選択変更時の処理
'*  引数        : なし
'*  備考        : なし
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChangeUsableKeiro(){
    var xNewValue = $("#idUsableKeiro").val()
    if (xNewValue - 0 == 0) {
        $("#iddivLoginInformation").css("display", "none");
    }
    else {
        
        $("#iddivLoginInformation").css("display", "block");
        <%' 店舗SELECTの再描画 '%>
        $("#iddivLoginInformation").hide();
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow();
        <%' パラメータ取得 '%>
        var xDataMap;
        xDataMap = {
            strLogName              : $("#strLogName").val() 
            , idKeiroCd             : xNewValue
            , idKigyoCd             : $("#idTargetKigyoCd").val() 
            , idTenpoCd             : $("#idTargetTenpoCd").val()
            , idPosType             : $("#idTargetPosType").val() 
            , idWorkCreateDate      : $("#idWorkCreateDate").val()
        }
        <%' 明細Divをクリア '%>
        $("#iddivLoginInformation").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#iddivLoginInformation"
            ,name       : "asRefresh_SelectedKeiro"
            ,url        : "../tmfk10/refreshSelectedKeiro_ajax.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
                $("#iddivLoginInformation").html(responseText);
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
                $("#iddivLoginInformation").show();
                afAjaxWaitHide();
            }
        });
    }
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
    var xDataMap;
    xDataMap = {
        strLogName              : $("#strLogName").val() 
        , idselMaker            : $("#idUsableMaker").val() 
        , lngFormatMulti        : 0
        , lngNoSelectNameOnOff  : 0
        , strSelectBoxID        : "idUsableFormat"
    }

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
            <% '再描画となるため、再紐付け' %>
            $("#idUsableFormat").change(asChangeDeleteButtonShowHide);
            $("#idUsableFormat").change(asRefreshZentenInformation);
            $("#idUsableFormat").change(asChangeDisplayZentenNextButton);
            $("#idUsableFormat").change(asCheck_NextButtonUsable);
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
'************************************************************************************
'*  JS関数名    : asOnChangeTecUriageTaxCalc
'*  機能概要    : 「TEC売上税抜計算」変更時の処理
'*  引数        : vFlg       : 「TEC売上税抜計算」の選択値
'*              : vClassName : クラス名
'*  備考        : 
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************************
%>
function asOnChangeTecUriageTaxCalc(vFlg, vClassName){
    var xstrSuffix = "";
    if (vClassName === "clsTecUriageTaxCalc_Common") {
        xstrSuffix = "Common";
    } else {
        xstrSuffix = "Unique";
    }
    switch (vFlg){
        case <% cwStr(P_CON_TEC_URIAGE_TAX_CALC_NOT_CALC) %>:
            //レジ情報のまま取込
            $(".clsTecUriageTaxCalcHasuKubun_" + xstrSuffix + " :radio").prop("disabled",true);
            break;
        case <% cwStr(P_CON_TEC_URIAGE_TAX_CALC_CALC) %>:
            //税抜で計算
            $(".clsTecUriageTaxCalcHasuKubun_" + xstrSuffix + " :radio").prop("disabled",false);
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : afAddRowUriage
'*  機能概要    : 売上区分行追加
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afAddRowUriage(){
    <% '現在の表示件数取得' %>
    var xCount = $("#idUriageRowCount").val() - 0;
    
    <% 'コピー元からクローンオブジェクト作成' %>
    var $xClone = $("#tbodyBase_InsertRecord tr").clone();
    
    <% 'クローンオブジェクトのID、for、nameを変える' %>
    $xClone.find("input.idEditable").attr("id","idEditable_" + xCount);
    $xClone.find("input.idNumber").attr("id","idNumber_" + xCount);
    $xClone.find("input.idName").attr("id","idName_" + xCount);

    for (var xIdx = <% cwStr(P_CON_URIAGE_KUBUN_MIN) %>; xIdx <= <% cwStr(P_CON_URIAGE_KUBUN_MAX) %> ; xIdx++){
        if ($xClone.find("input.idKubun" + xIdx)[0]){
            <% 'POS種別により区分のラジオ数が異なるので、存在チェックの上で実施' %>
            $xClone.find("input.idKubun" + xIdx).attr("id","idKubun" + xIdx + "_" + xCount);
            $xClone.find("input.idKubun" + xIdx).attr("name","idKubun_" + xCount);
            $xClone.find("label.idKubunLabel" + xIdx).attr("id","idKubunLabel" + xIdx + "_" + xCount);
            $xClone.find("label.idKubunLabel" + xIdx).attr("for","idKubun" + xIdx + "_" + xCount);
        }
    }
    $xClone.find("select.idTicket").attr("id","idTicket_" + xCount);
    $xClone.find("input.idPriority").attr("id","idPriority_" + xCount);
    $xClone.find("input.idGaibu").attr("id","idGaibu_" + xCount);
    
    <% '表示テーブルへクローン情報を差し込み' %>
    $xClone.appendTo("#tbodyMeisai_InsertRecord");

    <% 'パラメタ追加' %>
    asAddParameterUriageKubun(xCount, $("#idTicketUse").val() - 0, $("#idGaibuRenkei").val() - 0);

    <% '表示件数補正' %>
    $("#idUriageRowCount").val(xCount + 1);
}



<%'
'************************************************************************
'*  JS関数名    : afAddRowNebiki
'*  機能概要    : 売上区分行追加
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function afAddRowNebiki(){
    <% '現在の表示件数取得' %>
    var xCount = $("#idNebikiRowCount").val() - 0;
    
    <% 'コピー元からクローンオブジェクト作成' %>
    var $xClone = $("#tbodyBase_InsertRecord tr").clone();
    
    <% 'クローンオブジェクトのID、for、nameを変える' %>
    $xClone.find("input.idEditable").attr("id","idEditable_" + xCount);
    $xClone.find("input.idNumber").attr("id","idNumber_" + xCount);
    $xClone.find("input.idName").attr("id","idName_" + xCount);
    for (var xIdx = <% cwStr(P_CON_NEBIKI_KUBUN_MIN) %>; xIdx <= <% cwStr(P_CON_NEBIKI_KUBUN_MAX) %> ; xIdx++){
        $xClone.find("input.idKubun" + xIdx).attr("id","idKubun" + xIdx + "_" + xCount);
        $xClone.find("input.idKubun" + xIdx).attr("name","idKubun_" + xCount);
        $xClone.find("label.idKubunLabel" + xIdx).attr("id","idKubunLabel" + xIdx + "_" + xCount);
        $xClone.find("label.idKubunLabel" + xIdx).attr("for","idKubun" + xIdx + "_" + xCount);
    }
    $xClone.find("select.idTicket").attr("id","idTicket_" + xCount);
    $xClone.find("input.idPriority").attr("id","idPriority_" + xCount);
    $xClone.find("input.idGaibu").attr("id","idGaibu_" + xCount);
    
    <% '表示テーブルへクローン情報を差し込み' %>
    $xClone.appendTo("#tbodyMeisai_InsertRecord");

    <% 'パラメタ追加' %>
    asAddParameterNebikiKubun(xCount, $("#idTicketUse").val() - 0, $("#idGaibuRenkei").val() - 0);

    <% '表示件数補正' %>
    $("#idNebikiRowCount").val(xCount + 1);
}

<%'
'************************************************************************
'*  JS関数名    : asAddParameterUriageKubun
'*  機能概要    : 売上区分の明細行パラメタ追加
'*  引数        : vIdx        ：追加の行番号
'*              : vTicketUse  ：チケット使用有無
'*              : vGaibuRenkei：外部連携有無
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asAddParameterUriageKubun(vIdx, vTicketUse, vGaibuRenkei){
    apTourokuParameter.addFormDefById("idEditable_" + vIdx);
    apTourokuParameter.addFormDefById("idNumber_" + vIdx);
    apTourokuParameter.addFormDefById("idName_" + vIdx);

    for (var xIdx = <% cwStr(P_CON_URIAGE_KUBUN_MIN) %>; xIdx <= <% cwStr(P_CON_URIAGE_KUBUN_MAX) %> ; xIdx++){
        if ($("#idKubun" + xIdx + "_" + vIdx)[0]){
            <% 'POS種別により区分のラジオ数が異なるので、存在チェックの上で実施' %>
            apTourokuParameter.addFormDefById("idKubun" + xIdx + "_" + vIdx);
            apTourokuParameter.addFormDefById("idKubunLabel" + xIdx + "_" + vIdx);
        }
    }
    if (vTicketUse - 0 == 1) {
        apTourokuParameter.addFormDefById("idTicket_" + vIdx);
    }
    apTourokuParameter.addFormDefById("idPriority_" + vIdx);
    if (vGaibuRenkei - 0 == 2) {
        apTourokuParameter.addFormDefById("idGaibu_" + vIdx);
    }
}


<%'
'************************************************************************
'*  JS関数名    : asAddParameterNebikiKubun
'*  機能概要    : 値引区分の明細行パラメタ追加
'*  引数        : vIdx        ：追加の行番号
'*              : vTicketUse  ：チケット使用有無
'*              : vGaibuRenkei：外部連携有無
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asAddParameterNebikiKubun(vIdx, vTicketUse, vGaibuRenkei){
    apTourokuParameter.addFormDefById("idEditable_" + vIdx);
    apTourokuParameter.addFormDefById("idNumber_" + vIdx);
    apTourokuParameter.addFormDefById("idName_" + vIdx);
    for (var xIdx = <% cwStr(P_CON_NEBIKI_KUBUN_MIN) %>; xIdx <= <% cwStr(P_CON_NEBIKI_KUBUN_MAX) %> ; xIdx++){
        apTourokuParameter.addFormDefById("idKubun" + xIdx + "_" + vIdx);
        apTourokuParameter.addFormDefById("idKubunLabel" + xIdx + "_" + vIdx);
    }
    if (vTicketUse - 0 == 1) {
        apTourokuParameter.addFormDefById("idTicket_" + vIdx);
    }
    apTourokuParameter.addFormDefById("idPriority_" + vIdx);
    if (vGaibuRenkei - 0 == 2) {
        apTourokuParameter.addFormDefById("idGaibu_" + vIdx);
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeNewTaxTypeStartDay
'*  機能概要    : 新税種類開始日(YMD)を変更した際の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
%>
function asChangeNewTaxTypeStartDay(){
    apNewTaxTypeStartDay.setWeekNameFunc();
    $("#idNewTaxTypeStartDay").val($("#dateNewTaxTypeStartDay_Y").val() + "/" + $("#dateNewTaxTypeStartDay_M").val() + "/" +$("#dateNewTaxTypeStartDay_D").val() )

    //新税種類開始日が空白の場合、新税種類の項目は非活性
    if ($("#dateNewTaxTypeStartDay_Y").val() === "" && $("#dateNewTaxTypeStartDay_M").val() === "" && $("#dateNewTaxTypeStartDay_D").val() === "") {
        $(".new_tax_type :radio").prop("disabled", true);
        $("#idNewTaxTypeStartDay").val("9999/99/99");
    } else {
        $(".new_tax_type :radio").prop("disabled", false);
    }
}

<%'
'************************************************************************************
'*  JS関数名    : asOnChangeTaxTypeSet
'*  機能概要    : 「税種類設定有無」変更時の処理
'*  引数        : vFlg : 「税種類設定」の選択値
'*  備考        : 「メーカーの推奨設定を使用する」ならば税種類設定項目を非活性にする
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************************
%>
function asOnChangeTaxTypeSet(vFlg){
    switch (vFlg){
        case <% cwStr(P_CON_TAX_TYPE_NOT_SET) %>:
            //メーカーの推奨設定を使用する
            $("#tbodyTaxType :input, #dateNewTaxTypeStartDay_Cal").prop("disabled", true);
            break;
        case <% cwStr(P_CON_TAX_TYPE_SET) %>:
            //税種類を設定する
            $("#tbodyTaxType :input, #dateNewTaxTypeStartDay_Cal").prop("disabled", false);
            asChangeNewTaxTypeStartDay();
            break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeChohyoSelection
'*  機能概要    : 売上実績画面の帳票選択（手動）による実績選択の自動変更
'*  引数        : vstrIdxChohyo：帳票の番号（左から、1,2,3・・・）
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChangeChohyoSelection(vstrIdxChohyo){
    <% 'フラグ「ON」への変更' %>
    if ( $("#idChohyoCheck_" + vstrIdxChohyo).prop("checked") ) {  
        <% 'ループで実績数（表示の行数）分回し、それぞれの「チェック」により判定' %>
        for (var xIdxRow = 0; xIdxRow < $("#idJissekiWrite").val() - 0; xIdxRow++) {
            if ( ($("#idCheckRowCol_" + xIdxRow + "_" + vstrIdxChohyo).val() == 1) && ($("#idJisseki_" + xIdxRow).prop('disabled') == false) ) { 
                <% '該当行が「○」で、実績のチェックボックスが使用可能な場合、処理' %>
                $("#idJisseki_" + xIdxRow).prop("checked", true);
            }
        }
    }

    <% 'フラグ「OFF」への変更' %>
    else {
        for (var xIdxRow = 0; xIdxRow < $("#idJissekiWrite").val() - 0; xIdxRow++) {
            if ( ($("#idCheckRowCol_" + xIdxRow + "_" + vstrIdxChohyo).val() == 1) && ($("#idJisseki_" + xIdxRow).prop('disabled') == false) ) { 
                <% '帳票１列目から（０列目は必須のため飛ばす）、帳票の「チェックBOXがON」と表の「○」で判定' %>
                var xlngKirikaeToOff = 1;
                for (var xIdxCol = 1; xIdxCol < $("#idChohyoShurui").val() - 0; xIdxCol++ ){
                    if ( $("#idCheckRowCol_" + xIdxRow + "_" + xIdxCol).val() - 0 == 1 && $("#idChohyoCheck_" + xIdxCol).prop("checked") ) { 
                        <% '対象でチェックONの帳票があれば、OFFにはしない' %>
                        xlngKirikaeToOff = 0;
                    }
                }
                if (xlngKirikaeToOff == 1) {
                    $("#idJisseki_" + xIdxRow).prop("checked", false);
                }
            }
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeJissekiSelection
'*  機能概要    : 売上実績画面の実績選択（手動）による帳票選択の自動変更
'*  引数        : vstrIdxJisseki：実績の番号（上から、0,1,2・・・）
'*  備考        : 無し
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asChangeJissekiSelection(vstrIdxJisseki){
    <% 'フラグ「ON」への変更' %>
    if ( $("#idJisseki_" + vstrIdxJisseki).prop("checked") ) {  
        <% 'ループで帳票数（帳票表示の列数）分回し、それぞれの「チェック」により判定' %>
        for (var xIdxCol = 0; xIdxCol < $("#idChohyoShurui").val() - 0; xIdxCol++) {
            if ( ($("#idCheckRowCol_" + vstrIdxJisseki + "_" + xIdxCol).val() == 1) ) { 
                var xlngKirikaeToOn = 1;
                <% '該当行が「○」な場合、処理' %>
                <% '売上実績の１行目（番号０）から、実績の「チェックBOXがON」と表の「○」で判定' %>
                for (var xIdxRow = 0; xIdxRow < $("#idJissekiWrite").val() - 0; xIdxRow++ ){
                    if ( $("#idCheckRowCol_" + xIdxRow + "_" + xIdxCol).val() - 0 == 1 && $("#idJisseki_" + xIdxRow).prop("checked") == false ) { 
                        xlngKirikaeToOn = 0;
                    }
                }
                if (xlngKirikaeToOn == 1){
                    $("#idChohyoCheck_" + xIdxCol).prop("checked", true);
                }
            }
        }
    }

    <% 'フラグ「OFF」への変更' %>
    else {
        <% 'ループで帳票数（帳票表示の列数）分回し、それぞれの「チェック」により判定' %>
        for (var xIdxCol = 1; xIdxCol < $("#idChohyoShurui").val() - 0; xIdxCol++) {
            if ( ($("#idCheckRowCol_" + vstrIdxJisseki + "_" + xIdxCol).val() == 1) ) { 
                <% '該当行が「○」な場合、処理' %>
                $("#idChohyoCheck_" + xIdxCol).prop("checked", false);
            }
        }
    }
}


<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************************
'*  JS関数名    : asOnChangeServerPriority
'*  機能概要    : 「ｻｰﾊﾞ優先ﾌﾗｸﾞ」変更時の処理
'*  引数        : vFlg : 「ｻｰﾊﾞ優先ﾌﾗｸﾞ」の選択値
'*  備考        : ｻｰﾊﾞ優先ﾌﾗｸﾞが「レジの情報から取得」ならば詳細項目ﾌﾗｸﾞも「レジの情報から取得」を選択し、非活性にする
'*  更新履歴    : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'************************************************************************************
%>
function asOnChangeServerPriority(vFlg){

    switch (vFlg){
        case <% cwStr(P_CON_SERVERPRIORITY_LOCAL) %>:
            //詳細項目ﾌﾗｸﾞも「レジの情報から取得」を選択し、非活性にする
            $(".clsServerPriorityDetail :radio").val(["<% cwStr(P_CON_SERVERPRIORITY_LOCAL) %>"]);
            $(".clsServerPriorityDetail :radio").prop("disabled",true);
            break;
        case <% cwStr(P_CON_SERVERPRIORITY_SERVER_DETAIL) %>:
            //詳細項目ﾌﾗｸﾞを活性にする
            $(".clsServerPriorityDetail :radio").prop("disabled",false);
            break;
    }
}

// -->
</script>
<%
End Sub
%>
