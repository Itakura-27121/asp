<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : description_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.4.18 No.362 営業コメント入力設定マスタ明細増対応（help-7651） by 川上
'************************************************************************


Sub asCreateJavascriptHtml_Description()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Description() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    '業態セレクトボックスを利用
    Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
    Call csIncludeGyotaiSearchHeader_Param(False, apblnConst_DebugMode)

    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", apblnConst_DebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("intTenpo", apblnConst_DebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)

    End If

%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
    '文字数をカウント(全角は2文字)
    Call csFuncChkLength()
    'コードチェック(数字のみ許可)
    Call csFuncIsCode()
    'コードチェック(空白チェック)
    Call csFuncIsBlank()
    'コードチェック(全角入力チェック)
    Call csFuncChkZenkaku()
%>
var apDescriptionParameter;
var apMeisaiParameter;
var apInsertParameter;
var apUpdateDateFrom;
var apUpdateDateTo;
var apRangeDateFrom;
var apDisplayDateFrom;
var apDisplayDateTo;

var apMenuBaseDate;

var apobjDisplayDateFrom;
var apobjDisplayDateTo;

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
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    apMeisaiParameter = cfCreateParameterObj();
    apInsertParameter = cfCreateParameterObj("divInsertLayer");
    <%'DateObj取得'%>
    apUpdateDateFrom = cfCreateDateObj("dateUpdateDateFrom", "使用開始日");
    apUpdateDateTo = cfCreateDateObj("dateUpdateDateTo", "更新日付(To)");
    apRangeDateFrom = cfCreateDateObj("dateRangeDateFrom", "日付範囲(From)");
    apRangeDateFrom.setWeekNameFunc = apRangeDateFrom.setWeekName;
    apRangeDateFrom.setWeekName = asChangeRangeDate;

    apMenuBaseDate = cfCreateDateObj("idMenuSearch_TargetDay", "メニュー基準日");
    apMenuBaseDate.setWeekName;


    
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $("img.img_button").live("click", function(){

        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
        case "imgCmdSearch":    <%'『検索実行』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateDescription()) {
                break;
            }
            
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgCmdInsert":    <%'『新規登録』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'レイヤ表示 '%>
            asOpenPopupInsertLayer();
            break;
        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力値を検証する '%>
            if (!afValidateDescription()) {
                break;
            }

            if (!confirm(MSG_COMF003)) {
                break;
            }
        
            <%'明細更新実行 '%>
            asUpdate_Comment();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeDescriptionDisplay();
            break;
        case "imgUpdateDateFrom_Calender":  <%' 『更新日付(From)』（カレンダー） '%>
            apUpdateDateFrom.top  = $("#divInsertLayer").position().top  + 80 ;
            apUpdateDateFrom.left = $("#divInsertLayer").position().left + 270 ;
            apUpdateDateFrom.showCalendar();
            break;
        case "imgUpdateDateTo_Calender":    <%' 『更新日付(To)』（カレンダー） '%>
            apUpdateDateTo.showCalendar();
            break;
        case "imgRangeDateFrom_Calender":    <%' 『日付範囲(From)』（カレンダー） '%>
            apRangeDateFrom.showCalendar();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(false);
            }
            break;
        case "imgInsert_Insert":    <%'『更新』（新規登録レイヤ・ボタン） '%>

            <%'更新有無確認%>
            if ($("#hidChangedYet").val() == 0) {
                if ($("#hidRegistMode").val() != <% = P_CON_REGIST_MODE_CPY%>){
                    alert("変更がないため更新は行いません。");
                    break;
                }
            }
            
            <%'入力値を検証する '%>
            if (!afValidateInput_Insert()) {
                break;
            }
            <%'実行確認のconfirmはValidate内で実施'%>
            
            <%'登録実行 '%>
            asInsert_Insert();
            break;
        case "imgDelete_Insert": <%' 『削除』（新規登録レイヤ・ボタン） '%>

            if (confirm("削除してよろしいですか？")) {
                asDeleteMeisai();
            }
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });

    <%' cfClosePopupに割り込み：疑似３重レイヤのため、メニュー検索表示時はレイヤは閉じずに表示の切り替えのみ %>
    var funcOriginal = cfClosePopup;
    cfClosePopup = function() {
        var xdivobjIns  = $("#divInsertLayer");
        var xdivobjMenu = $("#divMenuSearchLayer");
        if (xdivobjMenu.css('display') == 'block' ) {
            xdivobjIns.show();
            xdivobjMenu.hide();
        }
        else {
            funcOriginal();
         }
    }
        
    <%'カレンダーの設定 '%>
    $("#dateUpdateDateFrom_Y, #dateUpdateDateFrom_M, #dateUpdateDateFrom_D").change(apUpdateDateFrom.setWeekName);
    $("#dateUpdateDateTo_Y, #dateUpdateDateTo_M, #dateUpdateDateTo_D").change(apUpdateDateTo.setWeekName);
    $("#dateRangeDateFrom_Y, #dateRangeDateFrom_M, #dateRangeDateFrom_D, #intRangeDateDays").change(asChangeRangeDate);
    
    <%'表示初期化処理 '%>
    asInitialize(true);
    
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
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmDescription.reset();
    }
        
    $("#intDisplayCount").val(csLoadCookie("intDisplayCount", 10));
    $("#intSetupRadio_1").checked = false;
    $("#intSetupRadio_2").checked = false;
    $("#intSetupRadio_3").checked = false;
    document.getElementById("intSetupRadio_" + csLoadCookie("intSetupRadio", <% cwStr(P_CON_SETUP_RADIO_ALL) %>)).checked = true;
        
    <%'表示制御 '%>
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdCategory]").show();
        $("img[name=imgCmdComment]").show();
        $("img[name=imgCmdDescription]").show();
        $("img[name=imgCmdAchievements]").show();
        $("img[name=imgCmdUpdate]").show();

        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdInsert]").show();

        apUpdateDateFrom.setWeekName();
        asChangeRangeDate();
        asToggleDivDescription(true);
        if (!vResetFlg) {
            <%'コマンドボタンの表示制御 '%>
            $("img[name=imgCmdSearch]").show();
            $("img[name=imgCmdInsert]").show();
            
            <%'コマンド部の横幅調整 '%>
            csSetCommandWidth();
        }

}


<%
'************************************************************************
'*  JS関数名    : afValidateDescription
'*  機能概要    : 明細グループ詳細設定画面の入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateDescription(){

    <%'テーブル内入力のチェック%>
    if (!afValidateDescription_Sub()) {
        return false;
    }
    
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afValidateDescription_Sub
'*  機能概要    : 明細グループ詳細設定画面の入力検索条件を検証する
'*  引数        : なし
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateDescription_Sub(){

    <%' var xlngRecordCnt = $("#lngRecordCnt").val() - 0; %>
    var $xObj;
    
    <%'チェックボックスのチェック無し%>
    
    if (($("#chkKigyoKyotsu").get()[0].checked == false) &&
        ($("#chkGyotaiKyotsu").get()[0].checked == false) && 
        ($("#chkTenpoKobetsu").get()[0].checked == false))    {
        alert("<% = P_CON_ERROR_MESSAGE_NOCHECK%>");
        $("#chkKigyoKyotsu").focus();
        return false ;
    }
       
    <%'店舗のセレクトボックスの選択無し%>
    if (($("#intTenpo")[0].selectedIndex < 0)){
        alert("<% = P_CON_ERROR_MESSAGE_NOTENPO%>");
        $("#intTenpo").focus();
        return false ;
    }
    
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asChangeDescriptionDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asChangeDescriptionDisplay() {
    asToggleDivDescription($("#divDescription").css("display") !== "block");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleDivDescription
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asToggleDivDescription(vFlg) {
    $("#divDescription").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
}

<%'
'************************************************************************
'*  JS関数名    : asChangeRangeDate
'*  機能概要    : 日付範囲(From)の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asChangeRangeDate() {
    apRangeDateFrom.setWeekNameFunc();
    var xMoment = moment(cfGetDateByKey("dateRangeDateFrom"), "YYYY/MM/DD");
    var xDiff = $("#intRangeDateDays").val() - 1;
    xMoment.add("days", xDiff);
    $("#idRangeDateTo").text(xMoment.format("YYYY年MM月DD日(ddd)"));
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'検索条件につかうhidden値の設定(通常検索時のみ実施)%>
    document.getElementById("hidKigyoKyotsu").value    = document.getElementById("chkKigyoKyotsu").checked;
    document.getElementById("hidGyotaiKyotsu").value   = document.getElementById("chkGyotaiKyotsu").checked;
    document.getElementById("hidTenpoKobetsu").value   = document.getElementById("chkTenpoKobetsu").checked;
    document.getElementById("hidGyotaiSelector").value = document.getElementById("idGyotaiSelector").value;
    document.getElementById("hidTenpo").value          = document.getElementById("intTenpo").value;
    
    document.getElementById("hidGyotaiSelectorName").value = $("#idGyotaiSelector option:selected").text();
    var xlistTenpoName = $("*[name=selTenpo]").val();
    var xtmpSelectedTenpo = "";
    var xtmpSelectedTenpoNameTop = "";
    for (var xIdx = 0; xIdx < xlistTenpoName.length; xIdx++){
        if (xtmpSelectedTenpoNameTop == ""){
            xtmpSelectedTenpoNameTop = $("*[name=selTenpo] [value='" + xlistTenpoName[xIdx] +"']").text();
        }
        
        if (xtmpSelectedTenpo != "") {
            xtmpSelectedTenpo += ",";
        }
        xtmpSelectedTenpo += $("*[name=selTenpo] [value='" + xlistTenpoName[xIdx] +"']").val();
    }
    document.getElementById("hidTenpoName").value      = xtmpSelectedTenpoNameTop;
    document.getElementById("hidTenpo").value          = xtmpSelectedTenpo;

    var rdoSetup = document.getElementsByName("intSetupRadio");
    for (var vIdxx = 0 ; vIdxx < rdoSetup.length; vIdxx++) {
        if (rdoSetup[vIdxx].checked ) {
            document.getElementById("hidSetupRadio").value  = rdoSetup[vIdxx].value;
        }
    }

    <%'クッキー値保存 '%>
    apDescriptionParameter.addCookieDef("intDisplayCount");
    apDescriptionParameter.addCookieDef("intSetupRadio");
    apDescriptionParameter.saveCookie();

    <%'パラメータ取得 '%>
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apDescriptionParameter.getDataMap();

    <%'検索ボタン押下時は、カレントページは１にもどす%>
    xDataMap["intCurrentPage"] = 1;
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divMeisai").load
        (  "../tmfj90/descriptionLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}
function asMeisaiSearch_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            $("img[name=imgCmdUpdate]").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("intCurrentPage");
            apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidCurrentPage");
            apMeisaiParameter.addFormDefById("hidMaxPage");
            apMeisaiParameter.addFormDefById("strSourceId");
            var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivDescription(false);
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var $xObj;
    for (var vIdxx = 0; vIdxx < xlngRecordCnt ; vIdxx++) {
        <%'名称：禁則チェック・全角文字数チェック(30) '%>
        $xObj = $("#strPrototypeName_" + vIdxx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
            return false;
        }
        <%'数量：数値チェック(8,0) '%>
        $xObj = $("#lngPrototypeAmount_" + vIdxx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
            return false;
        }
        <%'倍率：数値チェック(4,3) '%>
        $xObj = $("#curPrototypeRate_" + vIdxx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 3)) {
            return false;
        }
        <%'ファイル名：ファイル名禁則チェック・半角文字数チェック(100) '%>
        $xObj = $("#strPrototypeFileName_" + vIdxx);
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
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        
        <%'カレントページの設定%>
        switch (vObj.id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            $("#hidCurrentPage").val(1);
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            $("#hidCurrentPage").val($("#intCurrentPage").val() - 1);
            break;
        case "intCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#intCurrentPage").val());
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            $("#hidCurrentPage").val($("#intCurrentPage").val() - 0 + 1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            break;
        case "intMeisaiDisplayCount":       <%'表示件数変更'%>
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
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apDescriptionParameter.getDataMap();
    xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
    xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divResult_MeisaiSearch").load
        (  "../tmfj90/descriptionLoad_meisai.asp"
          , xDataMap
          , function(text, status) {asMeisaiSearch_CallBack(text, status);}
        );
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupInsertLayer
'*  機能概要    : 新規登録レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
var apResultInsertLayer;
function asOpenPopupInsertLayer() {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("img[name=imgCmdUpdate]").hide();
    
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' メッセージクリア '%>
    $("#spanMessage_Insert").html("");
    $("#idMessageBlock_Insert").hide();

    <%' レイヤ表示モード設定 %>
    $("#hidRegistMode").val(<% = P_CON_REGIST_MODE_NEW%>) ;
    <%' 選択情報設定 %>
    $("#hidSelectedGyotai").val(0);
    $("#hidSelectedTenpo").val(0);
    <%'パラメータ取得 '%>
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apDescriptionParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divDescriptionCreateData").load
      ( "../tmfj90/descriptionAjax_registLayer.asp"
      , xDataMap
      , function(text, status) {asOpenPopupInsertLayer_CallBack(text, status);}
      );
}
function asOpenPopupInsertLayer_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidInsertLayerResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            $("#divDescriptionCreateData").show();
            asConsoleLog("更新用ParameterObjの初期化");
            apInsertParameter.initialize();
            apInsertParameter.addFormDefById("intSetupUnitSelect_1");
            apInsertParameter.addFormDefById("intSetupUnitSelect_2");
            apInsertParameter.addFormDefById("intSetupUnitSelect_3");
            apInsertParameter.addFormDefById("intSetupUnitSelect");
            apInsertParameter.addFormDefById("idGyotaiSelector_Unique");
            apInsertParameter.addFormDefById("idTenpoSelector_Unique");
            apInsertParameter.addFormDefById("intPatternSelect_1");
            apInsertParameter.addFormDefById("intPatternSelect_2");
            apInsertParameter.addFormDefById("dateUpdateDateFrom_Y");
            apInsertParameter.addFormDefById("dateUpdateDateFrom_M");
            apInsertParameter.addFormDefById("dateUpdateDateFrom_D");
            apInsertParameter.addFormDefById("hidRegistMode");
            apInsertParameter.addFormDefById("hidSelectedGyotai");
            apInsertParameter.addFormDefById("hidSelectedTenpo");
            var xlngRecordCnt = <% = P_CON_MAX_AT_PATTERN%>;
            for (var vIdxx = 0; vIdxx <  xlngRecordCnt; vIdxx++) {
                apInsertParameter.addFormDefById("idSelectBunrui_" + vIdxx);
                apInsertParameter.addFormDefById("idSelectMenuGroup_" + vIdxx);
                apInsertParameter.addFormDefById("idSelectMenuBumon_" + vIdxx);
                apInsertParameter.addFormDefById("idTextMenuCode_" + vIdxx);
                apInsertParameter.addFormDefById("idLabelMenuName_" + vIdxx);
                apInsertParameter.addFormDefById("idBtnMenu_" + vIdxx);
                apInsertParameter.addFormDefById("idTextDirect_" + vIdxx);
                apInsertParameter.addFormDefById("idTextUnit_" + vIdxx);
                apInsertParameter.addFormDefById("idTextOrderby_" + vIdxx);
                apInsertParameter.addFormDefById("idDisplayFrom_" + vIdxx + "_Y");
                apInsertParameter.addFormDefById("idDisplayFrom_" + vIdxx + "_M");
                apInsertParameter.addFormDefById("idDisplayFrom_" + vIdxx + "_D");
                apInsertParameter.addFormDefById("hidDisplayDateFrom_" + vIdxx);
                apInsertParameter.addFormDefById("idDisplayTo_" + vIdxx + "_Y");
                apInsertParameter.addFormDefById("idDisplayTo_" + vIdxx + "_M");
                apInsertParameter.addFormDefById("idDisplayTo_" + vIdxx + "_D");
            }
            asConsoleLog("更新用ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_RegistLayer("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(P_CON_RESULT_CODE_NO_ALL_REGISTERED)%>:
            <%' 空き無し '%>
            //asShowMessage_RegistLayer("<% Response.Write P_CON_INFO_MESSAGE_REGISTERED %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_RegistLayer("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage_RegistLayer("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    cfConfirmClosePopup = function() {return true};
    <%'削除ボタンの表示設定（更新で、DBからの取得が０件でない場合のみ表示）%>
    if ($("#hidRegistMode").val() == <% = P_CON_REGIST_MODE_UPD%> && ($("#hidDisplayDeleteButton").val() != 0)) {
        $("#idDelete_Insert").css("display", "block");
    } else {
        $("#idDelete_Insert").css("display", "none");
    }
    
    <%'更新ボタンの表示設定%>
    $("#idInsert_Insert").css("display", "block");
    if ($("#hidRegistMode").val() == <% = P_CON_REGIST_MODE_NEW%> || $("#hidRegistMode").val() == <% = P_CON_REGIST_MODE_CPY%>) {
        if ($("#hidRegistPossibleCount").val() == 0) {
            $("#idInsert_Insert").css("display", "none");
        }
    }

    <%'ただし、エラーの場合はボタン消す'%>
    if (status != "success" || ($("#hidInsertLayerResult").val() - 0) != <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>){
        $("#idInsert_Insert").css("display", "none");
        $("#idDelete_Insert").css("display", "none");
    }
    
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asInitialize_Insert(false);
    asShowLayer("divInsertLayer");
    asToggleDivDescription(false);
    afAjaxWaitHide();
    
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_RegistLayer
'*  機能概要    : 指定メッセージを表示する（登録レイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asShowMessage_RegistLayer(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#divMain_Insert").hide();
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupUpdateLayer
'*  機能概要    : 更新レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
var apResultInsertLayer;
function asOpenPopupUpdateLayer(vGyotai, vGyotaiName, vTenpo, vTenpoName, vChangePattern) {
    if (vChangePattern != 0 && $("#hidChangedYet").val() == 1){
        if (vChangePattern == $("#hidFromChangePatternAtCopyAndUpdate").val()) {
            return true;
        }
        else
        {
            if (!confirm("<% = P_CON_CONFIRM_MESSAGE_CANCEL %>")) {
                $("#intPatternSelect_" + $("#hidSelectedPattern").val()).prop("checked", true);
                return false;
            }
        }
    }
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("img[name=imgCmdUpdate]").hide();
    <%' レイヤ表示モード設定 %>
    $("#hidRegistMode").val(<% = P_CON_REGIST_MODE_UPD%>);
    <%' 選択情報設定 %>
    $("#hidSelectedGyotai").val(vGyotai);
    $("#hidSelectedGyotaiName").val(vGyotaiName);
    $("#hidSelectedTenpo").val(vTenpo);
    $("#hidSelectedTenpoName").val(vTenpoName);
    $("#hidFromChangePatternAtCopyAndUpdate").val(vChangePattern);
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' メッセージクリア '%>
    $("#spanMessage_Insert").html("");
    $("#idMessageBlock_Insert").hide();

    <%'パラメータ取得 '%>
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apDescriptionParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOpenPopupUpdateLayer")
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divDescriptionCreateData").load
      ( "../tmfj90/descriptionAjax_registLayer.asp"
      , xDataMap
      , function(text, status) {asOpenPopupUpdateLayer_CallBack(text, status);}
      );
}
function asOpenPopupUpdateLayer_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidInsertLayerResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            $("#divDescriptionCreateData").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("更新用ParameterObjの初期化");
            apInsertParameter.initialize();
            apInsertParameter.addFormDefById("intPatternSelect_1");
            apInsertParameter.addFormDefById("intPatternSelect_2");
            apInsertParameter.addFormDefById("dateUpdateDateFrom_Y");
            apInsertParameter.addFormDefById("dateUpdateDateFrom_M");
            apInsertParameter.addFormDefById("dateUpdateDateFrom_D");
            apInsertParameter.addFormDefById("hidRegistMode");
            apInsertParameter.addFormDefById("hidSelectedGyotai");
            apInsertParameter.addFormDefById("hidSelectedTenpo");
            var xlngRecordCnt = <% = P_CON_MAX_AT_PATTERN%>;
            for (var vIdxx = 0; vIdxx <  xlngRecordCnt; vIdxx++) {
                apInsertParameter.addFormDefById("idSelectBunrui_" + vIdxx);
                apInsertParameter.addFormDefById("idSelectMenuGroup_" + vIdxx);
                apInsertParameter.addFormDefById("idSelectMenuBumon_" + vIdxx);
                apInsertParameter.addFormDefById("idTextMenuCode_" + vIdxx);
                apInsertParameter.addFormDefById("idLabelMenuName_" + vIdxx);
                apInsertParameter.addFormDefById("idBtnMenu_" + vIdxx);
                apInsertParameter.addFormDefById("idTextDirect_" + vIdxx);
                apInsertParameter.addFormDefById("idTextUnit_" + vIdxx);
                apInsertParameter.addFormDefById("idTextOrderby_" + vIdxx);
                apInsertParameter.addFormDefById("idDisplayFrom_" + vIdxx + "_Y");
                apInsertParameter.addFormDefById("idDisplayFrom_" + vIdxx + "_M");
                apInsertParameter.addFormDefById("idDisplayFrom_" + vIdxx + "_D");
                apInsertParameter.addFormDefById("hidDisplayDateFrom_" + vIdxx);
                apInsertParameter.addFormDefById("idDisplayTo_" + vIdxx + "_Y");
                apInsertParameter.addFormDefById("idDisplayTo_" + vIdxx + "_M");
                apInsertParameter.addFormDefById("idDisplayTo_" + vIdxx + "_D");
            }
            asConsoleLog("更新用ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_RegistLayer("<% Response.Write MSG_INF007 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_RegistLayer("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage_RegistLayer("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }

    <%'曜日設定%>
    <%'afSetYoubiAll();%>

    <%'削除ボタンの表示設定（更新で、DBからの取得が０件でない場合のみ表示）%>
    if ($("#hidRegistMode").val() == <% = P_CON_REGIST_MODE_UPD%> && ($("#hidDisplayDeleteButton").val() != 0)) {
        $("#idDelete_Insert").css("display", "block");
    } else {
        $("#idDelete_Insert").css("display", "none");
    }

    <%'更新ボタンの表示設定%>
    $("#idInsert_Insert").css("display", "block");
    if ($("#hidRegistMode").val() == <% = P_CON_REGIST_MODE_NEW%> || $("#hidRegistMode").val() == <% = P_CON_REGIST_MODE_CPY%>) {
        if ($("#hidRegistPossibleCount").val() == 0) {
            $("#idInsert_Insert").css("display", "none");
        }
    }

    <%'ただし、エラーの場合はボタン消す'%>
    if (status != "success" || ($("#hidInsertLayerResult").val() - 0) != <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>){
        $("#idInsert_Insert").css("display", "none");
        $("#idDelete_Insert").css("display", "none");
    }
    
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asInitialize_Insert(false);
    asShowLayer("divInsertLayer");
    asToggleDivDescription(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupCopyLayer
'*  機能概要    : 更新レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
var apResultInsertLayer;
function asOpenPopupCopyLayer(vGyotai, vGyotaiName, vTenpo, vTenpoName, vChangePattern) {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("img[name=imgCmdUpdate]").hide();
    <%' レイヤ表示モード設定 %>
    $("#hidRegistMode").val(<% = P_CON_REGIST_MODE_CPY%>);
    <%' 選択情報設定 %>
    $("#hidSelectedGyotai").val(vGyotai);
    $("#hidSelectedGyotaiName").val(vGyotaiName);
    $("#hidSelectedTenpo").val(vTenpo);
    $("#hidSelectedTenpoName").val(vTenpoName);
    $("#hidFromChangePatternAtCopyAndUpdate").val(vChangePattern);
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' メッセージクリア '%>
    $("#spanMessage_Insert").html("");
    $("#idMessageBlock_Insert").hide();
    
    <%'パラメータ取得 '%>
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apDescriptionParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOpenPopupCopyLayer")
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divDescriptionCreateData").load
      ( "../tmfj90/descriptionAjax_registLayer.asp"
      , xDataMap
      , function(text, status) {asOpenPopupInsertLayer_CallBack(text, status);}
      );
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
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asInitialize_Insert(vResetFlg) {
    <%'フォームコンポーネントの初期化(form.reset()は使えないので手動)'%>
    <%'クッキー値の適用...今回対象無し'%>
    <%'表示制御'%>
    <%'全データ登録済みの場合は、検索結果レイヤを表示しない'%>
//    if (($("#hidInsertLayerResult").val() - 0) != <% cwStr(P_CON_RESULT_CODE_NO_ALL_REGISTERED)%>) {
        $("#divMain_Insert").show();
//    }
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_Insert
'*  機能概要    : 入力検索条件を検証する(新規登録レイヤ)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateInput_Insert() {

    <%'使用開始日：日付妥当性チェック（全スペースは許す）%>
    var $xFromY = $("#dateUpdateDateFrom_Y");
    var $xFromM = $("#dateUpdateDateFrom_M");
    var $xFromD = $("#dateUpdateDateFrom_D");
    if ($xFromY.val() != "" || $xFromM.val() != "" || $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
    }
    
    var xObjBunruilabel
    var xObjBunrui
    var xObjGroup
    var xObjBumon
    var xObjMenuCD
    var xObjMenuName
    var xObjDirect
    var xObjUnit
    var xObjOrderby
    var xObjDispDayFromY
    var xObjDispDayFromM
    var xObjDispDayFromD
    var xObjDispDayToY
    var xObjDispDayToM
    var xObjDispDayToD
    
    <%'初期チェック（全「表示項目」なしチェック）%>
    var xHyojiKoumokuUmu = 0;
    for (var vIdx = 0; vIdx <  <% =P_CON_MAX_AT_PATTERN %>; vIdx++) {

        xObjBunruiLabel  = $("#idLabelBunrui_" + vIdx);
        xObjBunrui       = $("#idSelectBunrui_" + vIdx);
        xObjGroup        = $("#idSelectMenuGroup_" + vIdx);
        xObjBumon        = $("#idSelectMenuBumon_" + vIdx);
        xObjMenuCD       = $("#idTextMenuCode_" + vIdx);
        xObjDirect       = $("#idTextDirect_" + vIdx);
        
        <%'分類SELECTBOX時の判定%>
        if (xObjBunrui.val() == <% = aparrSelectBunruiID(1)%> && xObjGroup.val() != "") {
            xHyojiKoumokuUmu = xHyojiKoumokuUmu + 1;
        }
        else if (xObjBunrui.val() == <% = aparrSelectBunruiID(2)%> && xObjBumon.val() != ""){
            xHyojiKoumokuUmu = xHyojiKoumokuUmu + 1;
        }
        else if (xObjBunrui.val() == <% = aparrSelectBunruiID(3)%> && xObjMenuCD.val() != ""){
            xHyojiKoumokuUmu = xHyojiKoumokuUmu + 1;
        }
        else if (xObjBunrui.val() == <% = aparrSelectBunruiID(4)%> && xObjDirect.val() != ""){
            xHyojiKoumokuUmu = xHyojiKoumokuUmu + 1;
        }
        
        <%'分類LABEL時の判定%>
        if (xObjBunruiLabel.css('display') == 'block' && xObjDirect.val() != ""){
            xHyojiKoumokuUmu = xHyojiKoumokuUmu + 1;
        }
    }
    if (xHyojiKoumokuUmu == 0){
        alert(MSG_ERR007.replace("{0}","更新"));
        return false;
    }

    <%'その他チェック項目%>
    for (var vIdxi = 0; vIdxi <  <% =P_CON_MAX_AT_PATTERN %>; vIdxi++) {
        xObjBunrui       = $("#idSelectBunrui_" + vIdxi);
        xObjMenuCD       = $("#idTextMenuCode_" + vIdxi);
        xObjMenuName     = $("#idLabelMenuName_" + vIdxi);
        xObjDirect       = $("#idTextDirect_" + vIdxi);
        xObjUnit         = $("#idTextUnit_" + vIdxi);
        xObjOrderby      = $("#idTextOrderby_" + vIdxi);
        xObjDispDayFromY = $("#idDisplayFrom_" + vIdxi + "_Y");
        xObjDispDayFromM = $("#idDisplayFrom_" + vIdxi + "_M");
        xObjDispDayFromD = $("#idDisplayFrom_" + vIdxi + "_D");
        xObjDispDayToY   = $("#idDisplayTo_" + vIdxi + "_Y");
        xObjDispDayToM   = $("#idDisplayTo_" + vIdxi + "_M");
        xObjDispDayToD   = $("#idDisplayTo_" + vIdxi + "_D");
        
        <%'メニューコード%>
        if (xObjBunrui.val() == <% = aparrSelectBunruiID(3)%>) {
            <%'サイズチェック（14byte）%>
            if (!csFuncChkLength(xObjMenuCD.get()[0], 14)) {
                return false;
            }
            <%'メニューコード全角チェック'%>
            if (!csFuncChkZenkaku(xObjMenuCD.get()[0])){
                return false;
            }
            <%'メニュー名取得不可%>
            if (xObjMenuCD.val() != "" && xObjMenuName.text() == "") {
                alert("存在しないメニューコードです。");
                xObjMenuCD.focus();
                return false;
            }
        }
        
        <%'直接入力（50byte）%>
        <%'分類のLABEL表示時もやる'%>
        if ((xObjBunrui.val() == <% = aparrSelectBunruiID(4)%>) || (xObjBunruiLabel.css('display') == 'block')) {
            if (!csFuncChkLength(xObjDirect.get()[0], 50)) {
                return false;
            }
            <%'直接入力の重複チェック'%>
            for (var vIdxj = vIdxi + 1 ; vIdxj < <% =P_CON_MAX_AT_PATTERN %>; vIdxj++) {
                var xObjBunruiLabelSub = $("#idLabelBunrui_" + vIdxj);
                var xObjBunruiSub      = $("#idSelectBunrui_" + vIdxj);
                var xObjDirectSub      = $("#idTextDirect_" + vIdxj);
                var xObjUnitSub        = $("#idTextUnit_" + vIdxj);
                <%'直接入力か否か'%>
                if ((xObjBunruiSub.val() == <% = aparrSelectBunruiID(4)%>) || (xObjBunruiLabelSub.css('display') == 'block')) {
                    <%'直接入力の場合、重複チェック（空白はもちろんエラーとしない）'%>
                    if (xObjDirect.val() == xObjDirectSub.val() && 
                        xObjUnit.val() == xObjUnitSub.val() &&
                        xObjDirect.val() != "" ) {
                        alert("入力項目の場合、表示項目と単位は重複して設定できません。");
                        xObjDirectSub.focus();
                        return false;
                    }
                
                }
            }
        }
        
        
        

        <%'単位（8byte）%>
        if (!csFuncChkLength(xObjUnit.get()[0], 8)) {
            return false;
        }

        <%'表示順（数値チェック、1～10チェック）%>
        if (!csFuncIsCode(xObjOrderby.get()[0], 1)) {
            return false;
        }

        var $xIntInputOrder;
        $xIntInputOrder = xObjOrderby.val();
        if (($xIntInputOrder >= 1 && $xIntInputOrder <= <%= P_CON_MAX_AT_PATTERN %> ) || ($xIntInputOrder == "")) {
        }else{
            alert("表示順は、1～" + <%= P_CON_MAX_AT_PATTERN %> + "を入力してください");
            xObjOrderby.focus();
            return false;
        }

        <%'表示期間FROM（妥当性チェック）%>
        if (xObjDispDayFromY.val() != "" || xObjDispDayFromM.val() != "" || xObjDispDayFromD.val() != "") {
            if (!cfValidateIsDate_jQueryObj(xObjDispDayFromY, xObjDispDayFromM, xObjDispDayFromD)) {
                return false;
            }
        }
        <%'表示期間TO（妥当性チェック）%>
        if (xObjDispDayToY.val() != "" || xObjDispDayToM.val() != "" || xObjDispDayToD.val() != "") {
            if (!cfValidateIsDate_jQueryObj(xObjDispDayToY, xObjDispDayToM, xObjDispDayToD)) {
                $("#divMeisaiScroll").scrollLeft(300, 0);
                return false;
            }
        }

        <%'表示期間FROM-TO（大小チェック）%>
        if (xObjDispDayFromY.val() != "" && xObjDispDayFromM.val() != "" && xObjDispDayFromD.val() != "") {
            if (xObjDispDayToY.val() != "" && xObjDispDayToM.val() != "" && xObjDispDayToD.val() != "") {
                if (!cfValidateDateCompare_jQueryObj(xObjDispDayFromY,xObjDispDayFromM,xObjDispDayFromD,xObjDispDayToY,xObjDispDayToM,xObjDispDayToD)) {
                    return false;
                }
            }
        }
    }
    
    <%'未入力相関チェック%>
    var xErrorHappen = 0;
    for (var vIdx = 0; vIdx <  <% =P_CON_MAX_AT_PATTERN %>; vIdx++) {

        xObjBunruiLabel  = $("#idLabelBunrui_" + vIdx);
        xObjBunrui       = $("#idSelectBunrui_" + vIdx);
        xObjGroup        = $("#idSelectMenuGroup_" + vIdx);
        xObjBumon        = $("#idSelectMenuBumon_" + vIdx);
        xObjMenuCD       = $("#idTextMenuCode_" + vIdx);
        xObjDirect       = $("#idTextDirect_" + vIdx);
        xObjUnit         = $("#idTextUnit_" + vIdx);
        xObjOrderby      = $("#idTextOrderby_" + vIdx);
        xObjDispDayFromY = $("#idDisplayFrom_" + vIdx + "_Y");
        xObjDispDayToY   = $("#idDisplayTo_" + vIdx + "_Y");
        
        <%'分類、単位、表示順、日付FROM、日付TOいずれかに入力がある場合はチェック.%>
        if (xObjBunrui.val() != <% = aparrSelectBunruiID(0)%> || xObjUnit.val() != "" || xObjOrderby.val() != "" || xObjDispDayFromY.val() != "" || xObjDispDayToY.val() != ""){
        
            <%'分類のSELECTBOX選択時に、表示項目が入力されているか確認'%>
            if (xObjBunrui.val() == <% = aparrSelectBunruiID(1)%>) {
                if (xObjGroup.val() == "0"){
                    xErrorHappen = 1;
                    xObjGroup.focus();
                    break;
                }
            }
            else if (xObjBunrui.val() == <% = aparrSelectBunruiID(2)%>) {
                if (xObjBumon.val() == "0"){
                    xErrorHappen = 1;
                    xObjBumon.focus();
                    break;
                }
            }
            else if (xObjBunrui.val() == <% = aparrSelectBunruiID(3)%>) {
                if (xObjMenuCD.val() == ""){
                    xErrorHappen = 1;
                    xObjMenuCD.focus();
                    break;
                }
            }
            else if (xObjBunrui.val() == <% = aparrSelectBunruiID(4)%>) {
                if (xObjDirect.val() == ""){
                    xErrorHappen = 1;
                    xObjDirect.focus();
                    break;
                }
            }
            if (xObjBunrui.val() == <% = aparrSelectBunruiID(0)%>) {
                if (xObjBunruiLabel.css('display') == 'none') {
                    <%'分類がそもそも未選択の場合も確認'%>
                    xErrorHappen = 1;
                    xObjBunrui.focus();
                    break;
                }
            }
            
            <%'分類のLABEL表示時に、表示項目が入力されているか確認'%>
            if (xObjBunruiLabel.css('display') == 'block') {
                if (xObjDirect.val() == ""){
                    xErrorHappen = 1;
                    xObjDirect.focus();
                    break;
                }
            }
        }
    }

    var xConfirmMessage;
    if (xErrorHappen == 1) {
        xConfirmMessage = "<% = P_CON_CONFIRM_MESSAGE_UPDWITHDEL%>";
    }else{
        xConfirmMessage = MSG_COMF003;
    }

    if (!confirm(xConfirmMessage)) {
        return false;
    }
    
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asInsert_Insert
'*  機能概要    : 登録処理（登録レイヤ）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asInsert_Insert() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%'hidden値設定%>
    
    if ( $("#intSetupUnitSelect_1").checked == "true"){
        $("#hidSetteiTaniSelect").val(1);
    } else if ( $("#intSetupUnitSelect_2").checked == "true") {
        $("#hidSetteiTaniSelect").val(2);
    } else {
        $("#hidSetteiTaniSelect").val(3);
    }
    <%' パラメータ取得 '%>
    asConsoleLog("パラメータ取得");
    apInsertParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apInsertParameter.getDataMap();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asInsert_Insert");
    asConsoleLog("Ajax実行");
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj90/descriptionAjax_insert.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asInsert_Meisai");
            asReDisplay_MeisaiSearch();
            try {
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%'レイヤ内Divをクリア'%>
                    $("#divMain_Insert").hide();
                    cfConfirmClosePopup = function() {
                        return true;
                    };
                }
                asShowMessage_Insert(xResult.strResultMessage);
            } catch (e) {
                asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai_Insert").html(text);
                <%End If%>
                asConsoleLog(e, "asInsert_Insert");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            $(window).scrollTop($("#divInsertLayer")[0].offsetTop - 30);
            $(window).scrollLeft($("#divInsertLayer")[0].offsetLeft - 30);
            csSessionCheck_Ajax(xhr.responseText);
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
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asChangeBunrui_Happen
'*  機能概要    : 分類選択時処理
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
function asChangeBunrui_Happen(vIdx) {
    var xSelectBunrui = document.getElementById("idSelectBunrui_" + vIdx).selectedIndex;
    
    var xobjSelectGroup = document.getElementById("idSelectMenuGroup_" + vIdx);
    var xobjSelectBumon = document.getElementById("idSelectMenuBumon_" + vIdx);
    var xobjDivMenu     = document.getElementById("idMenuCodeAndMenuName_" + vIdx);
    var xobjTextDirect  = document.getElementById("idTextDirect_" + vIdx);
    switch (xSelectBunrui) {
    case <% = aparrSelectBunruiID(1) %> :
        xobjSelectGroup.style.display = "block";
        xobjSelectBumon.style.display = "none" ;
        xobjDivMenu.style.display     = "none" ;
        xobjTextDirect.style.display  = "none" ;
        break;
    case <% = aparrSelectBunruiID(2) %> :
        xobjSelectGroup.style.display = "none" ;
        xobjSelectBumon.style.display = "block" ;
        xobjDivMenu.style.display     = "none" ;
        xobjTextDirect.style.display  = "none" ;
        break;
    case <% = aparrSelectBunruiID(3) %> :
        xobjSelectGroup.style.display = "none" ;
        xobjSelectBumon.style.display = "none" ;
        xobjDivMenu.style.display     = "flex" ;
        xobjTextDirect.style.display  = "none" ;
        break;
    case <% = aparrSelectBunruiID(4) %> :
        xobjSelectGroup.style.display = "none" ;
        xobjSelectBumon.style.display = "none" ;
        xobjDivMenu.style.display     = "none" ;
        xobjTextDirect.style.display  = "block" ;
        break;
    default:
        xobjSelectGroup.style.display = "none" ;
        xobjSelectBumon.style.display = "none" ;
        xobjDivMenu.style.display     = "none" ;
        xobjTextDirect.style.display  = "none" ;
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : afSetYoubiAll
'*  機能概要    : 表示期間（From、TO）の双方の全曜日を設定する（描画時）
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afSetYoubiAll()
{
    for (var vIdx = 0; vIdx < <% = P_CON_MAX_AT_PATTERN %>; vIdx++) {
        afSetYoubiFrom(vIdx);
        afSetYoubiTo(vIdx);
    }
    afSetYoubiUse();
}

<%'
'************************************************************************
'*  JS関数名    : afSetYoubiUse
'*  機能概要    : 使用開始日の曜日を設定する
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afSetYoubiUse()
{
    apUpdateDateFrom.setWeekName();
}


<%'
'************************************************************************
'*  JS関数名    : afSetYoubiFrom
'*  機能概要    : 表示期間（From）の曜日設定（SELECT選択時）
'*  引数        : vIdx ：要素番号
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afSetYoubiFrom(vIdx)
{
    $("#hidSelectedDisplayDataFrom").val(vIdx);
    afGetYoubiFrom();
}

<%'
'************************************************************************
'*  JS関数名    : afGetYoubiFrom
'*  機能概要    : 表示期間（From）の曜日設定
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afGetYoubiFrom()
{

    var xIdx = $("#hidSelectedDisplayDataFrom").val() -0;
    
    <%'変更有無確認'%>
    var xstrDateFrom = $('#idDisplayFrom_' + xIdx + '_Y').val() + "/" + $('#idDisplayFrom_' + xIdx + '_M').val() + "/" + $('#idDisplayFrom_' + xIdx + '_D').val();
    if (xstrDateFrom != $("#hidDispdayFrom").val()) {
        asChangedYet();
    }

    <% csGetDayname "$('#idDisplayFrom_' + xIdx + '_Y')[0]", "$('#idDisplayFrom_' + xIdx + '_M')[0]", "$('#idDisplayFrom_' + xIdx + '_D')[0]", "$('#idDisplayFrom_' + xIdx + '_W')[0]" %> ;
    
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asDisplayDateFromClick
'*  機能概要    : 表示期間（FROM）のカレンダークリックイベント
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asDisplayDateFromClick(vIdx)
{
    $("#hidDispdayFrom").val($("#idDisplayFrom_" + vIdx+ "_Y").val() + "/" + $("#idDisplayFrom_" + vIdx+ "_M").val() + "/" + $("#idDisplayFrom_" + vIdx+ "_D").val());

    $("#hidSelectedDisplayDataFrom").val(vIdx);
    
    var jTop  = $("#idDisplayFrom_" + vIdx+ "_Y").position().top - 40 + $("#divInsertLayer").position().top;
    var jLeft = $("#idDisplayFrom_" + vIdx+ "_Y").position().left- 30 + $("#divInsertLayer").position().left;
    csSetCalender('idDisplayFrom_' + vIdx + '_Y','idDisplayFrom_' + vIdx + '_M' ,'idDisplayFrom_' + vIdx + '_D', '表示開始日','',afGetYoubiFrom,'','',jTop,jLeft);

}

<%'
'************************************************************************
'*  JS関数名    : afSetYoubiTo
'*  機能概要    : 表示期間（To）の曜日設定（SELECT選択時）
'*  引数        : vIdx ：要素番号
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afSetYoubiTo(vIdx)
{
    $("#hidSelectedDisplayDataTo").val(vIdx);
    afGetYoubiTo();
}

<%'
'************************************************************************
'*  JS関数名    : afGetYoubiTo
'*  機能概要    : 表示期間（To）の曜日設定
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afGetYoubiTo()
{
    var xIdx = $("#hidSelectedDisplayDataTo").val() -0;
    
    <%'変更有無確認'%>
    var xstrDateTo = $('#idDisplayTo_' + xIdx + '_Y').val() + "/" + $('#idDisplayTo_' + xIdx + '_M').val() + "/" + $('#idDisplayTo_' + xIdx + '_D').val();
    if (xstrDateTo != $("#hidDispdayTo").val()) {
        asChangedYet();
    }

    <% csGetDayname "$('#idDisplayTo_' + xIdx + '_Y')[0]", "$('#idDisplayTo_' + xIdx + '_M')[0]", "$('#idDisplayTo_' + xIdx + '_D')[0]", "$('#idDisplayTo_' + xIdx + '_W')[0]" %> ;

    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asDisplayDateToClick
'*  機能概要    : 表示期間（To）のカレンダークリックイベント
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asDisplayDateToClick(vIdx)
{
    $("#hidSelectedDisplayDataTo").val(vIdx);
    var jTop  = $("#idDisplayTo_" + vIdx+ "_Y").position().top - 40 + $("#divInsertLayer").position().top;
    var jLeft = $("#idDisplayTo_" + vIdx+ "_Y").position().left- 70 + $("#divInsertLayer").position().left;
    csSetCalender('idDisplayTo_' + vIdx + '_Y','idDisplayTo_' + vIdx + '_M', 'idDisplayTo_' + vIdx + '_D', '表示終了日','',afGetYoubiTo,'','',jTop,jLeft);
}

<%'
'************************************************************************
'*  JS関数名    : asSetSelectorEnable
'*  機能概要    : 明細登録画面での設定単位変更イベント
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asSetSelectorEnable()
{
    asTaniChange();
    

}


<%'
'************************************************************************
'*  JS関数名    : afPopupMenuNameSearchByMenuCode
'*  機能概要    : メニュー名検索レイヤ表示
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afPopupMenuNameSearchByMenuCode(vIdx){

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    
    <%'初期化（Cookieからのロードもやってくれてる）'%>
    asMenuSearch_Clear();

    <%'当該行のメニューテキストボックス、ラベルを取得 %>
    var objTextMenuCode  = document.getElementById("idTextMenuCode_" + vIdx);
    var objLabelMenuName = document.getElementById("idLabelMenuName_" + vIdx);
    
    <%'データマップ取得%>
    $("#hidSearchMenuCode").val(objTextMenuCode.value);
    $("#hidSearchMenuMode").val(<% = P_CON_SEARCH_MENU_MODE_BUTTON %>);
    $("#hidSelectedIndex").val(vIdx);
    
    cfOpenPopup("divMenuSearch_Search", 0 , 0);
    $("#divInsertLayer").hide();
    $("#divMenuSearch_Search").show();
    $("#divMenuSearch_Result").hide();
    $("#divMenuSearch_Result").html();

    asShowLayer("divMenuSearchLayer");
    asToggleDivDescription(false);
    afAjaxWaitHide();

}


<%'
'************************************************************************
'*  JS関数名    : asMenuSearch_Search
'*  機能概要    : メニュー検索
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateMenuSearch()
{
    <%'使用不可文字の削除（'、"）%>
    cfValidateSQL_ById("idMenuSearch_MenuCodeFrom");
    cfValidateSQL_ById("idMenuSearch_MenuCodeTo");
    cfValidateSQL_ById("idMenuSearch_MenuCodeMulti");
    cfValidateSQL_ById("idMenuSearch_MenuName");
    
    var xrdoMode_single  = $("#idMenuSearch_SearchMode_0");
    var xrdoMode_multi   = $("#idMenuSearch_SearchMode_1");
    var xrdoMode_byleft  = $("#idMenuSearch_SearchMode_2");
    var xrdoMode_byrange = $("#idMenuSearch_SearchMode_3");
    
    var xtxtFrom  = $("#idMenuSearch_MenuCodeFrom");
    var xtxtTo    = $("#idMenuSearch_MenuCodeTo");
    var xtxtMulti = $("#idMenuSearch_MenuCodeMulti");
    var xtxtName  = $("#idMenuSearch_MenuName");
    
    if (!csFuncChkLength(xtxtName.get()[0], 50)) {
        return false;
    }

    <%'全角入力チェック %>
    if (xrdoMode_multi.checked() != true){
        if (!csFuncChkZenkaku(xtxtFrom.get()[0])) {
            return false;
        }
    }
    if (xrdoMode_multi.checked() == true){
        if (!csFuncChkZenkaku(xtxtMulti.get()[0])) {
            return false;
        }
    }
    if (xrdoMode_byrange.checked() == true){
        if (!csFuncChkZenkaku(xtxtTo.get()[0])) {
            return false;
        }
    }

    <%'範囲チェック'%>
    if (xrdoMode_byrange.checked() == true){
        if (xtxtFrom.val() > xtxtTo.val()){
            alert(cfReplaceMessage(MSG_ERR002_1, "ﾒﾆｭｰｺｰﾄﾞ"));
            xtxtFrom.focus();
            return false;
        }
    }

    var xFromY = $("#idMenuSearch_TargetDay_Y");
    var xFromM = $("#idMenuSearch_TargetDay_M");
    var xFromD = $("#idMenuSearch_TargetDay_D");
    if (xFromY.val() != "" || xFromM.val() != "" || xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj(xFromY, xFromM, xFromD)) {
            return false;
        }
    }
    
    return true ;
}

<%'
'************************************************************************
'*  JS関数名    : asMenuSearch_Search
'*  機能概要    : メニュー検索
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asMenuSearch_Search(vIdx)
{
    <%'入力チェック'%>
    if (!afValidateMenuSearch()){
        return false ;
    }
    
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    
    <%' 検索条件hidden値の設定 %>
    $("#hidMenuSearchCondition_CodeFrom").val(    $("#idMenuSearch_MenuCodeFrom").val()) ;
    $("#hidMenuSearchCondition_CodeTo").val(      $("#idMenuSearch_MenuCodeTo").val());
    $("#hidMenuSearchCondition_CodeMulti").val(   $("#idMenuSearch_MenuCodeMulti").val());
    $("#hidMenuSearchCondition_SearchMode_0").val($("#idMenuSearch_SearchMode_0").prop("checked"));
    $("#hidMenuSearchCondition_SearchMode_1").val($("#idMenuSearch_SearchMode_1").prop("checked"));
    $("#hidMenuSearchCondition_SearchMode_2").val($("#idMenuSearch_SearchMode_2").prop("checked"));
    $("#hidMenuSearchCondition_SearchMode_3").val($("#idMenuSearch_SearchMode_3").prop("checked"));
    $("#hidMenuSearchCondition_Name").val(        $("#idMenuSearch_MenuName").val());

    <%'クッキー値保存 '%>
    apDescriptionParameter.addCookieDef("idMenuSearch_SelDisplayCount");
    apDescriptionParameter.addCookieDef("nameMenuSearch_SearchMode");
    apDescriptionParameter.saveCookie();

    <%'データマップ取得%>
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    $("#hidMenuSearchSearchCurrentPage").val(1);
    var xDataMap = apDescriptionParameter.getDataMap();
    asDebugShowMap(xDataMap, "afPopupMenuNameSearchByMenuCode");
   
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divMenuSearch_Result").load
      ( "../tmfj90/descriptionAjax_runMenuSearch.asp"
      , xDataMap
      , function(text, status) {asMenuSearch_Search_CallBack(text, status);}
      );
}

function asMenuSearch_Search_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidMenuSearchSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            cfOpenPopup("divMenuSearch_Result", 0 , 0);
            $("#divInsertLayer").hide();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("更新用ParameterObjの初期化");
            apInsertParameter.initialize();
            
            apInsertParameter.addFormDefById("idMenuSearch_MenuCodeFrom");
            apInsertParameter.addFormDefById("idMenuSearch_MenuCodeMulti");
            apInsertParameter.addFormDefById("idMenuSearch_MenuCodeTo");
            apInsertParameter.addFormDefById("idMenuSearch_SearchMode_0");
            apInsertParameter.addFormDefById("idMenuSearch_SearchMode_1");
            apInsertParameter.addFormDefById("idMenuSearch_SearchMode_2");
            apInsertParameter.addFormDefById("idMenuSearch_SearchMode_3");
            apInsertParameter.addFormDefById("idMenuSearch_MenuName");
            apInsertParameter.addFormDefById("idMenuSearch_TargetDay_Y");
            apInsertParameter.addFormDefById("idMenuSearch_TargetDay_M");
            apInsertParameter.addFormDefById("idMenuSearch_TargetDay_D");
            apInsertParameter.addFormDefById("idMenuSearch_TargetDay_W");

            asConsoleLog("更新用ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_MenuNoData("<% Response.Write MSG_INF007 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Menu("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage_Menu("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#idMessageBlock_Search").html(text);
        $("#idMessageBlock_Search").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asInitialize_Insert(false);
    asShowLayer("divMenuSearchLayer");
    asToggleDivDescription(false);
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MenuSearch
'*  機能概要    : メニュー再検索
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asReDisplay_MenuSearch(vObj) {

    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        <%'カレントページの設定%>
        switch (vObj.id) {
        case "imgPagePrev2_MenuSearch":   <%'先頭ページに戻る'%>
            $("#hidMenuSearchSearchCurrentPage").val(1);
            break;
        case "imgPagePrev_MenuSearch":    <%'前ページに戻る'%>
            $("#hidMenuSearchSearchCurrentPage").val($("#hidMenuSearchSearchCurrentPage").val() - 1);
            break;
        case "intCurrentPage_MenuSearch":              <%'指定ページへ移動'%>
            $("#hidMenuSearchSearchCurrentPage").val($("#intCurrentPage_MenuSearch").val());
            break;
        case "imgPageNext_MenuSearch":    <%'次ページに進む'%>
            $("#hidMenuSearchSearchCurrentPage").val($("#hidMenuSearchSearchCurrentPage").val() - 0 + 1);
            break;
        case "imgPageNext2_MenuSearch":   <%'最終ページに進む'%>
            $("#hidMenuSearchSearchCurrentPage").val($("#hidMenuSearchSearchMaxPage").val());
            break;
        case "idMenuSearch_SelDisplayCount":       <%'表示件数変更'%>
            $("#hidMenuSearchSearchCurrentPage").val(1);
            break;
        }
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%'データマップ取得%>
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apDescriptionParameter.getDataMap();
    xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
    asDebugShowMap(xDataMap, "afPopupMenuNameSearchByMenuCode");
   
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divMenuSearch_Result").load
      ( "../tmfj90/descriptionAjax_runMenuSearch.asp"
      , xDataMap
      , function(text, status) {asMenuSearch_Search_CallBack(text, status);}
      );
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Menu
'*  機能概要    : 指定メッセージを表示する（メニュー検索レイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asShowMessage_Menu(vMessage) {
    $("#spanMessage_Search").html(vMessage);
    $("#idMessageBlock_Search").show();
    $("#divMenuSearch_Result").hide();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_MenuNoData
'*  機能概要    : 指定メッセージを表示する（メニュー検索レイヤNOTFOUND用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asShowMessage_MenuNoData(vMessage) {
    $("#spanMessage_Menu").html(vMessage);
    $("#spanMessage_Menu").show();
    $("#idMessageBlock_Menu").show();
    $("#divMenuSearch_Result").hide();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asMenuSearch_Clear
'*  機能概要    : メニュー検索での検索条件クリア
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asMenuSearch_Clear()
{
    $("#idMenuSearch_MenuCodeFrom").val("");
    $("#idMenuSearch_MenuCodeTo").val("");
    $("#idMenuSearch_MenuCodeMulti").val("");
    $("#idMenuSearch_MenuName").val("");
    
    <%'日付初期化（当日）のための情報取得（月、日はゼロ埋め） %>
    var xNowDate = new Date();
    var xstrYYYY = xNowDate.getFullYear() + '';
    var xstrMM   = (xNowDate.getMonth() + 1) + '';
    var xstrDD   = (xNowDate.getDate()) + '';
    xstrMM = ('00' + xstrMM).slice(-2);
    xstrDD = ('00' + xstrDD).slice(-2);
    
    <%'日付初期化 %>
    $("#idMenuSearch_TargetDay_Y").val(xstrYYYY);
    $("#idMenuSearch_TargetDay_M").val(xstrMM);
    $("#idMenuSearch_TargetDay_D").val(xstrDD);
    afGetMenuSearchYoubi();
    
    <%'Cookieロード'%>
    asLoadCookieAtMenuSearch();
    
    <%'エラーメッセージクリア'%>
    $("#spanMessage_Menu").html();
    $("#spanMessage_Menu").hide();
    $("#idMessageBlock_Menu").hide();
    
}


<%'
'************************************************************************
'*  JS関数名    : asLoadCookieAtMenuSearch
'*  機能概要    : メニュー検索でのCookie値ロード処理
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asLoadCookieAtMenuSearch()
{

    <%'表示件数'%>
    var xSelCount = csLoadCookie("idMenuSearch_SelDisplayCount", 10);
    $("#idMenuSearch_SelDisplayCount").val(xSelCount);

    <%
    'ラジオボタンとTEXTBOX
    'ラジオボタン自体はCookieからの復帰
    'TEXTBOXのdisabled、displayはそれぞれラジオボタンの設定から判断
    %>
    $("#idMenuSearch_SearchMode_0").prop("checked",true);
    $("#idMenuSearch_SearchMode_1").prop("checked",false);
    $("#idMenuSearch_SearchMode_2").prop("checked",false);
    $("#idMenuSearch_SearchMode_3").prop("checked",false);

    var xSelRadio = csLoadCookie("nameMenuSearch_SearchMode", 0);
    $("#idMenuSearch_SearchMode_" + xSelRadio).prop("checked",true);

    $("#idMenuSearch_MenuCodeFrom").prop("disabled", true);
    $("#idMenuSearch_MenuCodeTo").prop("disabled", true);
    $("#idMenuSearch_MenuCodeMulti").prop("disabled", true);

    $("#idMenuSearch_MenuCodeFrom").css('display','none');
    $("#idMenuSearch_MenuCodeTo").css('display', 'none');
    $("#idMenuSearch_MenuCodeMulti").css('display', 'none');
    
    switch (xSelRadio - 0) {
    case <% =(P_CON_SEARCH_MODE_FROM) %>:
        $("#idMenuSearch_MenuCodeFrom").prop("disabled", false);
        $("#idMenuSearch_MenuCodeFrom").css('display','inline');
        $("#idMenuSearch_MenuCodeTo").css('display', 'inline');
        break;
    case <% =(P_CON_SEARCH_MODE_MULTI) %>:
        $("#idMenuSearch_MenuCodeMulti").prop("disabled", false);
        $("#idMenuSearch_MenuCodeMulti").css('display','inline');
        $("#idMenuSearch_MenuCodeTo").css('display', 'inline');
        break;
    case <% =(P_CON_SEARCH_MODE_MATCHLEFT) %>:
        $("#idMenuSearch_MenuCodeFrom").prop("disabled", false);
        $("#idMenuSearch_MenuCodeFrom").css('display','inline');
        $("#idMenuSearch_MenuCodeTo").css('display', 'inline');
        break;
    case <% =(P_CON_SEARCH_MODE_SCOPE) %>:
        $("#idMenuSearch_MenuCodeFrom").prop("disabled", false);
        $("#idMenuSearch_MenuCodeTo").prop("disabled", false);
        $("#idMenuSearch_MenuCodeFrom").css('display','inline');
        $("#idMenuSearch_MenuCodeTo").css('display', 'inline');
        break;
    default:
        <%'標準（取れなかった場合）は、FROM時と同じ'%>
        $("#idMenuSearch_MenuCodeFrom").prop("disabled", false);
        $("#idMenuSearch_MenuCodeFrom").css('display','inline');
        $("#idMenuSearch_MenuCodeTo").css('display', 'inline');
        break;
    
    }

}

<%'
'************************************************************************
'*  JS関数名    : asChangeMenucodeRadio
'*  機能概要    : メニューコードのSELECT（ラジオボタン）選択
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asChangeMenucodeRadio()
{
    var xobjFrom  = $("#idMenuSearch_MenuCodeFrom");
    var xobjTo    = $("#idMenuSearch_MenuCodeTo");
    var xobjMulti = $("#idMenuSearch_MenuCodeMulti");
    varxobjRadio_0  = $("#idMenuSearch_SearchMode_0");
    varxobjRadio_1  = $("#idMenuSearch_SearchMode_1");
    varxobjRadio_2  = $("#idMenuSearch_SearchMode_2");
    varxobjRadio_3  = $("#idMenuSearch_SearchMode_3");

    if (varxobjRadio_0.prop("checked") == true)
    {
        xobjFrom.show();
        xobjMulti.hide();
        xobjFrom.prop("disabled", false);
        xobjTo.prop("disabled", true);
    }
    else if (varxobjRadio_1.prop("checked") == true)
    {
        xobjFrom.hide();
        xobjMulti.show();
        xobjMulti.prop("disabled", false);
        xobjTo.prop("disabled", true);
    }
    else if (varxobjRadio_2.prop("checked") == true)
    {
        xobjFrom.show();
        xobjMulti.hide();
        xobjFrom.prop("disabled", false);
        xobjTo.prop("disabled", true);
    }
    else if (varxobjRadio_3.prop("checked") == true)
    {
        xobjFrom.show();
        xobjMulti.hide();
        xobjFrom.prop("disabled", false);
        xobjTo.prop("disabled", false);
    }
}


<%'
'************************************************************************
'*  JS関数名    : asSelectMenu
'*  機能概要    : メニュー選択
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asSelectMenu(vIdx)
{
    $("#idTextMenuCode_" + $("#hidSelectedIndex").val()).val($("#idMenuSearch_Result_LabelMenuCode_" + vIdx).text());
    $("#idLabelMenuName_" + $("#hidSelectedIndex").val()).text($("#idMenuSearch_Result_LabelMenuName_" + vIdx).text());
    asChangedYet();
    cfClosePopup();

}


<%'
'************************************************************************
'*  JS関数名    : asSetBeforeMenuCode
'*  機能概要    : onfocus時メニューコード設定
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asSetBeforeMenuCode(vObj)
{
    $("#hidMenuCodeBefore").val(vObj.value);
}

<%'
'************************************************************************
'*  JS関数名    : asSetMenuNameAll
'*  機能概要    : onblur時メニュー名取得処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asSetMenuNameAll(vObj)
{
    <%'メニューコード取得'%>
    $("#hidMenuCodeAfter").val(vObj.value);
    <%'メニューコードに変更なしなら、やらない'%>
    if ($("#hidMenuCodeBefore").val() == $("#hidMenuCodeAfter").val()) {
        $("#hidMenuCodeBefore").val("");
        $("#hidMenuCodeAfter").val("");
        return true;
    }
    
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    
    apInsertParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apInsertParameter.getDataMap();
    asDebugShowMap(xDataMap, "afKeyPress");

    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    <%'同期（async:false）で処理（更新ボタンの押下が早いと、メニュー名表示が間に合わないため）'%>
    $.ajax({
        async: false, 
        url: "../tmfj90/descriptionAjax_menuSearchDirect.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asInsert_Meisai");
            try {
                <%'取得結果メニュー名を設定%>
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%'キー値が変数でばらせないので、直接記載'%>
                    $("#idLabelMenuName_0").text(xResult.strResultMenuName0);
                    $("#idLabelMenuName_1").text(xResult.strResultMenuName1);
                    $("#idLabelMenuName_2").text(xResult.strResultMenuName2);
                    $("#idLabelMenuName_3").text(xResult.strResultMenuName3);
                    $("#idLabelMenuName_4").text(xResult.strResultMenuName4);
                    $("#idLabelMenuName_5").text(xResult.strResultMenuName5);
                    $("#idLabelMenuName_6").text(xResult.strResultMenuName6);
                    $("#idLabelMenuName_7").text(xResult.strResultMenuName7);
                    $("#idLabelMenuName_8").text(xResult.strResultMenuName8);
                    $("#idLabelMenuName_9").text(xResult.strResultMenuName9);
                    $("#idLabelMenuName_10").text(xResult.strResultMenuName10);
                    $("#idLabelMenuName_11").text(xResult.strResultMenuName11);
                    $("#idLabelMenuName_12").text(xResult.strResultMenuName12);
                    $("#idLabelMenuName_13").text(xResult.strResultMenuName13);
                    $("#idLabelMenuName_14").text(xResult.strResultMenuName14);
                    $("#idLabelMenuName_15").text(xResult.strResultMenuName15);
                    $("#idLabelMenuName_16").text(xResult.strResultMenuName16);
                    $("#idLabelMenuName_17").text(xResult.strResultMenuName17);
                    $("#idLabelMenuName_18").text(xResult.strResultMenuName18);
                    $("#idLabelMenuName_19").text(xResult.strResultMenuName19);

                    <%'レイヤ内Divをクリア'%>
                    $("#divMain_Insert").show();
                    cfConfirmClosePopup = function() {return true};
                }
                <%'asShowMessage_Insert(xResult.strResultMessage);%>
            } catch (e) {
                asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai_Insert").html(text);
                <%End If%>
                asConsoleLog(e, "asInsert_Insert");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {

            csSessionCheck_Ajax(xhr.responseText);
            <%' ajaxWait終了'%>
            afAjaxWaitHide();

        }
    });

}


<%'
'************************************************************************
'*  JS関数名    : asMenuDateClick
'*  機能概要    : メニュー検索のカレンダークリックイベント
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asMenuDateClick()
{
    var jTop  = $("#idMenuSearch_TargetDay_Y").position().top - 30 + $("#divMenuSearchLayer").position().top;
    var jLeft = $("#idMenuSearch_TargetDay_Y").position().left- 30 + $("#divMenuSearchLayer").position().left;
    csSetCalender('idMenuSearch_TargetDay_Y','idMenuSearch_TargetDay_M' ,'idMenuSearch_TargetDay_D', '対象日','',afGetMenuSearchYoubi,'','',jTop,jLeft);
}



<%'
'************************************************************************
'*  JS関数名    : afGetMenuSearchYoubi
'*  機能概要    : メニュー対象日の曜日設定
'*  引数        :  
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afGetMenuSearchYoubi()
{
    var xIdx = $("#idMenuSearch_TargetDay").val() -0;
    <% csGetDayname "$('#idMenuSearch_TargetDay_Y')[0]", "$('#idMenuSearch_TargetDay_M')[0]", "$('#idMenuSearch_TargetDay_D')[0]", "$('#idMenuSearch_TargetDay_W')[0]" %> ;
    return true;
}




<%'
'************************************************************************
'*  JS関数名    : asPopup_UniqueSearchLayerSecond
'*  機能概要    : 独自業態検索レイヤ（二重）の表示Call
'*  引数        : vSearchMode:0：業態、1：店舗 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asPopup_UniqueSearchLayerSecond(vSearchMode){

    <%'Cookie値ロードは、このレイヤではやらない'%>
    $("#idUniqueSearchSecond_selDispMaxCnt").val(10);

    <%'その他初期化'%>
    $("#idUniqueSearchSecond_txtCodeFrom").val("");
    $("#idUniqueSearchSecond_txtCodeTo").val("");
    $("#idUniqueSearcSecond_txtName").val("");
    $("#hidUniqueSerchTypeGyotaiTenpo").val(vSearchMode);
    if (vSearchMode == 0){
        $("#idTitle_PopupSecondGyotai").css("display", "inline");
        $("#idTitle_PopupSecondTenpo").css("display", "none");
        $("#idSubTitle_PopupSecond").text("業態検索");
    }else{
        $("#idTitle_PopupSecondGyotai").css("display", "none");
        $("#idTitle_PopupSecondTenpo").css("display", "inline");
        $("#idSubTitle_PopupSecond").text("店舗検索");
    }
    $("#divSub_UniqueSearchSecond_Result").hide();
    <%'ウィンドウ起動位置はもとになるレイヤの左上に合わせる'%>
    cfOpenPopupSecond("divUniqueSearchLayerSecond", $("#divInsertLayer")[0].offsetTop , $("#divInsertLayer")[0].offsetLeft);

}

<%'
'************************************************************************
'*  JS関数名    : asSearch_UniqueSearchLayerSecond
'*  機能概要    : 独自業態検索レイヤ（二重）での検索実施
'*  引数        : vSearchMode:0：業態、1：店舗 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asSearch_UniqueSearchLayerSecond(){

    <%'エラーチェック'%>
    if (!afValidateLayerSecond()) {

        return false ;
    }

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    
    <%' 検索条件保持%>
    $("#hidUniqueSerchMaxCount").val($("#idUniqueSearchSecond_selDispMaxCnt").val());
    $("#hidUniqueSerchCodeFrom").val($("#idUniqueSearchSecond_txtCodeFrom").val());
    $("#hidUniqueSerchCodeTo").val($("#idUniqueSearchSecond_txtCodeTo").val());
    $("#hidUniqueSerchName").val($("#idUniqueSearcSecond_txtName").val());
    $("#idUniqueSearchSecond_CurrentPage").val(1);

    <%'クッキー値保存は、このレイヤではやらない '%>

    <%'データマップ取得%>
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apDescriptionParameter.getDataMap();
    asDebugShowMap(xDataMap, "asPopupMenuNameSearchByMenuCode");
   
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divSub_UniqueSearchSecond_Result").load
      ( "../tmfj90/descriptionAjax_UniqueSearchLayerSecond.asp"
      , xDataMap
      , function(text, status) {asSearch_UniqueSearchLayerSecond_CallBack(text, status);}
      );
}

function asSearch_UniqueSearchLayerSecond_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidPopupUniqueSearchSecondResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'ウィンドウ起動位置はもとになるレイヤの左上に合わせる'%>
            cfOpenPopupSecond("divUniqueSearchLayerSecond", $("#divInsertLayer")[0].offsetTop , $("#divInsertLayer")[0].offsetLeft);
            $("#divUniqueSearchLayerSecond").show();
            $("#divSub_UniqueSearchSecond_Result").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("更新用ParameterObjの初期化");
            apInsertParameter.initialize();

            asConsoleLog("更新用ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage_Second("<% Response.Write MSG_INF007 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage_Second("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage_Second("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#idMessageBlock_Search").html(text);
        $("#idMessageBlock_Search").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asInitialize_Insert(false);
    asToggleDivDescription(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReSearch_UniqueSearchLayerSecond
'*  機能概要    : 独自業態検索レイヤ（二重）での再検索
'*  引数        : vSearchMode:0：業態、1：店舗 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asReSearch_UniqueSearchLayerSecond(vPlusMinusCurrentPage){

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    
    <%'カレントページの移動%>
    $("#idUniqueSearchSecond_CurrentPage").val(parseInt($("#idUniqueSearchSecond_CurrentPage").val(), 10) + vPlusMinusCurrentPage);
    
    <%'データマップ取得%>
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apDescriptionParameter.getDataMap();
    asDebugShowMap(xDataMap, "asPopupMenuNameSearchByMenuCode");
   
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divSub_UniqueSearchSecond_Result").load
      ( "../tmfj90/descriptionAjax_UniqueSearchLayerSecond.asp"
      , xDataMap
      , function(text, status) {asSearch_UniqueSearchLayerSecond_CallBack(text, status);}
      );
}

<%'
'************************************************************************
'*  JS関数名    : cfOnClickLink_UniqueSearchSecond
'*  機能概要    : 独自業態検索レイヤ（二重）でのリンク押下検索
'*  引数        : vSearchMode:0：業態、1：店舗 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function cfOnClickLink_UniqueSearchSecond(vSelectedValue){

    <%' 独自レイヤの業態、店舗検索による選択 %>
    if ( $("#hidUniqueSerchTypeGyotaiTenpo").val() == <% cwStr(P_CON_SEARCH_MODE_GYOTAI) %> ){
        if (vSelectedValue == $("#hidWorkGyotai").val()){
        }
        else {
            $("#idGyotaiSelector_Unique").val(vSelectedValue);
            asGyotaiChange();
        }
    }
    else {
        if (vSelectedValue == $("#hidWorkTenpo").val()){
        }
        else {
            $("#idTenpoSelector_Unique").val(vSelectedValue);
            asTenpoChange();
        }
    }
    cfClosePopupSecond();
}

<%'
'************************************************************************
'*  JS関数名    : asClear_UniqueSearchLayerSecond
'*  機能概要    : 独自業態検索レイヤ（二重）でのクリア押下
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asClear_UniqueSearchLayerSecond(){

    $("#idUniqueSearchSecond_txtCodeFrom").val("");
    $("#idUniqueSearchSecond_txtCodeTo").val("");
    $("#idUniqueSearcSecond_txtName").val("");
    $("#idUniqueSearchSecond_selDispMaxCnt").val(10);
}


<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Second
'*  機能概要    : 指定メッセージを表示する（店舗、業態の二重レイヤ用）
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asShowMessage_Second(vMessage) {
    $("#spanMessage_Second").html(vMessage);
    $("#idMessageBlock_Second").show();
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : afValidateLayerSecond
'*  機能概要    : 二重レイヤ（店舗、業態検索）の入力エラーチェック
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function afValidateLayerSecond() {

    var $xObjFrom = $("#idUniqueSearchSecond_txtCodeFrom");
    var $xObjTo = $("#idUniqueSearchSecond_txtCodeTo");
    if (!cfValidateIsNumeric2_jQueryObj($xObjFrom, 4, 0)) {
        return false ;
    }
    if (!cfValidateIsNumeric2_jQueryObj($xObjTo, 4, 0)) {
        return false ;
    }
    return true ;
}


<%'
'************************************************************************
'*  JS関数名    : asDeleteMeisai
'*  機能概要    : 明細削除（更新時）
'*  引数        : vSearchMode:0：業態、1：店舗 
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asDeleteMeisai(){

    afAjaxWaitShow();
    apInsertParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apInsertParameter.getDataMap();
    asDebugShowMap(xDataMap, "asDeleteMeisai");

    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $.ajax({
        url: "../tmfj90/descriptionAjax_runDelete.asp",
        data: xDataMap,
        success: function(text, textStatus) {
            asConsoleLog(text, "asDeleteMeisai");
            asReDisplay_MeisaiSearch();
            try {
                <%'取得結果メニュー名を設定%>
                <%'結果メッセージ表示'%>
                var xResult = $.parseJSON(text);
                if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%'レイヤ内Divをクリア'%>
                    $("#divMain_Insert").hide();
                    cfConfirmClosePopup = function() {
                        return true;
                    };
                }
                asShowMessage_Insert(xResult.strResultMessage);
            } catch (e) {
                asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai_Insert").html(text);
                idCommonMessageBlock.html(text);
                <%End If%>
                asConsoleLog(e, "asInsert_Insert");
            }
        },
        error: function(xhr, textStatus, errorThrown) {
            <%' ajaxエラー '%>
            asShowMessage_Insert("<% Response.Write MSG_ERR001 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai_Insert").html(xhr);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        },
        complete: function(xhr, textStatus) {
            $(window).scrollTop($("#divInsertLayer")[0].offsetTop - 30);
            $(window).scrollLeft($("#divInsertLayer")[0].offsetLeft - 30);
            csSessionCheck_Ajax(xhr.responseText);
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });

}


<%'
'************************************************************************
'*  JS関数名    : asChangedYet
'*  機能概要    : データ登録画面での変更有無チェック
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asChangedYet(){
    $("#hidChangedYet").val(1);
}

<%'
'************************************************************************
'*  JS関数名    : asRefreshInsertLayerAtChangedYet
'*  機能概要    : 変更有り時の再表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
var apResultInsertLayer;
function asRefreshInsertLayerAtChangedYet() {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#divMain_Insert").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    apDescriptionParameter = cfCreateParameterObj("frmDescription");
    var xDataMap = apDescriptionParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOpenPopupInsertLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>
    $("#divMeisai_Insert").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    $("#divDescriptionCreateData").load
      ( "../tmfj90/descriptionAjax_registLayer.asp"
      , xDataMap
      , function(text, status) {asRefreshInsertLayerAtChangedYet_CallBack(text, status);}
      );
}
function asRefreshInsertLayerAtChangedYet_CallBack(text, status) {
    <%' セッション切れチェック '%>
    if (!csSessionCheck_Ajax(text)) {return;}
    <%' 処理結果確認 '%>
    if (status === "success") {
        switch ($("#hidInsertLayerResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            $("#divDescriptionCreateData").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("更新用ParameterObjの初期化");
            apInsertParameter.initialize();
            apInsertParameter.addFormDefById("hidRegistMode");
            apInsertParameter.addFormDefById("hidSelectedGyotai");
            apInsertParameter.addFormDefById("hidSelectedTenpo");
            var xlngRecordCnt = <% = P_CON_MAX_AT_PATTERN%>;
            for (var vIdxx = 0; vIdxx <  xlngRecordCnt; vIdxx++) {
                apInsertParameter.addFormDefById("idSelectBunrui_" + vIdxx);
                apInsertParameter.addFormDefById("idSelectMenuGroup_" + vIdxx);
                apInsertParameter.addFormDefById("idSelectMenuBumon_" + vIdxx);
                apInsertParameter.addFormDefById("idTextMenuCode_" + vIdxx);
                apInsertParameter.addFormDefById("idLabelMenuName_" + vIdxx);
                apInsertParameter.addFormDefById("idBtnMenu_" + vIdxx);
                apInsertParameter.addFormDefById("idTextDirect_" + vIdxx);
                apInsertParameter.addFormDefById("idTextUnit_" + vIdxx);
                apInsertParameter.addFormDefById("idTextOrderby_" + vIdxx);
                apInsertParameter.addFormDefById("idDisplayFrom_" + vIdxx + "_Y");
                apInsertParameter.addFormDefById("idDisplayFrom_" + vIdxx + "_M");
                apInsertParameter.addFormDefById("idDisplayFrom_" + vIdxx + "_D");
                apInsertParameter.addFormDefById("hidDisplayDateFrom_" + vIdxx);
                apInsertParameter.addFormDefById("idDisplayTo_" + vIdxx + "_Y");
                apInsertParameter.addFormDefById("idDisplayTo_" + vIdxx + "_M");
                apInsertParameter.addFormDefById("idDisplayTo_" + vIdxx + "_D");
            }
            asConsoleLog("更新用ParameterObjの初期化完了");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        }
    } else {
        <%' ajaxエラー '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        asConsoleLog(text, "asMeisaiSearch");
        if (text && text.length > 1024) {
            asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
        }
    }
    
    <%'削除ボタンの表示設定（更新で、DBからの取得が０件でない場合のみ表示）%>
    if ($("#hidRegistMode").val() == <% = P_CON_REGIST_MODE_UPD%> && ($("#hidDisplayDeleteButton").val() != 0)) {
        $("#idDelete_Insert").css("display", "block");
    } else {
        $("#idDelete_Insert").css("display", "none");
    }
    
    $("#idInsert_Insert").css("display", "block");
    if ($("#hidRegistMode").val() == <% = P_CON_REGIST_MODE_NEW%> || $("#hidRegistMode").val() == <% = P_CON_REGIST_MODE_CPY%>) {
        if ($("#hidRegistPossibleCount").val() == 0) {
            $("#idInsert_Insert").css("display", "none");
        }
    }    

    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asInitialize_Insert(false);
    asShowLayer("divInsertLayer");
    asToggleDivDescription(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asTaniChange
'*  機能概要    : 設定単位切替時画面再表示有無処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asTaniChange(){

    <%'同一個所選択時は、なにもせず正常終了'%>
    if ($("*[name=intSetupUnitSelect_Name]:checked").val() == $("#hidSetteiTaniSelect").val() ) {
        return true;
    }
    <%'別個所選択時、確認メッセージをだし、キャンセルなら終了'%>
    if (!confirm("<% = P_CON_CONFIRM_MESSAGE_SELCHANGE %>")) {
        $("#intSetupUnitSelect_" + $("#hidSetteiTaniSelect").val())[0].checked = true;
        return false;
    }
    <%'選択結果の再表示処理へ分岐'%>
    if ($("#intSetupUnitSelect_1").checked() == true) {
        asKigyoChange_Main();
    }    
    else if ($("#intSetupUnitSelect_2").checked() == true) {
        asGyotaiChange_Main();
    }
    else {
        asTenpoChange_Main();
    }

}

<%
'************************************************************************
'*  JS関数名    : asKigyoChange_Main
'*  機能概要    : 企業変更時画面再表示有無処理（確認メッセージは無し）
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asKigyoChange_Main(){

    $("#hidSelectedGyotai").val(0);
    $("#hidSelectedTenpo").val(0);
    $("#hidSearchChangedYet").val(<% = P_CON_DATA_KUBUN_KIGYO %>);
    asRefreshInsertLayerAtChangedYet();

}

<%'
'************************************************************************
'*  JS関数名    : asGyotaiChange
'*  機能概要    : 業態変更時画面再表示有無処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asGyotaiChange(){

    if (!confirm("<% = P_CON_CONFIRM_MESSAGE_SELCHANGE %>")) {
        $("#idGyotaiSelector_Unique").val($("#hidWorkGyotai").val());
        return false;
    }
    asGyotaiChange_Main();
}

function asGyotaiChange_Main(){

    $("#hidSelectedGyotai").val($("#idGyotaiSelector_Unique").val());
    $("#hidSelectedTenpo").val(0);
    $("#hidSearchChangedYet").val(<% = P_CON_DATA_KUBUN_GYOTAI %>);
    asRefreshInsertLayerAtChangedYet();

}

<%'
'************************************************************************
'*  JS関数名    : asTenpoChange
'*  機能概要    : 店舗変更時画面再表示有無処理
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asTenpoChange(){

    if (!confirm("<% = P_CON_CONFIRM_MESSAGE_SELCHANGE %>")) {
        $("#idTenpoSelector_Unique").val($("#hidWorkTenpo").val());
        return false;
    }
    asTenpoChange_Main();
}

function asTenpoChange_Main(){

    $("#hidSelectedGyotai").val(0);
    $("#hidSelectedTenpo").val($("#idTenpoSelector_Unique").val());
    $("#hidSearchChangedYet").val(<% = P_CON_DATA_KUBUN_TENPO %>);
    asRefreshInsertLayerAtChangedYet();

}


<%'
'************************************************************************
'*  JS関数名    : asGyotaiFocus
'*  機能概要    : 業態のフォーカス取得時（hiddenの値を保持する）
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asGyotaiFocus(){
    $("#hidWorkGyotai").val($("#idGyotaiSelector_Unique").val());
}

<%'
'************************************************************************
'*  JS関数名    : asTenpoFocus
'*  機能概要    : 店舗のフォーカス取得時（hiddenの値を保持する）
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'************************************************************************
%>
function asTenpoFocus(){
    $("#hidWorkTenpo").val($("#idTenpoSelector_Unique").val());
}


// -->
</script>
<%
End Sub
%>
