<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", agblnDebugMode)
    End If
    If Not apblnIsTenpo Then
        '地区セレクト・検索レイヤを使用
        Call csIncludeChikuSelectHeader_Param("idChikuSelector", agblnDebugMode)
        Call csIncludeChikuSearchHeader_Param(True, agblnDebugMode)
        '業態セレクト・検索レイヤを使用
        Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", agblnDebugMode)
        Call csIncludeGyotaiSearchHeader_Param(True, agblnDebugMode)
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    End If
    '時間帯セレクトを使用
    Call csIncludeTimeZoneSelectHeader_Param("idTimezoneSelectorKigyo", agblnDebugMode)         '企業の時間帯リスト
    Call csIncludeTimeZoneSelectHeader_Param("idTimezoneSelectorKigyoGyotai", agblnDebugMode)   '企業・業態の時間帯リスト

    Call csIncludeCommonJavascript_Ta()
%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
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
    apKensakuParameter.addCookieDef("lngDisplayCount");
    apKensakuParameter.addCookieDef("rdoDateJyoken");
    apKensakuParameter.addCookieDef("rdoDateKikan");
    apKensakuParameter.addCookieDef("rdoShuturyokuPattern");
    apKensakuParameter.addCookieDef("rdoShuturyokuJun");
    apKensakuParameter.addCookieDef("rdoShuturyokuKbn");
    apKensakuParameter.addCookieDef("rdoKyakusuuShuturyokuTani");
    apKensakuParameter.addCookieDef("rdoKingakuShuturyokuTani");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apUpdateDateFrom = cfCreateDateObj("dateUpdateDateFrom", "更新日付(From)");
    apUpdateDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apUpdateDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apUpdateDateTo = cfCreateDateObj("dateUpdateDateTo", "更新日付(To)");
    apUpdateDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apUpdateDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apRangeDateFrom = cfCreateDateObj("dateRangeDateFrom", "日付範囲(From)");
    apRangeDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apRangeDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apRangeDateFrom.setWeekNameFunc = apRangeDateFrom.setWeekName;
    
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
            if (!afValidateInput()) {
                break;
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgCmdPreview":    <%'『プレビュー』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'プレビュー実行'%>
            asPreview();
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
    
    <%'カレンダーの設定 '%>
    $("img.img_button").live("change", "#dateUpdateDateFrom_Y, #dateUpdateDateFrom_M, #dateUpdateDateFrom_D", apUpdateDateFrom.setWeekName);
    $("img.img_button").live("change", "#dateUpdateDateTo_Y, #dateUpdateDateTo_M, #dateUpdateDateTo_D", apUpdateDateTo.setWeekName);
    <%'企業変更時の処理 '%>
    $("#idKigyoSelector").change(asOnChangeKigyo_Jikan);                //時間セレクト(企業連動)
    $("#idKigyoSelector").change(asOnChangeKigyo_Kyakusou);             //客層セレクト(企業連動)
    $("#idKigyoSelector").change(asOnChangeKigyo_ReferLimitDate);     　//参照期間(企業連動)
    <%'明細部の店舗セレクト変更時の処理 '%>
    $("#SelMeisai").live("change", "#SelMeisai", function(){
        asReDisplay_MeisaiSearch(this);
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
'************************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("#rdoDateJyoken_" + csLoadCookie("rdoDateJyoken", <% cwStr(aplngShiteiTani) %>)).prop("checked",true);
    $("#rdoDateKikan_" + csLoadCookie("rdoDateKikan", <% cwStr(aplngShiteiHani) %>)).prop("checked",true);
    $("#rdoShuturyokuPattern_" + csLoadCookie("rdoShuturyokuPattern", <% cwStr(aplngShuturyokuPattern) %>)).prop("checked",true);
    $("#rdoShuturyokuJun_" + csLoadCookie("rdoShuturyokuJun", <% cwStr(aplngShuturyokuJun) %>)).prop("checked",true);
    $("#rdoShuturyokuKbn_" + csLoadCookie("rdoShuturyokuKbn", <% cwStr(aplngShuturyokuKbn) %>)).prop("checked",true);
    $("#rdoKyakusuuShuturyokuTani_" + csLoadCookie("rdoKyakusuuShuturyokuTani", <% cwStr(aplngShuturyokuTaniKyakusuu) %>)).prop("checked",true);
    $("#rdoKingakuShuturyokuTani_" + csLoadCookie("rdoKingakuShuturyokuTani", <% cwStr(aplngShuturyokuTaniKingaku) %>)).prop("checked",true);

    <%'表示制御 '%>
    asToggleDivKensaku(true);
    //出力パターンの表示
    asPatternChange($("input[name=rdoShuturyokuPattern]:checked").val()-0);
    //出力区分の表示
    asKbnChange($("input[name=rdoShuturyokuKbn]:checked").val()-0);
    //対象期間の表示(単日/範囲)
    if($("input[name=rdoDateKikan]:checked").val()-0 == 1){
        $("#idTargetKikanArea_To select, #idTargetKikanArea_To input").attr("disabled", true);
        $("#idCalenderTo1").hide();
        $("#idCalenderTo2").show();
    }else{
        $("#idTargetKikanArea_To select, #idTargetKikanArea_To input").removeAttr("disabled");
        $("#idCalenderTo1").show();
        $("#idCalenderTo2").hide();
    }
    //対象期間の表示(年度/月度/日)
    // 年度セレクトのOPTIONを更新
    if (agblnTaCommon_DateFromExist) { cfSetYearSelectOption(true); }
    if (agblnTaCommon_DateToExist)   { cfSetYearSelectOption(false); }
    // セレクトボックスの表示制御
    switch ($("input[name=rdoDateJyoken]:checked").val()) {
        case "1": // 年度
            if (agblnTaCommon_DateFromExist) {
                // 年選択のみ表示
                $("#idTargetKikanArea_From_Year label").html("年度");
                $("#idTargetKikanArea_From_Month").hide();
                $("#idTargetKikanArea_From_Day").hide();
                // 年選択の初期値をセット
                $("#idFromYear").val(agintTaCommon_InitNendoY_From);
            }
            if (agblnTaCommon_DateToExist) {
                // 年選択のみ表示
                $("#idTargetKikanArea_To_Year label").html("年度");
                $("#idTargetKikanArea_To_Month").hide();
                $("#idTargetKikanArea_To_Day").hide();
                // 年選択の初期値をセット
                $("#idToYear").val(agintTaCommon_InitNendoY_To);
            }
            // ラベル表示設定
            $("#lblDateKikan_1").html("単年指定");
            // 曜日条件を不活性化
            $("#idWeekDayJyokenArea input").attr("disabled", true);
            break;
        case "2": // 月度
            if (agblnTaCommon_DateFromExist) {
                // 年月選択を表示
                $("#idTargetKikanArea_From_Year label").html("年");
                $("#idTargetKikanArea_From_Month").show();
                $("#idTargetKikanArea_From_Month label").html("月度");
                $("#idTargetKikanArea_From_Day").hide();
                // 年月選択の初期値をセット
                $("#idFromYear").val(agintTaCommon_InitGatsudoY_From);
                $("#idFromMonth").val(agintTaCommon_InitGatsudoM_From);
            }
            if (agblnTaCommon_DateToExist) {
                // 年月選択を表示
                $("#idTargetKikanArea_To_Year label").html("年");
                $("#idTargetKikanArea_To_Month").show();
                $("#idTargetKikanArea_To_Month label").html("月度");
                $("#idTargetKikanArea_To_Day").hide();
                // 年月選択の初期値をセット
                $("#idToYear").val(agintTaCommon_InitGatsudoY_To);
                $("#idToMonth").val(agintTaCommon_InitGatsudoM_To);
            }
            // ラベル表示設定
            $("#lblDateKikan_1").html("単月指定");
            // 曜日条件を不活性化
            $("#idWeekDayJyokenArea input").attr("disabled", true);
            break;
        case "3": // 日(同日)
        case "4": // 日(同曜日)
            if (agblnTaCommon_DateFromExist) {
                // 年月日選択を表示
                $("#idTargetKikanArea_From_Year label").html("年");
                $("#idTargetKikanArea_From_Month").show();
                $("#idTargetKikanArea_From_Month label").html("月");
                $("#idTargetKikanArea_From_Day").show();
                // 年月日選択の初期値をセット
                $("#idFromYear").val(agintTaCommon_InitDayY_From);
                $("#idFromMonth").val(agintTaCommon_InitDayM_From);
                $("#idFromDay").val(agintTaCommon_InitDayD_From);
                // 開始日の曜日セット
                cfGetYoubi_From();
            }
            if (agblnTaCommon_DateToExist) {
                // 年月日選択を表示
                $("#idTargetKikanArea_To_Year label").html("年");
                $("#idTargetKikanArea_To_Month").show();
                $("#idTargetKikanArea_To_Month label").html("月");
                $("#idTargetKikanArea_To_Day").show();
                // 年月日選択の初期値をセット
                $("#idToYear").val(agintTaCommon_InitDayY_To);
                $("#idToMonth").val(agintTaCommon_InitDayM_To);
                $("#idToDay").val(agintTaCommon_InitDayD_To);
                // 終了日の曜日セット
                cfGetYoubi_To();
            }
            // ラベル表示設定
            $("#lblDateKikan_1").html("単日指定");
            // 曜日条件を活性化
            $("#idWeekDayJyokenArea input").removeAttr("disabled");
            break;
    }
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgCmdInsert]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}

<%
'************************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function afValidateInput(){

    // 入力チェックを実施
    // 年が1900～2999の範囲でなければエラー(特に管理者ﾛｸﾞｲﾝでの手入力時)
    if(!csjCheckYear()){
        return false;
    }

    // 対象日妥当性チェック
    if (!asjTaisyobiChk()){
        return false;
    }
	
    // ﾏﾙﾁﾘｽﾄ未選択チェック
    if (!apblnIsTenpo){
        if (!asjMultiListNoSelectChk()){
            return false;
        }
    }
    return true;
}

<%'
'************************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%'
'************************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
}

<%'
'************************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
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
        selector    : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tarc10/kensakuLoad_meisai.asp"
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
        <%'ページ遷移ボタンの表示制御' %>
        if ($("#hidMeisaiListCnt").val() > 0){
            asCtrl_PageMoveBtnDisplay();
        }        
        <%'明細部の企業名のラベルセット（ｼﾞｰｻﾞｰﾛｸﾞｲﾝ時）' %>
        if($("#hidMeisaiTenpoCD").val()-0 == <% cwStr(P_CON_SOUGOUKEI) %> || $("#hidMeisaiTenpoCD").val()-0 == <% cwStr(P_CON_DUMMY_SOUGOUKEI) %>){
            $("#lblMeisaiKigyoName").text("")
        }else{
            $("#lblMeisaiKigyoName").text($("#hidMeisaiKigyoName").val())
        }
        <%'明細部の天候のラベルセット' %>
        if($("#hidMeisaiTenpoCD").val()-0 == <% cwStr(P_CON_SOUGOUKEI) %> || $("#hidMeisaiTenpoCD").val()-0 == <% cwStr(P_CON_DUMMY_SOUGOUKEI) %>){
            $("#lblMeisaiTenkou").text("")
        }else{
            $("#lblMeisaiTenkou").text("天候："+$("#hidMeisaiTenkou").val())
        }
        <%'明細部の対象日のラベルセット' %>
        if($("#hidMeisaiTenpoCD").val()-0 == <% cwStr(P_CON_DUMMY_SOUGOUKEI) %>){
            $("#lblMeisaiTaishoubi").text("")
        }else{
            $("#lblMeisaiTaishoubi").text($("#hidMeisaiTaishoubi").val())
        }
        <%'明細Div・コマンドボタンを表示 '%>
        $("#divMeisai").show();
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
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
    case <% cwStr(P_CON_RESULT_CODE_JIKANTAI_MST_SOUI_ARI) %>:
        <%' 時間帯マスタ相違あり '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_JIKANTAI_MST_SOUI_ARI) %>");
        break;
    case <% cwStr(P_CON_RESULT_CODE_URIAGEKIHON_MST_SOUI_ARI) %>:
        <%' 売上基本マスタ相違あり '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_URIAGEKIHON_MST_SOUI_ARI) %>");
        break;
    case <% cwStr(P_CON_RESULT_CODE_SANSHOUKIKAN_GAI) %>:
        <%' 参照期間外 '%>
        var xStr = "<% Response.Write afGetMessage(P_CON_RESULT_CODE_SANSHOUKIKAN_GAI) %>";
        xStr = xStr.replace("{0}",$("#hidSanshoNendo").val());
        xStr = xStr.replace("{1}",$("#hidSanshoGatudo").val());
        xStr = xStr.replace("{2}",$("#hidSanshoDay").val());
        asShowMessage(xStr);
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
'************************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    if(vObj.id == "SelMeisai"){
        $("#divMeisai").hide();
    }
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"]               = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"]                = xDataMap["hidCurrentPage"];
    xDataMap["strSourceId"]                   = $("#strSourceId").val();
    xDataMap["strWorkCreateDate"]             = $("#strWorkCreateDate").val();
    xDataMap["strSelMeisai"]                  = $("#SelMeisai").val();
    xDataMap["rdoShuturyokuPattern"]          = $("#hidShuturyokuPattern").val();
    xDataMap["rdoShuturyokuJun"]              = $("#hidShururyokuJun").val();
    xDataMap["rdoShuturyokuKbn"]              = $("#hidShuturyokuKbn").val();
    xDataMap["rdoShuturyokuNaiyou"]           = $("#hidShuturyokuNaiyou").val();
    xDataMap["rdoKyakusuuShuturyokuTani"]     = $("#hidShuturyokuTaniKyakusuu").val();
    xDataMap["rdoKingakuShuturyokuTani"]      = $("#hidlngShuturyokuTaniKingaku").val();
    xDataMap["strFromHour"]                   = $("#hidstrFromHour").val();
    xDataMap["idTimezoneSelectorKigyo"]       = $("#hidstrSelJikantai").val();
    xDataMap["idTimezoneSelectorKigyoGyotai"] = $("#hidstrSelJikantai").val();
    xDataMap["idKyakusouSelector"]            = $("#hidlngSelKyakusou").val();
    xDataMap["idKoumokuSelector"]             = $("#hidlngSelKoumoku").val();
    xDataMap["idMeisaiSelector"]              = $("#hidMeisaiListCnt").val();
    xDataMap["lngMstSouiAri"]                 = $("#hidlngMstSouiAri").val();
    xDataMap["lngKessanMonth"]                = $("#hidlngKessanMonth").val();
    xDataMap["lngKessanDay"]                  = $("#hidlngKessanDay").val();
    xDataMap["lngNendoFlg"]                   = $("#hidlngNendoFlg").val();
    xDataMap["lngGatsudoFlg"]                 = $("#hidlngGatsudoFlg").val();
    xDataMap["rdoDateJyoken"]                 = $("#hidlngShiteiTani").val();
    xDataMap["idSelect_Common_Mode"]          = $("#hidlngFcMode").val();
    xDataMap["idSanshoChkFlg"]                = $("#hidblnSanshoChkFlg").val();

    switch (vObj.id) {
        case "SelMeisai":<%'明細表示'%>
            asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
            <%' 明細の検索条件部以外をクリア '%>
            $("#divResult_MeisaiSearch").html("");
            <%' Ajax実行 '%>
            csAspitLoad({
                selector    : "#divResult_MeisaiSearch"
                ,name       : "asReDisplay_MeisaiSearch"
                ,url        : "../tarc10/kensakuLoad_meisai.asp"
                ,data       : xDataMap
                ,procid     : PROCID
                ,success    : asMeisaiSearch_success
                ,error      : asMeisaiSearch_error
                ,complete   : asMeisaiSearch_complete
            });
            break;
        case "btnOutPDFAll":<%'帳票表示'%>
        case "btnOutPDFSelect":<%'帳票表示'%>
            if($("#hidShuturyokuPattern").val()-0 == <%cwStr(P_CON_KOUMOKU_BETU)%>) {
                xDataMap.strPdfType = "tarc10_2";   <%'横帳票(カテゴリ別)'%>
            }else{
                xDataMap.strPdfType = "tarc10_1";   <%'縦帳票(時間帯別・時間別・客層別)'%>
            }
            asDebugShowMap(xDataMap, "asPreview")
            <%' Ajax実行 '%>
            csAspitAjaxJSON({
                 name       : "asPreview"
                ,url        : "../tarc10/kensakuAjax_preview.asp"
                ,data       : xDataMap
                ,procid     : PROCID
                ,success    : asPreview_success
                ,error      : asPreview_error
                ,complete   : asPreview_complete
            });
            break;
    }
}

<%'
'************************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asPreview() {
    <%' 明細Divを非表示 '%>
    $("#divMeisai").hide();
    $("#divMeisai").html("");
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    if($("input[name=rdoShuturyokuPattern]:checked").val()-0 == <%cwStr(P_CON_KOUMOKU_BETU)%>) {
        xDataMap.strPdfType = "tarc10_2";   <%'横帳票(カテゴリ別)'%>
    }else{
        xDataMap.strPdfType = "tarc10_1";   <%'縦帳票(時間帯別・時間別・客層別)'%>
    }
    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asPreview"
        ,url        : "../tarc10/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asPreview_success
        ,error      : asPreview_error
        ,complete   : asPreview_complete
    });
}
function asPreview_success(json, textStatus, jqXHR) { // 正常系処理
    switch (json.lngResultCode) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%' 帳票表示 '%>
            var xUrl = "";
            xUrl = xUrl + "../tarc10/pop_pdf.asp";
            xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
            xUrl = xUrl + "&hidPdfType=" + json.strPdfType;
            xUrl = xUrl + "&hidTitleBrowser=" + json.strTitleBrowser;
            var xOption = ""
            xOption = xOption + "width=900,height=600,left=50,top=50";
            xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
            window.open(xUrl, "", xOption)
            break;
        default:
            <%' エラー '%>
            asShowMessage(json.strResultMessage);
            break;
    }
}
function asPreview_error(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(jqXHR.responseText);
    <%End If%>
    <%' 検索条件入力部非表示化 '%>
    asToggleDivKensaku(false);
}
function asPreview_complete(jqXHR, textStatus) { // 共通後処理
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
    <%' 検索条件入力部非表示化 '%>
    asToggleDivKensaku(false);
}

<%'
'************************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************************
'*  JS関数名    : asPatternChange
'*  機能概要    : 出力パターンによる検索条件切替
'*  引数        : jFlg : 
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asPatternChange(jFlg){

    //時間帯別
    if (jFlg == <%cwStr(P_CON_JIKANTAI_BETU)%>) {
        // 表示ブロック切替
        $("#divJikantaiKigyo").hide();
        $("#divJikantaiKigyoGyotai").hide();
        if($("input[name=rdoShuturyokuKbn]:checked").val()-0 == 1){
            $("#divJikantaiKigyo").show();
        }else{
            $("#divJikantaiKigyoGyotai").show();
        }
        $("#divJikan").hide();
        $("#divKyakusou").hide();
        $("#divKoumoku").hide();
        $("#idKyakusuuShuturyokuTani").hide();
        $("#idKingakuShuturyokuTani").hide();
        $("#idShuturyokuJun_Code").html("コード順");
        document.getElementById("idShuturyokuJun").disabled = false;
    }
    //時間別
    if (jFlg == <%cwStr(P_CON_JIKAN_BETU)%>) {
        // 表示ブロック切替
        $("#divJikantaiKigyo").hide();
        $("#divJikantaiKigyoGyotai").hide();
        $("#divJikan").show();
        $("#divKyakusou").hide();
        $("#divKoumoku").hide();
        $("#idKyakusuuShuturyokuTani").hide();
        $("#idKingakuShuturyokuTani").hide();
        $("#idShuturyokuJun_Code").html("コード順");
        document.getElementById("idShuturyokuJun").disabled = false;
    }
    //客層別
    if (jFlg == <%cwStr(P_CON_KYAKUSOU_BETU)%>) {
        // 表示ブロック切替
        $("#divJikantaiKigyo").hide();
        $("#divJikantaiKigyoGyotai").hide();
        $("#divJikan").hide();
        $("#divKyakusou").show();
        $("#divKoumoku").hide();
        $("#idKyakusuuShuturyokuTani").hide();
        $("#idKingakuShuturyokuTani").hide();
        $("#idShuturyokuJun_Code").html("時間順");
        document.getElementById("idShuturyokuJun").disabled = false;
    }
    //カテゴリ別
    if (jFlg == <%cwStr(P_CON_KOUMOKU_BETU)%>) {
        // 表示ブロック切替
        $("#divJikantaiKigyo").hide();
        $("#divJikantaiKigyoGyotai").hide();
        $("#divJikan").hide();
        $("#divKyakusou").hide();
        $("#divKoumoku").show();
        $("#idKyakusuuShuturyokuTani").show();
        $("#idKingakuShuturyokuTani").show();
        $("#idShuturyokuJun_Code").html("コード順");
        document.getElementById("rdoShuturyokuJun_1").checked = true;
        document.getElementById("idShuturyokuJun").disabled = true;
    }    
    return true;
}

<%'
'************************************************************************************
'*  JS関数名    : asKbnChange
'*  機能概要    : 出力区分による検索条件切替
'*  引数        : jFlg : 
'*  備考        :
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asKbnChange(jFlg){

    //地区別
    if (jFlg == <%cwStr(P_CON_CHIKU)%>) {		
        // 表示ブロック切替
        $("#divJikantaiKigyo").hide();
        $("#divJikantaiKigyoGyotai").hide();
        if($("input[name=rdoShuturyokuPattern]:checked").val()-0 == 1){
            $("#divJikantaiKigyo").show();
        }
        $("#divChiku").show();
        $("#divGyotai").hide();
        $("#divTenpo").hide();
        $("#idShuturyokuNaiyou_Goukei").html("合計のみ");
        $("#rdoShuturyokuNaiyou_3").hide();
        $("#idShuturyokuNaiyou_MeisaiGoukei").hide();
        document.getElementById("rdoShuturyokuNaiyou_1").checked = true;
    }		
    //業態別
    if (jFlg == <%cwStr(P_CON_GYOTAI)%>) {
        // 表示ブロック切替
        $("#divJikantaiKigyo").hide();
        $("#divJikantaiKigyoGyotai").hide();
        if($("input[name=rdoShuturyokuPattern]:checked").val()-0 == 1){
            $("#divJikantaiKigyoGyotai").show();
        }
        $("#divChiku").hide();
        $("#divGyotai").show();
        $("#divTenpo").hide();
        $("#idShuturyokuNaiyou_Goukei").html("合計のみ");
        $("#rdoShuturyokuNaiyou_3").hide();
        $("#idShuturyokuNaiyou_MeisaiGoukei").hide();
        document.getElementById("rdoShuturyokuNaiyou_1").checked = true;
    }		
    //店舗別
    if (jFlg == <%cwStr(P_CON_TENPO)%>) {
        // 表示ブロック切替
        $("#divJikantaiKigyo").hide();
        $("#divJikantaiKigyoGyotai").hide();
        if($("input[name=rdoShuturyokuPattern]:checked").val()-0 == 1){
            $("#divJikantaiKigyoGyotai").show();
        }
        $("#divChiku").hide();
        $("#divGyotai").hide();
        $("#divTenpo").show();
        $("#idShuturyokuNaiyou_Goukei").html("総合計");
        $("#rdoShuturyokuNaiyou_3").show();
        $("#idShuturyokuNaiyou_MeisaiGoukei").show();
        document.getElementById("rdoShuturyokuNaiyou_3").checked = true;
    }	
    return true;
}

<%
'************************************************************************************
'*  JS関数名    : asOnChangeKigyo_Jikan
'*  機能概要    : 企業変更時の処理
'*  引数        : 無し
'*  備考        : 時間セレクト作成
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asOnChangeKigyo_Jikan() {
    <%' idRuleInfomationへのAjax呼出 %>
    var xDataMap = {
        strLogName		       : "<% = agstrLogName %>"
		, lngKigyoCd	       : $("#idKigyoSelector").val()
        , idSelect_Common_Mode : $("#idSelect_Common_Mode").val()
    }
    <%' 時間Divをクリア '%>
    $("#divJikan").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector    : "#divJikan"
        ,name       : "asOnChangeKigyo_Jikan"
        ,url        : "../tarc10/kensakuAjax_selectboxJikan.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asOnChangeKigyo_Jikan_success
        ,error      : asOnChangeKigyo_Jikan_error
        ,complete   : asOnChangeKigyo_Jikan_complete
    });
}
function asOnChangeKigyo_Jikan_success(responseText, textStatus, jqXHR) {
    switch ($("#hidJikanSelectResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'時間セレクトを表示 '%>
            var xShuturyokuPatternShiteiMethod = $("input[name=rdoShuturyokuPattern]:checked").val()-0;
            if(xShuturyokuPatternShiteiMethod == <%cwStr(P_CON_JIKAN_BETU)%>){
                $("#divJikan").show();
            }else{
                $("#divJikan").hide();
            }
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
function asOnChangeKigyo_Jikan_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asOnChangeKigyo_Jikan_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}

<%
'************************************************************************************
'*  JS関数名    : asOnChangeKigyo_Kyakusou
'*  機能概要    : 企業変更時の処理
'*  引数        : 無し
'*  備考        : 客層セレクト作成
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asOnChangeKigyo_Kyakusou() {
	<%' idRuleInfomationへのAjax呼出 %>
    var xDataMap = {
        strLogName		       : "<% = agstrLogName %>"
		, lngKigyoCd	       : $("#idKigyoSelector").val()
        , idSelect_Common_Mode : $("#idSelect_Common_Mode").val()
    }
    <%' 客層Divをクリア '%>
    $("#divKyakusou").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector    : "#divKyakusou"
        ,name       : "asOnChangeKigyo_Kyakusou"
        ,url        : "../tarc10/kensakuAjax_selectboxKyakusou.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asOnChangeKigyo_Kyakusou_success
        ,error      : asOnChangeKigyo_Kyakusou_error
        ,complete   : asOnChangeKigyo_Kyakusou_complete
    });
}
function asOnChangeKigyo_Kyakusou_success(responseText, textStatus, jqXHR) {
    switch ($("#hidKyakusouSelectResult").val() - 0) {
    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        <%'客層セレクトを表示 '%>
        var xShuturyokuPatternShiteiMethod = $("input[name=rdoShuturyokuPattern]:checked").val()-0;
        if(xShuturyokuPatternShiteiMethod == <%cwStr(P_CON_KYAKUSOU_BETU)%>){
            $("#divKyakusou").show();
        }else{
            $("#divKyakusou").hide();
        }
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
function asOnChangeKigyo_Kyakusou_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asOnChangeKigyo_Kyakusou_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}

<%
'************************************************************************************
'*  JS関数名    : asOnChangeKigyo_ReferLimitDate
'*  機能概要    : 企業変更時の処理
'*  引数        : 無し
'*  備考        : 参照期間取得
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asOnChangeKigyo_ReferLimitDate() {
    <%' idRuleInfomationへのAjax呼出 %>
    var xDataMap = {
        strLogName		              : "<%cwStr(agstrLogName) %>"
		, lngKigyoCd	              : $("#idKigyoSelector").val()
		, strWorkCreateDate_LimitDate : "<% cwStr(apstrWorkCreateDate_LimitDate) %>"
        , strDefDate	              : "<% cwStr(apstrDefDate) %>"
    }
    <%' 時間Divをクリア '%>
    $("#divSanshou").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector    : "#divSanshou"
        ,name       : "asOnChangeKigyo_ReferLimitDate"
        ,url        : "../tarc10/kensakuAjax_ReferLimitDate.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asOnChangeKigyo_ReferLimitDate_success
        ,error      : asOnChangeKigyo_ReferLimitDate_error
        ,complete   : asOnChangeKigyo_ReferLimitDate_complete
    });
}
function asOnChangeKigyo_ReferLimitDate_success(responseText, textStatus, jqXHR) {
    switch ($("#hidReferLimitDateResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'参照期間を表示 '%>
            $("#divSanshou").show();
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
function asOnChangeKigyo_ReferLimitDate_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
    }
function asOnChangeKigyo_ReferLimitDate_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}

<%
'************************************************************************************
'*  JS関数名    : asCtrl_PageMoveBtnDisplay
'*  機能概要    : 明細部のページ遷移ボタンの表示制御を行う
'*  引数        : 無し
'*  備考        : 明細部のセレクトボックスの選択Indexで判断する
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asCtrl_PageMoveBtnDisplay() {   
    <%'非表示にする' %>
    $("#btnPrevData").hide();
    $("#btnNextData").hide();
    
    <%'前のデータボタン' %>
    if($("#SelMeisai").prop("selectedIndex") > 0){
        $("#btnPrevData").show();
    }
    <%'次のデータボタン' %>
    if($("#SelMeisai").prop("selectedIndex") < $('#SelMeisai option').length-1){
        $("#btnNextData").show();
    } 
}

<%
'************************************************************************************
'*  JS関数名    : asOnclick_PageMoveBtn
'*  機能概要    : 明細部のページ遷移
'*  引数        : vObj_Id : イベント発生元オブジェクトID
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asOnclick_PageMoveBtn(vObj_Id) {
    var xMeisaiListFlg = ($("#SelMeisai").length==1);    //明細リスト存在フラグ
    var xMeisaiListLastIdx;                              //明細リストの最終Index
    var xIdx;
        
    if (xMeisaiListFlg){
        xMeisaiListLastIdx = $('#SelMeisai option').length-1;
    }
    
    switch(vObj_Id){
        case "btnPrevData":
            <%'前のデータボタン' %>
            if (xMeisaiListFlg){
                <%'明細リスト存在時' %>
                if($("#SelMeisai").prop("selectedIndex") > 0){
                    xIdx = $("#SelMeisai").prop("selectedIndex") - 1;
                    $("#SelMeisai").prop("selectedIndex", xIdx);
                    $("#SelMeisai").trigger("change");
                }
            }
            break;
        case "btnNextData":
            <%'次のデータボタン' %>
            if (xMeisaiListFlg){
                <%'明細リスト存在時' %>
                if($("#SelMeisai").prop("selectedIndex") < xMeisaiListLastIdx){
                    xIdx = $("#SelMeisai").prop("selectedIndex") + 1;
                    $("#SelMeisai").prop("selectedIndex", xIdx);
                    $("#SelMeisai").trigger("change");
                }
            }
            break;
    }
}

<%
'************************************************************************************
'*  JS関数名    : asblockLink
'*  機能概要    : 移動先を数値で取得し、スムーススクロール
'*  引数        : vIdx : インデックス
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asblockLink(vIdx) {
      
    //移動先を数値で取得
    var position = $("#idLinkForBlockTop"+vIdx).offset().top - 100;
   
    //スムーススクロール
    $("html,body").animate({scrollTop:position});
}

<%
'************************************************************************************
'*  JS関数名    : asjTaisyobiChk
'*  機能概要    : 入力チェック(対象期間範囲)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asjTaisyobiChk(){
    //ブランクチェック
    <%	Call csFuncIsBlank %>
    // 数値チェック
    <%  Call csFuncIsNumeric %>

        var jHani;
	
    jHani = $("input[name=rdoDateKikan]:checked").val();
    jYMD  = $("input[name=rdoDateJyoken]:checked").val();
	
    //年(FROM)の入力チェック(ﾌﾞﾗﾝｸ、数値)
    if (!csFuncIsBlank(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
    if (!csFuncIsNumeric(frmKensaku.selFromYear, '対象年(FROM)')){ return false; }
	
    if(jHani == "2"){
        //年(TO)の入力チェック(ﾌﾞﾗﾝｸ、数値/範囲指定の場合のみ)
        if (!csFuncIsBlank(frmKensaku.selToYear, '対象年(TO)')){ return false; }
        if (!csFuncIsNumeric(frmKensaku.selToYear, '対象年(TO)')){ return false; }
    }
	
    if (jYMD == 1){
        //年
        //対象年(From,To)大小比較チェック(範囲指定の場合のみ)
        if(jHani == "2"){
            if (frmKensaku.selFromYear.value > frmKensaku.selToYear.value){
                // 「年の範囲指定が間違っています」
                frmKensaku.selFromYear.focus();
                alert(cfReplaceMessage(MSG_ERR002_1, '年'));
                return false;
            }
        }
		
        //月(範囲指定の場合のみ)	
    }else if (jYMD == 2){
        if(jHani == "2"){
            if (frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value > frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value) {
                // 「月の範囲指定が間違っています」
                frmKensaku.selFromYear.focus();
                alert(cfReplaceMessage(MSG_ERR002_1, '月'));
                return false;
            }
        }
		
        //日	
    }else{
        //対象年月日(From,To)妥当チェック
        <% csChkDate "frmKensaku.selFromYear", "frmKensaku.selFromMonth", "frmKensaku.selFromDay" %>
		
        // Toのチェック、大小比較は範囲指定時のみ
		if(jHani == "2"){
		    <% csChkDate "frmKensaku.selToYear", "frmKensaku.selToMonth", "frmKensaku.selToDay" %>
			
		    //対象年月日(From,To)大小比較チェック
			var dayF
		    var dayT
			
		    dayF = frmKensaku.selFromYear.value + "/" + frmKensaku.selFromMonth.value + "/" + frmKensaku.selFromDay.value;
		    dayT = frmKensaku.selToYear.value + "/" + frmKensaku.selToMonth.value + "/" + frmKensaku.selToDay.value;
		    if(dayF > dayT){
		        // 「日付の範囲指定が間違っています」
		        frmKensaku.selFromYear.focus();
		        alert(cfReplaceMessage(MSG_ERR002_1, '日付'));
		        return false;
		    }
		}
    }
    return true;
}

<%
'************************************************************************************
'*  JS関数名    : asjMultiListNoSelectChk
'*  機能概要    : ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽ未選択ﾁｪｯｸ
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asjMultiListNoSelectChk(){

    var jTani = $("input[name=rdoShuturyokuKbn]:checked").val();
    var jMeisaiList;
    var jErrStr;
		
    if(jTani == <%cwStr(P_CON_CHIKU)%>){
        jMeisaiList = asjGetMultipleValue(frmKensaku.selChikuList);
        jErrStr = "地区名称"
    }
		
    if(jTani == <%cwStr(P_CON_GYOTAI)%>){
        jMeisaiList = asjGetMultipleValue(frmKensaku.selGyotaiList);
        jErrStr = "業態名称"
    }
		
    if(jTani == <%cwStr(P_CON_TENPO)%>){
        jMeisaiList = asjGetMultipleValue(frmKensaku.selTenpoList);
        jErrStr = "店舗名"
    }
			
    if (jMeisaiList == ""){
        alert(cfReplaceMessage(MSG_ERR001, jErrStr));
        return false;
    }
	
    // ﾁｪｯｸOK
    return true;
}

<%
'************************************************************************************
'*  JS関数名    : asjGetMultipleValue
'*  機能概要    : ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽからの選択値取得
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
function asjGetMultipleValue(vObject){
    var jLength = vObject.length;
    var jValueTxt = '';

    if (jLength > 0){
        if (vObject[0].selected == true){
            //選択無しが一つでもあれば、0を返す
            return '0';
        }
	
        for (var jIdx=0; jIdx < jLength; jIdx++){
	
            if (vObject[jIdx].selected == true){
                //選択されている
                if (jValueTxt == ''){
                    jValueTxt = jValueTxt + vObject[jIdx].value;
                } else {
                    jValueTxt = jValueTxt + ',' + vObject[jIdx].value;
                }
            }
        }
    }else{
        jValueTxt = vObject.value;
    }
    return jValueTxt;
}

// -->
</script>
<%
End Sub
%>
