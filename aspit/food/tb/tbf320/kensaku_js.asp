<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If aplngFcMode = G_CON_FC_MODE_SEE Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", agblnDebugMode)
    Else
    '処理1-0
        Call asIncludeKigyoSelectHeader_Param("lngKigyo", agblnDebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call asIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
        Call asIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    End If
    Call csIncludeBushoSelectHeader_Param("lngBusho", agblnDebugMode)
    Call csIncludeJugyoinSearchHeader_Param(False, agblnDebugMode, True, False)      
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

var apSetTimeout;
var apCurrentSecond;

var apPopupWindow;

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
    apKensakuParameter.addCookieDef("rdoSortKbn");
    apMeisaiParameter = cfCreateParameterObj();
    
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $("img.img_button").live("click", function() {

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
        case "imgCmdPopKintaiMaster":    <%'『勤怠基本マスタへ』（コマンド） '%>
            asPopKintaiMaster();
            break;
        case "imgCmdPopStaffMaster":    <%'『勤怠基本マスタへ』（コマンド） '%>
            asPopStaffMaster();
            break;
        case "imgCmdReCalcJinkenhi":    <%'『人件費のみ再計算』（コマンド）'%>
            <%'入力チェック '%>
            if (!afChkSelectMeisai()) {
                alert("再計算対象データが選択されていません");
                break;
            }
            <%'再計算実行'%>
            asExecuteReCalc(<% cwStr(P_CON_MODE_RECALC_JINKENHI) %>);
            break;
        case "imgCmdReCalcKotsuhi":     <%'『交通費のみ再計算』（コマンド）'%>
            <%'入力チェック '%>
            if (!afChkSelectMeisai()) {
                alert("再計算対象データが選択されていません");
                break;
            }
            <%'再計算実行'%>
            asExecuteReCalc(<% cwStr(P_CON_MODE_RECALC_KOUTSUHI) %>);
            break;
        case "imgCmdReCalcAll":         <%'『全て再計算』（コマンド）'%>
            <%'入力チェック '%>
            if (!afChkSelectMeisai()) {
                alert("再計算対象データが選択されていません");
                break;
            }
            <%'再計算実行'%>
            asExecuteReCalc(<% cwStr(P_CON_MODE_RECALC_ALL) %>);
            break;
        case "imgCmdReCalcRireki":    <%'『再計算実行履歴』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'レイヤ表示 '%>
            asOpenPopupReCalcRirekiLayer(true);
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

    <%'企業セレクト変更時処理'%>
    $("#lngKigyo").live("change", function() {
	    if($("#idKintaiLinkageFlg").val() == "True"){
	        asChangeKigyoSelect();       
	    }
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
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
        $("#lblStaffName").html("");
        $("#lngBusho").prop("selectedIndex",0);
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("#rdoSortKbn_" + csLoadCookie("rdoSortKbn", <% cwStr(P_CON_SORT_TENPO_BUSHO_STAFF) %>)).attr("checked",true);


    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdInsert]").show();
        $("img[name=imgCmdReCalcRireki]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function afValidateInput(){

    <% '従業員区分チェック'%>
    if ($("#lngStaffCode").val() == "") {
        if ($("input[name=rdoStaffKbn]:checked").val() == "<% cwStr(P_CON_KBN_STAFF_ALL) %>") {
            if($("#idShimebi_Shain").val() != 99 || $("#idShimebi_PA").val() != 99) {
                if($("#idGatsudoFlg_Shain").val() != $("#idGatsudoFlg_PA").val() || $("#idShimebi_Shain").val() != $("#idShimebi_PA").val()) {
                    alert("社員とPAの締設定が異なります\n社員かPAかいずれかを選択してください");
                    return false;
                }
            }
        }
    }


    <% '企業セレクトチェック（ジー機能のみ）'%>
    <% If aplngFcMode = G_CON_FC_MODE_SEE Then%>
        if ($("#lngKigyo").val() == 0) {
            alert("企業を選択してください。");
            csFocus($("#lngKigyo"));
            return false;
        }
    <% End If %>

    <% '店舗セレクトチェック'%>
    if ($("#lngTenpo").val() == null) {
        alert("店舗を選択してください。");
        csFocus($("#lngTenpo"));
        return false;
    }

    <% '部署セレクトチェック'%>
    if ($("#lngBusho").val() == null) {
        alert("部署を選択してください。");
        csFocus($("#lngBusho"));
        return false;
    }


    <% '従業員チェック'%>
    if ($("#lngStaffCode").val() == "") {
        $("#lblStaffName").text("");
    }


    <%'各セレクト選択名称取得'%>
    $("#idSelectKigyoName").val($("#lngKigyo option:selected").text());
    $("#idSelectTenpoName").val(afSetSelectNameList("lngTenpo", "店舗"));
    $("#idSelectBushoName").val(afSetSelectNameList("lngBusho", "部署"));
    return true;
}

<%'
    '************************************************************************
    '*  JS関数名    : afSetSelectNameList
    '*  機能概要    : セレクトボックス内テキスト取得処理
    '*  引数        : 無し
    '*  備考        : 無し
    '*  更新履歴    : Rev 14.10.22  新規作成 by 末永
    '************************************************************************
    %>
    function afSetSelectNameList(vSelList, vSelName) {
        var xSelectIdList;
        var xCount;
        var xText = "";
        xSelectIdList = $("#" + vSelList).val();
        if (xSelectIdList[0] == "0") {
            xText = "選択無し";
        } else {
            xText = $("#" + vSelList +" [value='" + xSelectIdList[0] + "']").text()

            if (xSelectIdList.length > 1) {
                xCount = xSelectIdList.length - 1;
                xText = xText + "　他" + xCount + vSelName;
            }

        }	
        return xText;
    }

<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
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
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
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
'*  JS関数名    : asChangeKigyoSelect
'*  機能概要    : 企業セレクトの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asChangeKigyoSelect() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {};
    xDataMap["strLogName"] = "<% cwStr(agstrLogName) %>";
    xDataMap["lngFcMode"] = <% cwStr(aplngFcMode) %>;
    xDataMap["lngKigyo"] = $("#lngKigyo").val();
    <%' 明細Divをクリア '%>
    $("#divKintaiInfo").html("");
    csAspitLoad({
        selector   : "#divKintaiInfo"
        ,name       : "asChangeKigyoSelect"
        ,url        : "../tbf320/kensakuLoad_kensaku.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asChangeKigyoSelect_success
        ,error      : asChangeKigyoSelect_error
        ,complete   : asChangeKigyoSelect_complete
    });
}

function asChangeKigyoSelect_success(responseText, textStatus, jqXHR){
    switch ($("#hidChangeKigyoSelectResult").val() - 0) {
    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asHiddenHtml("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asHiddenHtml("<% Response.Write MSG_ERR001 %>");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG) %>:
        <%' エラー '%>
        asHiddenHtml("<% Response.Write MSG_ERR057 %>");
        break;
    }
}

function asChangeKigyoSelect_error(responseText, textStatus, jqXHR){
    <%' ajaxエラー '%>
    asHiddenHtml("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}

function asChangeKigyoSelect_complete(responseText, textStatus, jqXHR){
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asHiddenHtml
'*  機能概要    : エラー時HTML非表示処理
'*  引数        : エラーメッセージ
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asHiddenHtml(vMessage) {
    asShowMessage(vMessage);
    $("#frmKensaku").hide();
    $("#imgBtnSearchLayer").hide();
    $("img[name=imgCmdSearch]").hide();
    $("img[name=imgCmdInsert]").hide();
    $("img[name=imgCmdReCalcRireki]").hide();
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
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
        ,url        : "../tbf320/kensakuLoad_meisai.asp"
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
        apMeisaiParameter.addFormDefById("lngCurrentPage");
        apMeisaiParameter.addFormDefById("hidFcMode");
        apMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
        apMeisaiParameter.addFormDefById("strWorkCreateDate");
        apMeisaiParameter.addFormDefById("lngRecordCnt");
        apMeisaiParameter.addFormDefById("hidCurrentPage");
        apMeisaiParameter.addFormDefById("hidMaxPage");
        apMeisaiParameter.addFormDefById("strSourceId");
        apMeisaiParameter.addFormDefById("lngStaffKbn");
        apMeisaiParameter.addFormDefById("hidStaffCode");
        apMeisaiParameter.addFormDefById("lngSortKbn");
        apMeisaiParameter.addFormDefById("hidGatsudo");
        apMeisaiParameter.addFormDefById("hidGatsudo_Y");
        apMeisaiParameter.addFormDefById("hidGatsudo_M");
        apMeisaiParameter.addFormDefById("hidGatsudoFrom");
        apMeisaiParameter.addFormDefById("hidGatsudoTo");
        apMeisaiParameter.addFormDefById("hidShimebi");
        apMeisaiParameter.addFormDefById("hidGatsudoFlg");
        apMeisaiParameter.addFormDefById("hidKigyoCd");
        apMeisaiParameter.addFormDefById("hidTenpoCd");
        apMeisaiParameter.addFormDefById("hidBushoCd");
        apMeisaiParameter.addFormDefById("blnSelectFlg_OtherPage");
        var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
        for (var xIdx = 1; xIdx < xlngRecordCnt + 1; xIdx++) {
            apMeisaiParameter.addFormDefById("blnSelectFlg_" + xIdx);
            apMeisaiParameter.addFormDefById("lngHyojiJun_" + xIdx);
            apMeisaiParameter.addFormDefById("lngStaffKubun_" + xIdx);
            apMeisaiParameter.addFormDefById("lngStaffCode_" + xIdx);
            apMeisaiParameter.addFormDefById("strStaffName_" + xIdx);
            apMeisaiParameter.addFormDefById("lngKigyoCd_" + xIdx);
            apMeisaiParameter.addFormDefById("lngOwnerKigyoCd_" + xIdx);
            apMeisaiParameter.addFormDefById("lngTenpoCode_" + xIdx);
        }
        asConsoleLog("明細ParameterObjの初期化完了");
        <%If aplngFcMode = G_CON_FC_MODE_NORMAL Then%>
            $("img[name=imgCmdPopKintaiMaster]").show();
            $("img[name=imgCmdPopStaffMaster]").show();
        <%End If%>
        $("img[name=imgCmdReCalcKotsuhi]").show();
        $("img[name=imgCmdReCalcJinkenhi]").show();
        $("img[name=imgCmdReCalcAll]").show();
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        break;
    case <% cwStr(P_CON_RESULT_CODE_NOT_EXIST_STAFF_CODE) %>:
        alert("存在する従業員を選んでください");
        break;
    case <% cwStr(P_CON_RESULT_CODE_GASUTO_ERROR) %>:
        alert($("#hidMeisaiSearchResultMessage").val());
        break;
    case <% cwStr(P_CON_KINTAI_NO_DATA) %>:
        asShowMessage("<% Response.Write Replace(MSG_INF006, "{0}", "勤怠基本") %>");
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write MSG_ERR057 %>");
        break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    if ($("#hidMeisaiSearchResult").val() - 0 == <% cwStr(P_CON_RESULT_CODE_NOT_EXIST_STAFF_CODE) %>) {
        csFocus($("#lngStaffCode"));
    } else if($("#hidMeisaiSearchResult").val() - 0 == <% cwStr(P_CON_RESULT_CODE_GASUTO_ERROR) %>) {
        csFocus($("#dateGatsudo_M"));
    } else { 
        asToggleDivKensaku(false);
    }
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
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
        case "imgReDisplay":
            if (!confirm("現在の選択内容が破棄されますがよろしいですか？")) {
                return false;
            }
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
    xDataMap["idSelect_Common_Mode"] = xDataMap["hidFcMode"];
    xDataMap["lngDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["lngStaffCode"] = xDataMap["hidStaffCode"];
    xDataMap["rdoStaffKbn"] = xDataMap["lngStaffKbn"];
    xDataMap["rdoSortKbn"] = xDataMap["lngSortKbn"];
    if (xDataMap["rdoStaffKbn"] == "<% cwStr(P_CON_KBN_STAFF_SHAIN) %>") {
        xDataMap["idShimebi_Shain"] = xDataMap["hidShimebi"];
        xDataMap["idGatsudoFlg_Shain"] = xDataMap["hidGatsudoFlg"];
    } else {
        xDataMap["idShimebi_PA"] = xDataMap["hidShimebi"];
        xDataMap["idGatsudoFlg_PA"] = xDataMap["hidGatsudoFlg"];
    }
    xDataMap["lngKigyo"] = xDataMap["hidKigyoCd"];
    xDataMap["lngTenpo"] = xDataMap["hidTenpoCd"];
    xDataMap["lngBusho"] = xDataMap["hidBushoCd"];
    xDataMap["dateGatsudo_Y"] = xDataMap["hidGatsudo_Y"];
    xDataMap["dateGatsudo_M"] = xDataMap["hidGatsudo_M"];

    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tbf320/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : afChkSelectMeisai
'*  機能概要    : 再計算押下時入力チェック処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function afChkSelectMeisai() {

    if ($("#blnSelectFlg_OtherPage").val() == "True") {
        return true;
    }

    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    <%'表示ページの選択入力チェック'%>
    for (var xIdx = 1; xIdx < xlngRecordCnt + 1; xIdx++) {
        if ($("#blnSelectFlg_" + xIdx + ":checked").val() == "1") {
            return true;
        }
    }

    return false;
}

<%'
'************************************************************************
'*  JS関数名    : asExecuteReCalc
'*  機能概要    : 再計算実行処理
'*  引数        : vMode
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asExecuteReCalc(vMode) {
    if (!confirm("再計算を実行しますか？")) {
        return false;
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%If aplngFcMode = G_CON_FC_MODE_NORMAL Then%>
        $("img[name=imgCmdPopKintaiMaster]").hide();
    $("img[name=imgCmdPopStaffMaster]").hide();
    <%End If%>
    $("img[name=imgCmdReCalcKotsuhi]").hide();
    $("img[name=imgCmdReCalcJinkenhi]").hide();
    $("img[name=imgCmdReCalcAll]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();

    xDataMap["lngReCalcMode"] = vMode;

    asDebugShowMap(xDataMap, "asExecuteReCalc")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asExecuteReCalc"
        ,url        : "../tbf320/kensakuAjax_recalc.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asExecuteReCalc_success
        ,error      : asExecuteReCalc_error
        ,complete   : asExecuteReCalc_complete
    });

}

function asExecuteReCalc_success(json, textStatus, jqXHR){
    switch (json.lngResultCode) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            asShowMessage(json.strResultMessage);

            break;
        case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
            <%' エラー（リトライ可能） '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
        case <% cwStr(P_CON_RESULT_MULTI_EXECUTE) %>:
            asShowMessage(json.strResultMessage);
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            break;
    }

}

function asExecuteReCalc_error(jqXHR, textStatus, errorThrown){
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(jqXHR.responseText);
    $("#divMeisai").show();
    <%End If%>
}

function asExecuteReCalc_complete(jqXHR, textStatus){
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupReCalcRirekiLayer
'*  機能概要    : 再計算実行履歴レイヤ表示(ajax)
'*  引数        : 初回レイヤ起動フラグ
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>

function asOpenPopupReCalcRirekiLayer(vFirstExeFlg) {
    if ($("#divReCalcRirekiLayer").css("display") == "none" && vFirstExeFlg == false) {
        clearTimeout(apSetTimeout);
        return false;
    }

    if (vFirstExeFlg) {
        <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
        $("#divMain_ReCalcRireki").hide();
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow()

    }
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asOpenPopupReCalcRirekiLayer")
    
    if (vFirstExeFlg) {
        <%' 明細Div・レイヤ明細Divをクリア '%>
        $("#divMeisai_ReCalcRireki").html("");
    }
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_ReCalcRireki"
        ,name       : "asOpenPopupReCalcRirekiLayer"
        ,url        : "../tbf320/kensakuAjax_ReCalcRirekiLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            var xResultCode = $("#hidResultCode_ReCalcRireki").val();
            switch (xResultCode) {
                case "<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>":
                    asInitialize_ReCalcRirekiLayer(false);
                    if ($("#hidReDisplayFlg").val() == "True") {
                        apSetTimeout =  setTimeout(function() {asOpenPopupReCalcRirekiLayer(false);}, 10000);
                    }
                    break;
                case "<% cwStr(G_CON_RESULT_CODE_NO_DATA) %>":
                    asShowMessage_ReCalcRireki("<% Response.Write MSG_INF007 %>");
                    break;
                case "<% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>":
                    <%' エラー（リトライ可能） '%>
                    asShowMessage_ReCalcRireki("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_ReCalcRireki("<% Response.Write MSG_ERR057 %>");
                    break;
            }
            asShowLayer("divReCalcRirekiLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });

}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupKintaiRirekiLayer
'*  機能概要    : 勤怠基本マスタ変更履歴レイヤ表示(ajax)
'*  引数        : vIdx:Index
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
var apResultKintaiRirekiLayer;
function asOpenPopupKintaiRirekiLayer(vIdx) {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>

    $("#divMain_KintaiRireki").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngMeisaiIdx"] = vIdx;
    asDebugShowMap(xDataMap, "asOpenPopupKintaiRirekiLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>

    $("#divMain_KintaiRireki").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_KintaiRireki"
        ,name       : "asOpenPopupKintaiRirekiLayer"
        ,url        : "../tbf320/kensakuAjax_KintaiRirekiLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            var xResult = $("#hidResultCode_Layer").val();
            switch (xResult) {
                case "<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>":
                    asInitialize_KintaiRireki(false);
                    break;
                case "<% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>":
                    <%' エラー（リトライ可能） '%>
                    asShowMessage_KintaiRireki("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_KintaiRireki("<% Response.Write MSG_ERR057 %>");
                    break;
            }
            asShowLayer("divKintaiRirekiLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });


}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupStaffRirekiLayer
'*  機能概要    : 従業員マスタ変更履歴レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
var apResultStaffRirekiLayer;
function asOpenPopupStaffRirekiLayer(vIdx) {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>

    $("#divMain_StaffRireki").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngMeisaiIdx"] = vIdx;
    asDebugShowMap(xDataMap, "asOpenPopupStaffRirekiLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>

    $("#divMain_StaffRireki").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_StaffRireki"
        ,name       : "asOpenPopupStaffRirekiLayer"
        ,url        : "../tbf320/kensakuAjax_StaffRirekiLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            var xResult = $("#hidResultCode_Layer").val();
            switch (xResult) {
                case "<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>":
                    asInitialize_StaffRireki(false);
                    break;
                case "<% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>":
                    <%' エラー（リトライ可能） '%>
                    asShowMessage_StaffRireki("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_StaffRireki("<% Response.Write MSG_ERR057 %>");
                    break;
            }
            asShowLayer("divStaffRirekiLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });

}


<%
'******
'*----- 勤怠基本マスタ変更履歴レイヤのJavascript関数
'******    
%>
<%'
'************************************************************************
'*  JS関数名    : asInitialize_KintaiRireki
'*  機能概要    : 勤怠基本マスタ変更履歴レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asInitialize_KintaiRireki(vResetFlg) {
    <%'フォームコンポーネントの初期化(form.reset()は使えないので手動)'%>

    <%'クッキー値の適用...今回対象無し'%>
    <%'表示制御'%>
    $("#divMain_KintaiRireki").show();
    $("#divMain_StaffRireki").html("");
    $("#idMessageBlock_KintaiRireki").hide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenDetailLayer
'*  機能概要    : マスタ変更履歴詳細レイヤの表示処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asOpenRirekiDetailLayer(vMode) {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#divRirekiDetailLayer").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngMode"] = vMode;
    xDataMap["hidStaffCode"] = $("#hidStaffCode_Layer").val();
    xDataMap["hidStaffName"] = afAjaxSearch_EscapeSJIS($("#hidStaffName_Layer").val());
    xDataMap["hidKigyoCode"] = $("#hidKigyoCode_Layer").val();
    xDataMap["hidTenpoCode"] = $("#hidTenpoCode_Layer").val();
    xDataMap["hidOwnerKigyoCode"] = $("#hidOwnerKigyoCode_Layer").val();
    xDataMap["hidChushutsuKigyoCode"] = $("#hidChushutsuKigyoCode_Layer").val();

    switch(vMode) {
    case <% cwStr(P_CON_MODE_LAYER_KINTAI_KIHON) %>:
        $("#divRirekiDetailLayerTitle").html("勤怠基本マスタ（基本情報）変更履歴詳細");
        break;
    case <% cwStr(P_CON_MODE_LAYER_KINTAI_KOUTSUHI) %>:
        $("#divRirekiDetailLayerTitle").html("勤怠基本マスタ（交通費上限）変更履歴詳細");
        break;
    case <% cwStr(P_CON_MODE_LAYER_KINTAI_COUNT_TANKA) %>:
        $("#divRirekiDetailLayerTitle").html("勤怠基本マスタ（カウント単価設定）変更履歴詳細");
        break;
    case <% cwStr(P_CON_MODE_LAYER_KINTAI_TIME) %>:
        $("#divRirekiDetailLayerTitle").html("勤怠基本マスタ（時間帯設定）変更履歴詳細");
        break;
    case <% cwStr(P_CON_MODE_LAYER_STAFF_KIHON) %>:
        $("#divRirekiDetailLayerTitle").html("従業員マスタ（基本設定）変更履歴詳細");
        break;
    case <% cwStr(P_CON_MODE_LAYER_STAFF_KOUTSUHI) %>:
        $("#divRirekiDetailLayerTitle").html("従業員マスタ（応援交通費）変更履歴詳細");
        break;
    }

    asDebugShowMap(xDataMap, "asOpenRirekiDetailLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>
    $("#spanMessage_RirekiDetail").html("");
    $("#divMain_RirekiDetail").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_RirekiDetail"
        ,name       : "asOpenRirekiDetailLayer"
        ,url        : "../tbf320/kensakuAjax_RirekiDetailLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            var xResult = $("#hidResultCode_RirekiDetailLayer").val();
            switch (xResult) {
                case "<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>":
                    asInitialize_RirekiDetail(false);
                    break;
                case "<% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>":
                    <%' エラー（リトライ可能） '%>
                    asShowMessage_RirekiDetail("<% Response.Write MSG_ERR001 %>");
                    break;
                case "<% cwStr(P_CON_RESULT_NG_FCTENPO_CHANGE) %>":
                    <%' 表示不可 '%>
                    asShowMessage_RirekiDetail("途中でFC店舗設定を変更しているため、変更履歴詳細を表示することはできません");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_RirekiDetail("<% Response.Write MSG_ERR057 %>");
                    break;
            }
            asShowLayerSecond("divRirekiDetailLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            if (vMode < <% cwStr(P_CON_MODE_LAYER_STAFF_KIHON) %> ) {
                asShowMessage_KintaiRireki("<% Response.Write MSG_ERR057 %>");
            } else {        
                asShowMessage_StaffRireki("<% Response.Write MSG_ERR057 %>");
            }
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asInitialize_RirekiDetail
'*  機能概要    : マスタ変更履歴詳細レイヤの表示処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asInitialize_RirekiDetail(vResetFlg) {

    <%'クッキー値の適用...今回対象無し'%>
    <%'表示制御'%>
    $("#divMain_RirekiDetail").show();
    $("#idMessageBlock_RirekiDetail").hide();

}


<%
'******
'*----- 従業員マスタ変更履歴レイヤのJavascript関数
'******    
%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize_StaffRireki
'*  機能概要    : 従業員マスタ変更履歴レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asInitialize_StaffRireki(vResetFlg) {

    <%'クッキー値の適用...今回対象無し'%>
    <%'表示制御'%>
    $("#divMain_StaffRireki").show();
    $("#divMain_KintaiRireki").html("");
    $("#idMessageBlock_StaffRireki").hide();
}


<%
'******
'*----- 違算詳細レイヤのJavascript関数
'******    
%>



<%'
'************************************************************************
'*  JS関数名    : asOpenPopupIsanLayer
'*  機能概要    : 違算詳細レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
var apResultIsanLayer;
function asOpenPopupIsanLayer(vIdx, vMode) {
    if (apSetTimeout != undefined) {
        clearTimeout(apSetTimeout);
    }
    apCurrentSecond = 0;
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>

    $("#divMain_Isan").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngMeisaiIdx"] = vIdx;
    xDataMap["lngShoriMode"] = vMode;
    asDebugShowMap(xDataMap, "asOpenPopupIsanLayer")
    <%' 明細Div・レイヤ明細Divをクリア '%>

    switch(vMode) {
    case <% cwStr(P_CON_KBN_ISAN_SHOZOKU) %>:
        $("#divIsanLayerTitle").html("所属変更詳細");
        break;
    case <% cwStr(P_CON_KBN_ISAN_JINKENHI) %>:
        $("#divIsanLayerTitle").html("人件費違算詳細");
        break;
    case <% cwStr(P_CON_KBN_ISAN_KOUTSUHI) %>:
        $("#divIsanLayerTitle").html("交通費違算詳細");
        break;
    }
    $("#divMain_Isan").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMain_Isan"
        ,name       : "asOpenPopupIsanLayer"
        ,url        : "../tbf320/kensakuAjax_IsanLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            var xResult = $("#hidResultCode").val();
            switch (xResult) {
                case "<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>":
                    asInitialize_Isan(false);
                    <%'ajaxWait画面非表示化'%>
                    afAjaxWaitHide();
                    if (vMode != <% cwStr(P_CON_KBN_ISAN_SHOZOKU) %>) {
                        asCheckReCalc(vIdx, vMode);
                    }
                    break;
                case "<% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>":
                    <%' エラー（リトライ可能） '%>
                    asShowMessage_Isan("<% Response.Write MSG_ERR001 %>");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage_Isan("<% Response.Write MSG_ERR057 %>");
                    break;
            }
            asShowLayer("divIsanLayer");
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });

}

<%'
'************************************************************************
'*  JS関数名    : asCheckReCalc
'*  機能概要    : 違算詳細レイヤ再計算処理完了チェック(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asCheckReCalc(vIdx, vMode) {
    <%'明細Div・レイヤ明細Div・コマンドボタンを非表示'%>
    $("#imgAjaxWait_IsanLayer").show();

    $("#idCommonMessageBlock_IsanLayer").hide();
    $("#divReCalcResult").hide();
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngMeisaiIdx"] = vIdx;
    xDataMap["lngShoriMode"] = vMode;
    xDataMap["blnShoriCheck"] = "1";
    asDebugShowMap(xDataMap, "asCheckReCalc")
    <%' 明細Div・レイヤ明細Divをクリア '%>

    $("#divReCalcResult").html("");

    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divReCalcResult"
        ,name       : "asCheckReCalc"
        ,url        : "../tbf320/kensakuAjax_IsanLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            var xResult = $("#hidResultCode").val();
            switch (xResult) {
                case "<% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>":
                    $("#divReCalcResult").show();
                    asAjaxWaitHide_IsanLayer();
                    break;
                case undefined:
                    <%' 再計算完了前にレイヤを閉じた場合'%>
                    break;
                case "<% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>":
                    <%' エラー（リトライ可能） '%>
                    asShowMessage("<% Response.Write MSG_ERR001 %>");
                    cfClosePopup();
                    asAjaxWaitHide_IsanLayer();
                    break;
                case "<% cwStr(P_CON_RESULT_MISHORI) %>":
                    var xSecond = 30;
                    apCurrentSecond++;
                    if (apCurrentSecond < xSecond) {
                        apSetTimeout =  setTimeout(function() {asCheckReCalc(vIdx, vMode);}, 1000);
                    } else {
                        <%' エラー '%>
                        asShowMessage("<% Response.Write MSG_ERR001 %>");
                        cfClosePopup();
                        asAjaxWaitHide_IsanLayer();
                    }
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage("<% Response.Write MSG_ERR057 %>");
                    cfClosePopup();
                    asAjaxWaitHide_IsanLayer();
                    break;
            }

        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            cfClosePopup();
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
            asAjaxWaitHide_IsanLayer();
            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理

        }
    });


}


<%'
'************************************************************************
'*  JS関数名    : asAjaxWaitHide_IsanLayer
'*  機能概要    : ajaxWait画像の非表示(違算レイヤ用)
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asAjaxWaitHide_IsanLayer() {
    $("#imgAjaxWait_IsanLayer").hide();
    $("#idAjaxWaitBlock_IsanLayer").hide();
}



<%'
'************************************************************************
'*  JS関数名    : asInitialize_Isan
'*  機能概要    : 違算詳細レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asInitialize_Isan(vResetFlg) {

    <%'クッキー値の適用...今回対象無し'%>
    <%'表示制御'%>
    $("#divReCalcResult").show();
    $("#divMain_Isan").show();
    $("#idMessageBlock_Isan").hide();
}


<%
'******
'*----- 再実行履歴レイヤのJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asInitialize_ReCalcRirekiLayer
'*  機能概要    : 再実行履歴レイヤの表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asInitialize_ReCalcRirekiLayer(vResetFlg) {

    <%'クッキー値の適用...今回対象無し'%>
    <%'表示制御'%>
    $("#divMain_ReCalcRireki").show();
    $("#idMessageBlock_ReCalcRireki").hide();
}

<%'
'************************************************************************
'*  JS関数名    : asDownloadFile
'*  機能概要    : ファイルのダウンロード処理
'*  引数        : vID:処理ID
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asDownloadFile(vID) {
    frmDownload.hidlngID.value = vID;
    frmDownload.submit();
}


<%
'******
'*----- レイヤ表示関連のJavascript関数
'******
%>





<%'
'************************************************************************
'*  JS関数名    : asShowMessage_ReCalcRireki
'*  機能概要    : 指定メッセージを表示する(再実行履歴レイヤ)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asShowMessage_ReCalcRireki(vMessage) {
    $("#spanMessage_ReCalcRireki").html(vMessage);
    $("#idMessageBlock_ReCalcRireki").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_KintaiRireki
'*  機能概要    : 指定メッセージを表示する(勤怠基本マスタ変更履歴レイヤ)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asShowMessage_KintaiRireki(vMessage) {
    $("#spanMessage_KintaiRireki").html(vMessage);
    $("#idMessageBlock_KintaiRireki").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_StaffRireki
'*  機能概要    : 指定メッセージを表示する(従業員マスタ変更履歴レイヤ)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asShowMessage_StaffRireki(vMessage) {
    $("#spanMessage_StaffRireki").html(vMessage);
    $("#idMessageBlock_StaffRireki").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Isan
'*  機能概要    : 指定メッセージを表示する(違算詳細レイヤ)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asShowMessage_Isan(vMessage) {
    $("#spanMessage_Isan").html(vMessage);
    $("#idMessageBlock_Isan").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_RirekiDetail
'*  機能概要    : 指定メッセージを表示する(従業員マスタ変更履歴レイヤ)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asShowMessage_RirekiDetail(vMessage) {
    $("#spanMessage_RirekiDetail").html(vMessage);
    $("#idMessageBlock_RirekiDetail").show();
    afAjaxWaitHide();
}


<%'
'************************************************************************
'*  JS関数名    : asPopKintaiMaster
'*  機能概要    : 勤怠基本マスタをポップアップ表示する
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asPopKintaiMaster(){

    if (apPopupWindow != null && !apPopupWindow.closed) {
        apPopupWindow.close();
    }
    apPopupWindow
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTMF590"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");

    document.formSubmitTMF590.submit();

}

<%'
'************************************************************************
'*  JS関数名    : asPopStaffMaster
'*  機能概要    : 従業員マスタをポップアップ表示する
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************
%>
function asPopStaffMaster(){

    if (apPopupWindow != null && !apPopupWindow.closed) {
        apPopupWindow.close();
    }
    apPopupWindow
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTMF610"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");

    document.formSubmitTMF610.submit();

}


// -->
</script>
<%
End Sub
%>
