<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("strTenpoCdCsv", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    End If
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
var apFileDLParameter;
var apHacchuDateFrom;
var apHacchuDateTo;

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
    apFileDLParameter = cfCreateParameterObj("frmFileDownload");
    <%'DateObj取得'%>
    apHacchuDateFrom = cfCreateDateObj("dateHacchuDateFrom", "発注日(From)");
    apHacchuDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apHacchuDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apHacchuDateTo = cfCreateDateObj("dateHacchuDateTo", "発注日(To)");
    apHacchuDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apHacchuDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    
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
        case "imgHacchuDateFrom_Calender":  <%' 『発注日(From)』（カレンダー） '%>
            apHacchuDateFrom.showCalendar();
            break;
        case "imgHacchuDateTo_Calender":    <%' 『発注日(To)』（カレンダー） '%>
            apHacchuDateTo.showCalendar();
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
    $(document).on("click", "#idHacchuDateShiteiMethod input[name=lngHacchuDateShiteiMethod]", asChangeHacchuDateShiteiMethod);
    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateHacchuDateFrom_Y, #dateHacchuDateFrom_M, #dateHacchuDateFrom_D", apHacchuDateFrom.setWeekName);
    $(document).on("change", "#dateHacchuDateTo_Y, #dateHacchuDateTo_M, #dateHacchuDateTo_D", apHacchuDateTo.setWeekName);
    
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
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    <%'表示制御 '%>
    asChangeHacchuDateShiteiMethod();
    apHacchuDateFrom.setWeekName();
    apHacchuDateTo.setWeekName();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        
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
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
%>
function afValidateInput(){

    var $xFromY = $("#dateHacchuDateFrom_Y");
    var $xFromM = $("#dateHacchuDateFrom_M");
    var $xFromD = $("#dateHacchuDateFrom_D");
    var $xToY = $("#dateHacchuDateTo_Y");
    var $xToM = $("#dateHacchuDateTo_M");
    var $xToD = $("#dateHacchuDateTo_D");

    <%'発注日(From)：日付妥当性チェック '%>
    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
    }
    
    <%'発注日(To)：日付妥当性チェック・大小チェック '%>
    var xMethod = $("#idHacchuDateShiteiMethod input[name=lngHacchuDateShiteiMethod]:checked").val();
    switch(xMethod) {
    case "<% cwStr(P_CON_HACCHU_DATE_SHITEI_METHOD_HANNI) %>":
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
        break;
    }

    <%'店舗名：未選択チェック '%>
    <% If Not apblnIsTenpo Then %>
        if( $("#strTenpoCdCsv").val() == null ){
            alert("店舗を選択してください");
            return false;
        }
    <% End If %>
    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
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
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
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
'*  JS関数名    : asChangeHacchuDateShiteiMethod
'*  機能概要    : 発注日・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
%>
function asChangeHacchuDateShiteiMethod() {
    var xHacchuDateShiteiMethod = $("#idHacchuDateShiteiMethod input[name=lngHacchuDateShiteiMethod]:checked").val();
    switch (xHacchuDateShiteiMethod) {
    case "<% cwStr(P_CON_HACCHU_DATE_SHITEI_METHOD_TANJITSU) %>":
        //単日指定
        $("[name=dateHacchuDateTo]").prop("disabled", true).addClass("txtDisabled");
        $("img[name=imgHacchuDateTo_Calender").attr("src","<% cwStr(G_CON_IMG_CALENDER_DIS) %>").prop("disabled", true).removeClass("img_button point")
        break;
    case "<% cwStr(P_CON_HACCHU_DATE_SHITEI_METHOD_HANNI) %>":
        //範囲指定
        $("[name=dateHacchuDateTo]").prop("disabled", false).removeClass("txtDisabled");
        $("img[name=imgHacchuDateTo_Calender").attr("src","<% cwStr(G_CON_IMG_CALENDER) %>").prop("disabled", false).addClass("img_button point")
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["strWeekName_HacchuDateFrom"] = afAjaxSearch_EscapeSJIS($("#dateHacchuDateFrom_W").html());
    xDataMap["strWeekName_HacchuDateTo"] = afAjaxSearch_EscapeSJIS($("#dateHacchuDateTo_W").html());
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../thf440/kensakuLoad_meisai.asp"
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
        apMeisaiParameter.addFormDefById("lngCurrentPage");
        apMeisaiParameter.addFormDefById("lngMeisaiDisplayCount");
        apMeisaiParameter.addFormDefById("strWorkCreateDate");
        apMeisaiParameter.addFormDefById("lngRecordCnt");
        apMeisaiParameter.addFormDefById("hidCurrentPage");
        apMeisaiParameter.addFormDefById("hidMaxPage");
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
    case <% cwStr(P_CON_RESULT_CODE_OVER_KENSU) %>:
        <%' 件数超過 '%>
        asShowMessage("<% Response.Write Replace(MSG_INF024,"{0}",P_CON_MAX_RESULT_KENSU) %>");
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
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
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
        ,url        : "../thf440/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asDownloadFile
'*  機能概要    : ダウンロード処理
'*  引数        : vShoriId : 処理ID
'*              : vFileKubun : ファイルの区分値( 0:ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ  1:ｴﾗｰﾌｧｲﾙ)
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.16 新規作成 by 藤本
'************************************************************************
%>
function asDownloadFile(vShoriId,vFileKubun){
    <%' ファイル未存在メッセージ表示領域を非表示 '%>
    asHideMessage_FileChk();

    $("#hidFileDownload_LogName").val($("#strLogName").val());
    $("#hidFileDownload_ShoriID").val(vShoriId);
    $("#hidFileDownload_FileKubun").val(vFileKubun);

    <%' パラメータ取得 '%>
    var xDataMap = apFileDLParameter.getDataMap();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asDownloadFile"
        ,url        : "../thf440/kensakuAjax_downloadFileCheck.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
		    switch (json.lngResultCode) {
		    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                frmFileDownload.submit();
		        break;
		    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
		        <%' データ無し '%>
		        asShowMessage_FileChk("<% Response.Write P_CON_MSG_NO_FILE %>");
		        break;
		    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
		        <%' エラー（リトライ可能） '%>
		        asShowMessage_FileChk("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
		        break;
		    default:
		        <%' エラー '%>
		        asShowMessage_FileChk("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
		        break;
		    }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_FileChk("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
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
// -->
</script>
<%
End Sub
%>
