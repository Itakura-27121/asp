<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 仕入先グループマスタ遷移対応、仕入先グループセレクト追加対応、部門選択対応 by 吉村
'*              : Rev 17.1.26  No.16_084 発注分類初期値の優先順位変更(s-580) by 藤本
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No20 by 吉村
'************************************************************************
    
    '--------------------------------------------------
    ' 明細画面JS関数
    ' (必要な関数を追加・削除してください)
    '--------------------------------------------------
    If apblnBumonIsEditable Then
        '部門セレクトを利用
        Call csIncludeBumonSelectHeader_Param("lngBumon", apblnConst_DebugMode)
    End If
    '仕入先セレクトボックスを利用
    Call csIncludeShiiresaki_thf020_SelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
    '仕入先検索レイヤーを利用
    Call csIncludeShiiresaki_thf020_SearchHeader_Param(False, apblnConst_DebugMode)
    '配送パターンセレクトボックスを利用
    Call csIncludeHaisouPatternSelectHeader_Param("idHaisoPatternSelector", apblnConst_DebugMode)
    If apblnShowHacchuShiiresakiGroup Then
        '発注用仕入先グループセレクトを利用
        Call csIncludeHacchuShiiresakiGroupSelectHeader_Param("lngHacchuShiiresakiGroup", apblnConst_DebugMode)
    End If
%>

<script type="text/javascript">
<!--
var apBumonPrevValue;
var PROCID = "<% cwStr(SESSION("PROCID")) %>";
var apstrLogName = "<% cwStr(apstrLogName) %>";
var apstrHachubiChangeTime = "<% cwStr(apstrHachubiChangeTime) %>";
var apintReqTenpoCd = <% cwStr(apintReqTenpoCd) %>;
var apintReqBumonCd = <% cwStr(apintReqBumonCd) %>;
var apintReqZenBumonFlag = <% cwStr(apintReqZenBumonFlag) %>;
var apstrReqHatchuSoteibi = "<% cwStr(apstrReqHatchuSoteibi) %>";
var apblnShowTuikaHaisouDesc = <% cwStr(cfIIf(apblnShowTuikaHaisouDesc, 1, 0)) %>;
var apSearchedParameters = {};

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

$(function(){   
    //---------------------------------------------------
    // 画像ボタン押下イベントに処理をバインド
    //---------------------------------------------------
    $(".img_button").live("click", function(){
        
        // 全画像ボタンをdisabled化
        $(".img_button").attr("disabled", "true");
        
        // name属性からどの画像ボタンが押下されたかを判断
        var xName = $(this).attr("name");
        switch (xName) {
            case "imgCmdSearch":                // 『検索実行』（コマンド）
                asStartMeisaiSearch();
                break;
            case "imgCmdGotoShiiresakiGroupMaster":         // 『仕入先グループマスタ』（コマンド）
                formGotoShiiresakiGroupMaster.submit();
                break;
            case "imgCmdOrderInput":            // 『発注入力』（コマンド）
                asClickOrderInput();
                break;
            case "imgCmdOrderConditionSetting": // 『発注条件設定』（コマンド）
                formGotoOrderConditionSetting.submit();
                break;
            case "imgSearchReset":              //『入力リセット押下』 （検索画面）
                if ($("#divMeisai").css("display") === "block" && apBumonPrevValue != $("#lngBumon_InitValue").val()) {
                    if (!confirm("検索条件をリセットしてよろしいですか？\n※明細一覧はクリアされます。")) {
                        break;
                    }
                    $("#imgCmdOrderInput").hide();
                    $("#divNyuryokuBtn").hide();
                    $("#divMeisai").hide();
                }
                asInitialize(true);
                break;
        }
        // 全画像ボタンのDisabled解除
        $(".img_button").removeAttr("disabled");
        
    });
    <%'部門選択変更時処理'%>
    apBumonPrevValue = $("#lngBumon_InitValue").val();
    $("#lngBumon").focus(function(){apBumonPrevValue = $("#lngBumon").val();});
    $("#lngBumon").change(function(){
        if(apBumonPrevValue != $("#lngBumon").val()){
            if ($("#divMeisai").css("display") === "block") {
                var xPrevValue = apBumonPrevValue;
                if (confirm("※部門を変更する場合、再度検索実行からやり直してください。\n部門を変更しますか？（明細一覧はクリアされます）")) {
                    $("#imgCmdOrderInput").hide();
                    $("#divNyuryokuBtn").hide();
                    $("#divMeisai").hide();
                    <%'部門が変更された場合に立てるフラグを設定'%>
                    $("#hidBumonCDChangedFlg").val("1");
                    <%'部門が変更された場合、一緒に引き継いでいる発注分類CDもクリアする '%>
                    $("#hidHatchuBunruiCD").val("");
                } else {
                    setTimeout(function(){$("#lngBumon").val(xPrevValue);apBumonPrevValue = xPrevValue;}, 10);
                }
            }else{
                <%'部門が変更された場合に立てるフラグを設定'%>
                $("#hidBumonCDChangedFlg").val("1");
                <%'部門が変更された場合、一緒に引き継いでいる発注分類CDもクリアする '%>
                $("#hidHatchuBunruiCD").val("");
            }
        }
    });
    <%'検索ボタンクリック処理（タブレット・スマートフォン用）'%>
    $("#idSearchButton").click(asStartMeisaiSearch);
    
    <%'表示初期化処理 '%>
    asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>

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
'*  備考        : asReset、asGetCookieの廃止を伴う
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    if (csLoadCookie("chkMeisaiSyokiHyoji", "false") == "true") {
        $("#chkMeisaiSyokiHyoji").attr("checked", true);
    }
    
    <%'表示制御 '%>
    afGetYoubi();
    
    if (vResetFlg) {
        asToggleDivKensaku(true);
    } else {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdGotoShiiresakiGroupMaster]").show();
        <%If apblnShowCmdOrderConditionSetting Then %>
        $("img[name=imgCmdOrderConditionSetting]").show();
        <%End If%>
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
        
        <% If Not cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        <%'一番上にScroll '%>
        scrollTo(0,1);
        <% End If %>
        
        <%'検索部表示、または初期検索'%>
        <% If aplngInitialSearchMode = P_CON_INITIAL_SEARCH_MODE_FROM_THF020 Then '発注入力からの戻り遷移時 %>
        asFromTHF020_MeisaiSearch();
        <% Else %>
        asToggleDivKensaku(true);
        if (!$("#chkMeisaiSyokiHyoji").attr("checked")) {
            var xWaitCounter = 0;
            var xStartSearch = function () {
                if ($("#idShiiresakiSelector").length > 0 && $("#idShiiresakiSelector option").length > 0 && $("#idHaisoPatternSelector").length > 0 && $("#idHaisoPatternSelector option").length > 0) {
                    asStartMeisaiSearch();
                } else {
                    if (xWaitCounter < 100) {
                        xWaitCounter++;
                        setTimeout(xStartSearch, 100);
                    } else {
                        afShowMessage("<%= MSG_ERR057%>"); <%'10秒待ってダメならシステムエラー'%>
                        afAjaxWaitHide();
                    }
                }
            };
            xStartSearch();
        }
        <% End If %>
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 実装の修正 by 吉村
'************************************************************************
%>
function asChangeKensakuDisplay() {
    asToggleDivKensaku($("#divKensaku").css("display") !== "block");
}
<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
<%
'************************************************************************
'*  JS関数名    : disabledSwitch
'*  機能概要    : 検索部矢印押下時
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 実装の修正 by 吉村
'************************************************************************
%>
function disabledSwitch() {
    asToggleDivKensaku($("#divKensakuInput").css("display") !== "block");
}   
<%End If %>
<%'
'************************************************************************
'*  JS関数名    : asToggleDivKensaku
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 旧：asSetKensakuDisplay
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 実装の修正 by 吉村
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No20 by 吉村
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更'%>
    $("#idSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                       .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                       .attr("src",  (vFlg ? "<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH%>" : "<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH%>"));
    <%  If apblnShowHacchuShiiresakiGroup Then %>
    $("#divMeisaiPageButtons").css("margin-left", "10px").css("top", vFlg ? "380px" : "166px");
    $("#divMeisaiHeader").css("margin-left", "10px").css("top", vFlg ? "412px" : "198px");
    $("#divMeisaiMain").css("margin-top", vFlg ? "473px" : "259px");
    <%  Else %>
    $("#divMeisaiPageButtons").css("margin-left", "10px").css("top", vFlg ? "359px" : "166px");
    $("#divMeisaiHeader").css("margin-left", "10px").css("top", vFlg ? "391px" : "198px");
    $("#divMeisaiMain").css("margin-top", vFlg ? "452px" : "259px");
    <%  End If %>
    <% Else %>
    $("#divKensakuInput").toggle(vFlg);
    <%'▼の向きを変更'%>
    $("#fontYajirushi").css("-webkit-transform", (vFlg ? "rotate(0deg)" : "rotate(-90deg)"));
    <% End If %>
    
}
<%
'************************************************************************
'*  JS関数名    : afGetYoubi
'*  機能概要    : 基点日の曜日名表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 実装の修正 by 吉村
'************************************************************************
%>
function afGetYoubi(){
    cfSetWeekdayName_ById("idKitenYear", "idKitenMonth", "idKitenDay", "idKitenYoubi");
}

<%
'************************************************************************
'*  JS関数名    : asStartMeisaiSearch
'*  機能概要    : 検索開始処理
'*  引数        : 無し
'*  備考        : asCheckInput、asjSetCookieの廃止を伴う
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
%>
function asStartMeisaiSearch() {
    <%'入力チェック'%>
    <%'・基点日…日付妥当性チェック'%>
    if (!cfValidateIsDate_ById("idKitenYear", "idKitenMonth", "idKitenDay")) {
        return;
    }
    <%'・部門…必須チェック'%>
    if ($("#lngBumon option").length > 1) {
        if ($("#lngBumon").val() == 0) {
            alert(cfReplaceMessage(MSG_ERR001, "部門"));
            csFocus($("#lngBumon"));
            return;
        }
    }
    
    <%'一番上にScroll'%>
    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    $(window).scrollTop(0);
    <% Else %>
    scrollTo(0,1);
    <% End If %>
    
    <%'クッキー値保存'%>
    <%'・明細初期表示区分'%>
    csSaveCookie("chkMeisaiSyokiHyoji", $("#chkMeisaiSyokiHyoji").attr("checked"));
    <%'・表示件数（タブレット・スマートフォンのみ）'%>
    <% If Not cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    csSaveCookie("selMeisai_MaxCount", $("#selMeisai_MaxCount").val());
    <% End If %>
    
    <%'検索実行'%>
    asMeisaiSearch();
}

<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 仕入先グループセレクト追加対応、処理の整理 by 吉村
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Divを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' 検索条件バックアップ用変数の初期化 '%>
    apSearchedParameters = {};
    
    <%'パラメータ取得 '%>
    //・基点日
    apSearchedParameters.strBaseDate = $("#idKitenYear").val() + "/" + $("#idKitenMonth").val() + "/" + $("#idKitenDay").val();
    //・部門CD
    apSearchedParameters.lngBumon = 0;
    <% If apblnBumonIsEditable Then %>
    if ($("#lngBumon").length > 0 && $("#lngBumon option").length > 0) {
        apSearchedParameters.lngBumon = $("#lngBumon").val();
        $("#hidBumonCD").val($("#lngBumon").val());
        $("#hidBumonMeisho").val($("#lngBumon option:selected").text());
    }
    <% End If %>
    //・仕入先グループ
    apSearchedParameters.lngHacchuShiiresakiGroup = "0";
    if ($("#lngHacchuShiiresakiGroup").length > 0 && $("#lngHacchuShiiresakiGroup option").length > 0) {
        apSearchedParameters.lngHacchuShiiresakiGroup = $("#lngHacchuShiiresakiGroup").val();
    }
    //・仕入先CD or 配送部門CD
    apSearchedParameters.strShiiresaki = "0";
    if ($("#idShiiresakiSelector").length > 0 && $("#idShiiresakiSelector option").length > 0) {
        apSearchedParameters.strShiiresaki = $("#idShiiresakiSelector").val();
    }
    //・配送パターンCD
    apSearchedParameters.lngHaisouPatternCd = "";
    if ($("#idHaisoPatternSelector").length > 0 && $("#idHaisoPatternSelector option").length > 0) {
        apSearchedParameters.lngHaisouPatternCd = $("#idHaisoPatternSelector").val();
    }
    //・表示件数
    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    apSearchedParameters.lngDisplayCount = csLoadCookie("selMeisai_MaxCount", 10);
    <% Else %>
    apSearchedParameters.lngDisplayCount = $("#selMeisai_MaxCount").val();
    <% End If %>
    var xDataMap = {
          strLogName                : apstrLogName
        , strHachubiChangeTime      : apstrHachubiChangeTime
        , hidTenpoCD                : apintReqTenpoCd
        , hidBumonCD                : apintReqBumonCd
        , lngBumonCd                : apSearchedParameters.lngBumon
        , lngZenBumonFlag           : apintReqZenBumonFlag
        , strHacchuSouteiDate       : apstrReqHatchuSoteibi
        , strBaseDate               : apSearchedParameters.strBaseDate
        , lngHacchuShiiresakiGroup  : apSearchedParameters.lngHacchuShiiresakiGroup
        , strShiiresaki             : apSearchedParameters.strShiiresaki
        , lngHaisouPatternCd        : apSearchedParameters.lngHaisouPatternCd
        , lngDisplayCount           : apSearchedParameters.lngDisplayCount
        , blnShowTuikaHaisouDesc    : apblnShowTuikaHaisouDesc
    }
    apBumonPrevValue = xDataMap.lngBumonCd;
    
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../thf100/meisaiLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asMeisaiSearch_success(text) {
    switch (text) {
    case 'err': // エラー
        afShowMessage("<%= MSG_ERR057%>");
        break;
    case 'retry_possible': // エラー（リトライ可能）
        afShowMessage("<%= MSG_ERR001%>");
        break;
    case 'data_none':   // 検索データ無し
        afShowMessage("指定条件の発注可能な仕入先がありません。<br>マスタ(店舗仕入先設定等)を再度確認してください");
        break;
    default:    // 正常終了
        // 画面説明ボタンに処理を設定
        $("#imgGazosetsumei").click(function(){
            if ($("#intHachuCommentColDispFlg").val() == 1) {
                $(".clsReportNyuryokut").show();
            } else {
                $(".clsReportNyuryokut").hide();
            }
            $("#idMeisaiReportLayer").html($("#idBackMeisaiReportLayer").html());
            afShowLayer("idReportLayer");
        });
        // 明細Divを表示化
        $("#divMeisai").show();
        
        <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
        $("#imgCmdOrderInput").show();
        //DocumentMode7用の調整
        asAdjustDocumentMode7();
        <% Else %>
        $("#divNyuryokuBtn").css("display", "block");
        <% End If %>
        break;
    }
}
function asMeisaiSearch_error(text) {
    // ajaxエラー
    afShowMessage("<%= MSG_ERR057%>");
    <%If apblnConst_DebugMode Then%>
    // エラー内容をHTML表示
    $("#divMeisai").html(text);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(text) {
    //スクロール時の明細部を隠す
    $("#idHeaderTable").width($(".divMain").width()+10);
    
    // 検索条件入力部非表示化
    asToggleDivKensaku(false);
    // ajaxWait画面非表示化
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asAdjustDocumentMode7
'*  機能概要    : ドキュメントモード7調整
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.3.28  新規作成 by 田坂
'************************************************************************
%>
function asAdjustDocumentMode7() {
    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    //明細部のtbodyのoffsetが表示件数に比例して増えるのをtableのoffset調整で対応(ajax側で対応方法があるかも)
    var jTableOffset = $("#idMeisaiTable").offset();
    var jtbodyOffset = $("#idMeisaitbody").offset();
    $("#idMeisaiTable").offset({
        top:  jTableOffset.top - (jtbodyOffset.top - jTableOffset.top),
        left: jTableOffset.left
    });
    <% End If %>
}
<%
If aplngInitialSearchMode = P_CON_INITIAL_SEARCH_MODE_FROM_THF020 Then
'************************************************************************
'*  JS関数名    : asFromTHF020_MeisaiSearch
'*  機能概要    : 発注入力からの戻り遷移時用の明細表示処理（明細表示部）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.8   No.16_028 スマホ一発発注　他 新規作成 by 吉村
'************************************************************************
%>
function asFromTHF020_MeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("#imgCmdOrderInput").hide();
    $("#divNyuryokuBtn").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    
    <%' パラメータ取得前処理 '%>
    apSearchedParameters = {};
    apSearchedParameters.strBaseDate = "<% cwStr(apPageMoveUtil.GetItem("strBaseDate")) %>";
    apSearchedParameters.lngBumon = <% cwStr(apPageMoveUtil.GetLng("lngBumonCd", apintReqBumonCd)) %>;
    apSearchedParameters.lngHacchuShiiresakiGroup = <% cwStr(apPageMoveUtil.GetLng("lngHacchuShiiresakiGroup", 0)) %>;
    apSearchedParameters.strShiiresaki = "<% cwStr(apPageMoveUtil.GetItem("strShiiresaki")) %>";
    apSearchedParameters.lngHaisouPatternCd = "<% cwStr(apPageMoveUtil.GetItem("lngHaisouPatternCd")) %>";
    apSearchedParameters.lngDisplayCount = <% cwStr(apPageMoveUtil.GetLng("lngDisplayCount", 10)) %>;
    var xlngRcdNumber = <% cwStr(aplngRcdNumber) %>;
    var xlngPageHoukou = <% cwStr(aplngPageHoukou) %>;
    var xstrHachubi = "<% cwStr(apPageMoveUtil.GetItem("strHachubi")) %>";
    var xstrWorkCreateDate = "<% cwStr(apPageMoveUtil.GetItem("strWorkCreateDate")) %>";
    <%'検索条件への設定'%>
    $("#idKitenYear").val(apSearchedParameters.strBaseDate.substr(0, 4));
    $("#idKitenMonth").val(apSearchedParameters.strBaseDate.substr(5, 2));
    $("#idKitenDay").val(apSearchedParameters.strBaseDate.substr(8, 2));
    afGetYoubi();
    $("#hidBumonCD").val(apSearchedParameters.lngBumon);
    var xWaitCounter = 0;
    var xInterVal = 100;
    var xFuncSetBumon = (function() {
        if ($("#lngBumon").length > 0) {
            if ($("#lngBumon option").length > 0) {
                $("#lngBumon").val(apSearchedParameters.lngBumon);
                apBumonPrevValue = apSearchedParameters.lngBumon;
                $("#lngBumon").change();
                $("#hidBumonCD").val($("#lngBumon").val());
                $("#hidBumonMeisho").val($("#lngBumon option:selected").text());
                xFuncSetShiiresakiGroup();
            } else {
                if (xWaitCounter < 100) {
                    xWaitCounter++;
                    setTimeout(xFuncSetBumon, xInterVal);
                } else {
                    afShowMessage("<%= MSG_ERR057%>"); <%'10秒待ってダメならシステムエラー'%>
                    afAjaxWaitHide();
                }
            }
        } else {
            xFuncSetShiiresakiGroup();
        }
    });
    var xFuncSetShiiresakiGroup = (function() {
        if ($("#lngHacchuShiiresakiGroup").length > 0) {
            if ($("#lngHacchuShiiresakiGroup option").length > 0) {
                $("#lngHacchuShiiresakiGroup").val(apSearchedParameters.lngHacchuShiiresakiGroup);
                $("#lngHacchuShiiresakiGroup").change();
                xFuncSetShiiresaki();
            } else {
                if (xWaitCounter < 100) {
                    xWaitCounter++;
                    setTimeout(xFuncSetShiiresaki, xInterVal);
                } else {
                    afShowMessage("<%= MSG_ERR057%>"); <%'10秒待ってダメならシステムエラー'%>
                    afAjaxWaitHide();
                }
            }
        } else {
            xFuncSetShiiresaki();
        }
    });
    var xFuncSetShiiresaki = (function() {
        if ($("#idShiiresakiSelector").length > 0) {
            if ($("#idShiiresakiSelector option").length > 0) {
                $("#idShiiresakiSelector").val(apSearchedParameters.strShiiresaki);
                $("#idShiiresakiSelector").change();
                xFuncSetHaisoPattern();
            } else {
                if (xWaitCounter < 100) {
                    xWaitCounter++;
                    setTimeout(xFuncSetShiiresaki, xInterVal);
                } else {
                    afShowMessage("<%= MSG_ERR057%>"); <%'10秒待ってダメならシステムエラー'%>
                    afAjaxWaitHide();
                }
            }
        } else {
            xFuncSetHaisoPattern();
        }
    });
    var xFuncSetHaisoPattern = (function() {
        if ($("#idHaisoPatternSelector").length > 0) {
            if ($("#idHaisoPatternSelector option").length > 0) {
                $("#idHaisoPatternSelector").val(apSearchedParameters.lngHaisouPatternCd);
                $("#idHaisoPatternSelector").change();
                asConsoleLog("idHaisoPatternSelector->"+apSearchedParameters.lngHaisouPatternCd);
                asConsoleLog("idHaisoPatternSelector.val->"+$("#idHaisoPatternSelector").val());
            } else {
                if (xWaitCounter < 100) {
                    xWaitCounter++;
                    setTimeout(xFuncSetHaisoPattern, xInterVal);
                } else {
                    afShowMessage("<%= MSG_ERR057%>"); <%'10秒待ってダメならシステムエラー'%>
                    afAjaxWaitHide();
                }
            }
        }
    });
    setTimeout(xFuncSetBumon, xInterVal);
    
    if ($("#selMeisai_MaxCount").length > 0) {
        $("#selMeisai_MaxCount").val(apSearchedParameters.lngDisplayCount);
    }
    <%' パラメータ取得 '%>
    var xDataMap = {
          strLogName                : apstrLogName
        , strHachubiChangeTime      : apstrHachubiChangeTime
        , hidTenpoCD                : apintReqTenpoCd
        , hidBumonCD                : apintReqBumonCd
        , lngBumonCd                : apSearchedParameters.lngBumon
        , lngZenBumonFlag           : apintReqZenBumonFlag
        , strHacchuSouteiDate       : apstrReqHatchuSoteibi
        , strBaseDate               : apSearchedParameters.strBaseDate
        , lngHacchuShiiresakiGroup  : apSearchedParameters.lngHacchuShiiresakiGroup
        , strShiiresaki             : apSearchedParameters.strShiiresaki
        , lngHaisouPatternCd        : apSearchedParameters.lngHaisouPatternCd
        , lngDisplayCount           : apSearchedParameters.lngDisplayCount
        , blnShowTuikaHaisouDesc    : apblnShowTuikaHaisouDesc
        , strSourceId               : "FromTHF020"
        , lngRcdNumber              : xlngRcdNumber
        , lngPageHoukou             : xlngPageHoukou
        , strHachubi                : xstrHachubi
        , strWorkCreateDate         : xstrWorkCreateDate
    }
    apBumonPrevValue = xDataMap.lngBumonCd;
    
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asFromTHF020_MeisaiSearch"
        ,url        : "../thf100/meisaiLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
<% End If %>

<%
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 旧：asPageMove_Meisai、asChangeHyojiKensuの処理を統合
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理 by 吉村
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    var xlngPageHoukou;
    var xlngRcdNumber = $("#hidMeisai_RcdNumber").val() - 0;
    var xlngDisplayCount = $("#selMeisai_MaxCount").val() - 0;
    
    var xstrSourceId = vObj.id;
    switch (xstrSourceId) {
    case "imgMeisai_PagePrev2":     <%'先頭ページに戻る'%>
        xlngPageHoukou = 1;
        xlngRcdNumber = xlngDisplayCount * (-1);
        break;
    case "imgMeisai_PagePrev":      <%'前ページに戻る'%>
        xlngPageHoukou = 2;
        break;
    case "selMeisai_Page":          <%'指定ページへ移動'%>
        xlngPageHoukou = 1;
        xlngRcdNumber = xlngDisplayCount * (vObj.value - 2);
        break;
    case "imgMeisai_PageNext":      <%'次ページに進む'%>
        xlngPageHoukou = 1;
        break;
    case "imgMeisai_PageNext2":     <%'最終ページに進む'%>
        xlngPageHoukou = 1;
        xlngRcdNumber = xlngDisplayCount * ($("#hidMeisai_PageMax").val() - 2);
        break;
    case "selMeisai_MaxCount":      <%'表示件数変更'%>
        xlngPageHoukou = 1;
        xlngRcdNumber  = xlngDisplayCount * (-1);
        csSaveCookie("selMeisai_MaxCount", $("#selMeisai_MaxCount").val());
        break;
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("#imgCmdOrderInput").hide();
    $("#divNyuryokuBtn").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得（※ワーク更新情報をCSV形式で生成） '%>
    var xMeisaiDataCount = $("#hidMeisaiDataCount").val() - 0;
    var xObjCsv = afCreateCsvForUpdateWork(xMeisaiDataCount);
    var xDataMap = {
          strLogName                : apstrLogName
        , strHachubiChangeTime      : apstrHachubiChangeTime
        , hidTenpoCD                : apintReqTenpoCd
        , hidBumonCD                : apintReqBumonCd
        , lngBumonCd                : apSearchedParameters.lngBumon
        , lngZenBumonFlag           : apintReqZenBumonFlag
        , strHacchuSouteiDate       : apstrReqHatchuSoteibi
        , strBaseDate               : apSearchedParameters.strBaseDate
        , lngHacchuShiiresakiGroup  : apSearchedParameters.lngHacchuShiiresakiGroup
        , strShiiresaki             : apSearchedParameters.strShiiresaki
        , lngHaisouPatternCd        : apSearchedParameters.lngHaisouPatternCd
        , lngDisplayCount           : xlngDisplayCount
        , blnShowTuikaHaisouDesc    : apblnShowTuikaHaisouDesc
        , strSourceId               : xstrSourceId
        , lngRcdNumber              : xlngRcdNumber
        , lngPageHoukou             : xlngPageHoukou
        , strHachubi                : $("#hidHachubi").val()
        , strWorkCreateDate         : $("#hidWorkCreateDateTime").val()
        , lngMeisaiCount            : xMeisaiDataCount
        , arrChoiceList             : xObjCsv.ChoiceList
        , arrShiiresakiCdList       : xObjCsv.ShiiresakiCdList
        , arrHaisouBumonCdList      : xObjCsv.HaisouBumonCdList
        , arrHaisouPatternCdList    : xObjCsv.HaisouPatternCdList
        , arrTuikaHaisouKubunList   : xObjCsv.TuikaHaisouKubunList
    }
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../thf100/meisaiLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
<%
'************************************************************************
'*  JS関数名    : afCreateCsvForUpdateWork
'*  機能概要    : ワーク更新情報をCSV形式で生成
'*  引数        : vMeisaiDataCount : 明細行数
'*  戻り値      : ワーク更新のための情報オブジェクト
'*              : {ChoiceList           : 選択
'*              : ,ShiiresakiCdList     : 仕入先CD
'*              : ,HaisouBumonCdList    : 配送部門CD
'*              : ,HaisouPatternCdList  : 配送パターンCD
'*              : ,TuikaHaisouKubunList : 追加配送区分
'*              : }
'*              : いずれもカンマ区切り文字列
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理 by 吉村
'************************************************************************
%>
function afCreateCsvForUpdateWork(vMeisaiDataCount) {
    var xObjCsv = {
         ChoiceList : ""
        ,ShiiresakiCdList : ""
        ,HaisouBumonCdList : ""
        ,HaisouPatternCdList : ""
        ,TuikaHaisouKubunList : ""
    }
    var $objSentaku         = $(".clschkSentaku");
    var $objShiiresakiCd    = $(".clshidShiiresakiCD");
    var $objHaisoBumonCd    = $(".clshidHaisoBumonCD");
    var $objHaisoPatternCd  = $(".clshidHaisoPatternCD");
    var $objTuikaHaisoKubun = $(".clshidTuikaHaisoKubun");
    var xCommaFlag = false;
    for (var xIdx = 0; xIdx < vMeisaiDataCount; xIdx++) {
        if (xCommaFlag) {
            xObjCsv.ChoiceList           += ",";
            xObjCsv.ShiiresakiCdList     += ",";
            xObjCsv.HaisouBumonCdList    += ",";
            xObjCsv.HaisouPatternCdList  += ",";
            xObjCsv.TuikaHaisouKubunList += ",";
        }
        var xChoice;
        if ($objSentaku.eq(xIdx).attr("disabled")) {
            xChoice = "2";  //編集不可
        } else if($objSentaku.eq(xIdx).attr("checked")) {
            xChoice = "1";  //選択
        } else {
            xChoice = "0";  //未選択
        }
        xObjCsv.ChoiceList           += xChoice;
        xObjCsv.ShiiresakiCdList     += $objShiiresakiCd.eq(xIdx).val();
        xObjCsv.HaisouBumonCdList    += $objHaisoBumonCd.eq(xIdx).val();
        xObjCsv.HaisouPatternCdList  += $objHaisoPatternCd.eq(xIdx).val();
        xObjCsv.TuikaHaisouKubunList += $objTuikaHaisoKubun.eq(xIdx).val();
        xCommaFlag = true;
    }
    return xObjCsv;
}



<%

'******
'*----- 発注入力への遷移処理関連の関数
'******

%>

<%
'************************************************************************
'*  JS関数名    : asClickOrderInput
'*  機能概要    : 発注入力ボタン押下時
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理 by 吉村
'************************************************************************
%>
function asClickOrderInput() {
    //ワーク作成日時セット      
    $("#hidWorkCreateDateTime_THF100").val($("#hidWorkCreateDateTime").val());
    $("#hidSenimoto").val("THF100_Input");
    
    //ワーク更新(ajax) + 遷移
    asGotoTHF020("imgCmdOrderInput");
}
<%
'************************************************************************
'*  JS関数名    : asClickCircle
'*  機能概要    : ○ｸﾘｯｸ時
'*  引数        : vNohimbi          ：納品日
'*              : vHaisoKubun       ：配送区分(0:仕入先 1:配送部門)
'*              : vTuikaHaisoKubun  ：追加配送区分(0:通常 1:追加)
'*              : vShiiresakiCD     ：仕入先CD
'*              : vHaisoPatternCD   ：配送パターン
'*  備考        : 
'*  更新履歴    : Rev 13.12.4  新規作成 by tamura
'*              : Rev 14.11.7  即受け追加発注対応 by森川
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理 by 吉村
'************************************************************************
%>
function asClickCircle(vNohimbi, vHaisoKubun, vTuikaHaisoKubun, vShiiresakiCD, vShiiresakiMeisho, vHaisoPatternCD, vHaisoPatternMeisho) { 
    $("#hidSenimoto").val("THF100_Circle");
    //選択情報設定（仕入先、納品日など）
    $("#hidNohimbi" ).val(vNohimbi);
    $("#hidHaisoKubun" ).val(vHaisoKubun);
    $("#hidShiiresakiCD" ).val(vShiiresakiCD);
    $("#hidShiiresakiMeisho" ).val(vShiiresakiMeisho);
    $("#hidHaisoPatternCD" ).val(vHaisoPatternCD);
    $("#hidHaisoPatternMeisho" ).val(vHaisoPatternMeisho);
    $("#hidTuikaHaisoKubun" ).val(vTuikaHaisoKubun);
    $("#hidWorkCreateDateTime_THF100").val($("#hidWorkCreateDateTime").val());
    //ワーク更新(ajax) + 遷移
    asGotoTHF020("CircleLink");
}
<%
'************************************************************************
'*  JS関数名    : asGotoTHF020
'*  機能概要    : 明細更新処理（発注入力への遷移時）(ajax)
'*  引数        : vstrSourceId : イベント起動元情報
'*  備考        : 旧：asMeisaiUpdate
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 処理の整理 by 吉村
'************************************************************************
%>
function asGotoTHF020(vstrSourceId) {
    <%' 明細Divを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得（※ワーク更新情報をCSV形式で生成） '%>
    var xMeisaiDataCount = $("#hidMeisaiDataCount").val() - 0;
    var xObjCsv = afCreateCsvForUpdateWork(xMeisaiDataCount);
    var xDataMap = {
          strLogName                : apstrLogName
        , strHachubiChangeTime      : apstrHachubiChangeTime
        , lngTenpoCd                : apintReqTenpoCd
        , lngBumonCd                : apSearchedParameters.lngBumon
        , lngZenBumonFlag           : apintReqZenBumonFlag
        , strHacchuSouteiDate       : apstrReqHatchuSoteibi
        , strBaseDate               : apSearchedParameters.strBaseDate
        , strSourceId               : vstrSourceId
        , strHachubi                : $("#hidHachubi").val()
        , strWorkCreateDate         : $("#hidWorkCreateDateTime").val()
        , lngMeisaiCount            : $("#hidMeisaiDataCount").val()
        , arrChoiceList             : xObjCsv.ChoiceList
        , arrShiiresakiCdList       : xObjCsv.ShiiresakiCdList
        , arrHaisouBumonCdList      : xObjCsv.HaisouBumonCdList
        , arrHaisouPatternCdList    : xObjCsv.HaisouPatternCdList
        , arrTuikaHaisouKubunList   : xObjCsv.TuikaHaisouKubunList
    }
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asGotoTHF020"
        ,url        : "../thf100/meisaiAjax_preUpdateGotoTHF020.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                // 正常終了
                $("#hidBackInfo").val($("#hidBackInfo_Meisai").val());
                // 部門CDの値が不正であることを抑止する
                if (!isFinite($("#hidBumonCD").val())) {
                    if ($("#lngBumon").length > 0 && $("#lngBumon option").length > 0) {
                        $("#hidBumonCD").val($("#lngBumon").val());
                    } else {
                        $("#hidBumonCD").val(apSearchedParameters.lngBumon ? apSearchedParameters.lngBumon : 0);
                    }
                }
                frmTransition.submit();
                break;
            case <% cwStr(P_CON_MEISAI_KENSAKU_SENTAKU_NONE) %>:
                // 選択データ無し（発注入力ボタン押下時のみ）
                afAjaxWaitHide();
                $("#divMeisai").show();
                alert(json.strResultMessage);
                break;
            default:
                // エラー
                afShowMessage(json.strResultMessage);
                afAjaxWaitHide();
                asToggleDivKensaku(false);
                break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divMeisai").show();
            afAjaxWaitHide();
            <%End If%>
        }
    });
}


<%

'******
'*----- 発注コメント入力関連の関数
'******

%>

<%
'************************************************************************
'*  JS関数名    : asCommentSearch
'*  機能概要    : 発注コメント入力ボタン押下時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 吉村
'*              : Rev 16.9.8   No.16_028 スマホ一発発注　他 部門選択対応 by 吉村
'************************************************************************
%>
function asCommentSearch(deviceFlg,xSiireCd,xSiireMei,xHaisoCd,xHaisoMei){
    // 一番上にScrollTopさせる
    <%select case cfGetDeviceTypeWithoutOS%>
    <%case G_CON_DEVICE_PC,G_CON_DEVICE_TABLET%>
        // ajaxWait画像を表示/
        afAjaxWaitShow()
    <%end select%>
    $("#idCommentLayerMeisai").html("");
    $("#idCommentMessageBlock").hide();
    $("#spanJyokenCommentMessage").html("");
    
    
    $("#lngCommentShiiresakiCD").val(xSiireCd)
    $("#strCommentShiiresakiMeisho").val(xSiireMei)
    $("#intCommentHaisoPatternCD").val(xHaisoCd)
    $("#strCommentHaisoPatternMeisho").val(xHaisoMei)

    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
    // ⇒英数字のみの項目をエスケープするべきではありません
    var xDataMap = {
          hidCommentLogName             : '<%=apstrLogName %>'
        , hidCommentTenpoCd             : <%=apintReqTenpoCd %>
        , hidCommentTenpoMeisho         : afAjaxSearch_EscapeSJIS($("#hidTenpoMeisho").val())
        , hidCommentBumonCd             : $("#hidBumonCD").val()
        , hidCommentBumonMeisho         : afAjaxSearch_EscapeSJIS($("#hidBumonMeisho").val())
        , lngCommentShiiresakiCD        : xSiireCd
        , strCommentShiiresakiMeisho    : afAjaxSearch_EscapeSJIS(xSiireMei)
        , intCommentHaisoPatternCD      : xHaisoCd
        , strCommentHaisoPatternMeisho  : afAjaxSearch_EscapeSJIS(xHaisoMei)
        , strCommentCreateDateTime      : $("#strCommentCreateDateTime").val()
        , strCommentHatchuSoteibi       : $("#strCommentHatchuSoteibi").val()
        , strCommentHachubi             : $("#strCommentHachubi").val()
        , hidCommentBaseDay             : $("#hidCommentBaseDay").val()
    }
    
    //asDebugShowMap(xDataMap, "asCommentSearch")
    //Ajax呼出
    csAspitLoad({
         selector   : "#idCommentLayerMeisai"
        ,name       : "asCommentSearch"
        ,url        : "../thf100/comment_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(text) { // 正常系処理
            switch (text) {
            case 'err': // エラー
                afShowCommentMessage("<%= MSG_ERR057%>");
                break;
            case 'retry_possible': // エラー（リトライ可能）
                afShowCommentMessage("<%= MSG_ERR001%>");
                break;
            case 'data_none':   // 検索データ無し
                afShowCommentMessage("<%= MSG_ERR057%>");
                break;
            case '<%=P_CON_AJAX_RESULT_ERROR%>':    // エラー
                afShowCommentMessage("<%= MSG_ERR057%>");
                break;
            default:    // 正常終了
                //エラー表示comment_ajax_htmlにて表示
                // 発注コメントDivを表示化
                afShowLayer("idCommentLayer");
                break;
            }
        }
        ,error      : function(text) { // Ajaxエラー時処理
            // ajaxエラー
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divMeisai").html(text);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : function(text) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
        }
    });
}

<%
'************************************************************************
'*  JS関数名    : asCheckCommentInput
'*  機能概要    : 入力チェック
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
%>
function asCheckCommentInput(){
    var meisaiGyo
    var index
    var xKoshin
    
    xKoshin = false;
    meisaiGyo = $("#hidCommentDataCount").val();
    for (index = 0; index < meisaiGyo; index++) {
        if($("#hidCommentChangeFlag" + index).val() == '1'){
            //-- SQL文チェック(禁則文字チェック)
            cfValidateSQL_ById("txtComment" + index)
            //-- 文字ﾁｪｯｸ（"{}"使用不可）
            cfValidateBracket_ById("txtComment" + index)
            //-- 桁数チェック   
            if (cfValidateZenkakuLength_ById("txtComment" + index,200)==false){return false;}
            xKoshin = true;
        }
    }
    if(xKoshin == false){
        alert("更新するデータがありません。");
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : asCommentChangeFlag
'*  機能概要    : コメント変更フラグセット
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
%>
function asCommentChangeFlag(vIndex){

    $("#hidCommentChangeFlag" + vIndex).val('1');
    $("#hidInputCommentMeisaiModify").val('true');
  
  return true;
}

<%
'************************************************************************
'*  JS関数名    : asCommentUpdate
'*  機能概要    : 発注コメント画面の更新ボタン押下時の処理(ajax)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'*              : Rev 15.8.27  No.15_050 エラー検知、操作ログ取得 新規関数導入・エラーメッセージ変更 by 吉村
'************************************************************************
%>
function asCommentUpdate() {
    // 一番上にScrollTopさせる
    $(window).scrollTop(0);
    // ajaxWait画像を表示
    afAjaxWaitShow()
    //更新画像非表示
    $("#imgCommentKoshin").hide();

    // ⇒ここで「afAjaxSearch_EscapeSJIS」でのエスケープが必要なのは日本語文字列です
    // ⇒英数字のみの項目をエスケープするべきではありません
    var xDataMap = {
          strLogName                    : '<% = apstrLogName %>'
        , hidShoriMode                  : <%=P_CON_SHORI_MODE_COMMENT_UPDATE%>
        , hidCommentTenpoCd             : $("#hidCommentTenpoCd").val()
        , hidCommentBumonCd             : $("#hidCommentBumonCd").val()
        , lngCommentShiiresakiCD        : $("#lngCommentShiiresakiCD").val()
        , intCommentHaisoPatternCD      : $("#intCommentHaisoPatternCD").val()
        , strCommentCreateDateTime      : $("#strCommentCreateDateTime").val()
        , strCommentHachubi             : $("#strCommentHachubi").val()
        , hidCommentBaseDay             : $("#hidCommentBaseDay").val()
        , lngCommentDataCount           : $("#hidCommentDataCount").val()       
    }
    
    var meisaiGyo
    var index
    meisaiGyo = $("#hidCommentDataCount").val();
    
    for (index = 0; index < meisaiGyo; index++) {
        if($("#hidCommentChangeFlag" + index).val() == '1'){
            xDataMap["strComment" + index]            = afAjaxSearch_EscapeSJIS($("#txtComment" + index).val())
        }else{
            xDataMap["strComment" + index]            = ''
        }
        xDataMap["strCommentNouhinBi" + index]    = $("#hidCommentNouhinBi" + index).val()
        xDataMap["strCommentKoushinBi" + index]   = $("#hidCommentKoushinBi" + index).val()
        xDataMap["strCommentID" + index]          = $("#hidCommentID" + index).val()
        xDataMap["intCommentChangeFlg" + index]   = $("#hidCommentChangeFlag" + index).val()
    }
    
    //asDebugShowMap(xDataMap, "asCommentUpdate")
    $("#divCommentMeisai").hide();
    //Ajax呼出
    csAspitLoad({
         selector   : "#divCommentMeisai"
        ,name       : "asCommentUpdate"
        ,url        : "../thf100/comment_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(text) { // 正常系処理
            switch (text) {
            case 'err':         // エラー
                afShowCommentMessage("<%= MSG_ERR057%>");
                break;
            case 'data_none':   // 検索データ無し
                afShowCommentMessage("<%= MSG_ERR057%>");
                break;
            case '<%=P_CON_AJAX_RESULT_ERROR%>':                // エラー
                afShowCommentMessage("<%= MSG_ERR057%>");
                break;
            case '<%=G_CON_RESULT_CODE_NG_RETRY_POSSIBLE%>':    // エラー（リトライ可能）
                afShowCommentMessage("<%= MSG_ERR001%>");
                break;
            case '<%=P_CON_AJAX_RESULT_HIMATAGI%>':             // 締跨ぎエラー
                afShowCommentMessage("締時間を跨いで入力されたため、更新されませんでした。");
                break;
            case '<%=P_CON_AJAX_RESULT_OTHERCOMMENTUPDATE%>':   // 他ユーザ更新エラー
                afShowCommentMessage("他ユーザからの更新があったため、更新されませんでした。");
                break;
            case '<%=P_CON_AJAX_RESULT_OTHERMASTERUPDATE%>':    // マスタ変更エラー
                afShowCommentMessage("マスタが更新されていたため、更新されませんでした。");
                break;
            default:            // 正常終了
                afShowCommentMessage("<%= MSG_INF003%>");
                break;
            }
        }
        ,error      : function(text) { // Ajaxエラー時処理
            // ajaxエラー
            afShowCommentMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            // エラー内容をHTML表示
            $("#divCommentMeisai").html(text);
            $("#divCommentMeisai").show();
            <%End If%>
        }
    });
}

//発注コメント入力条件開閉
function disabledHCInputSwitch()
{
    if ($("#divKensakuHCInput").css("display") == "none")
    {
        $("#fontHCInputYajirushi").css("-webkit-transform", "rotate(0deg)");
        $("#divKensakuHCInput").css("display", "block"); 
    }
    else
    {
        $("#fontHCInputYajirushi").css("-webkit-transform", "rotate(-90deg)");
        $("#divKensakuHCInput").css("display", "none"); 
    }
}
//発注コメント明細開閉
function disabledMeisaiSwitch(xIdx)
{
    if ($("#divCommentMeisai" + xIdx).css("display") == "none")
    {
        $("#fontMeisaiYajirushi" + xIdx).css("-webkit-transform", "rotate(0deg)");
        $("#divCommentMeisai" + xIdx).css("display", "block"); 
    }
    else
    {
        $("#fontMeisaiYajirushi" + xIdx).css("-webkit-transform", "rotate(-90deg)");
        $("#divCommentMeisai" + xIdx).css("display", "none"); 
    }
}
<%
'************************************************************************
'*  JS関数名    : afShowCommentMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : 
'*  更新履歴    : Rev 13.12.4 新規作成 by tamura
'************************************************************************
%>
function afShowCommentMessage(vMessage) {
    $("#spanJyokenCommentMessage").html(vMessage);
    $("#idCommentMessageBlock").show();
    // ajaxWait画像を非表示に
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
