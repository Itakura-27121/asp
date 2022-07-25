<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) ドキュメントモード：Edge対応及び、テーブルヘッダ固定 by 吉村
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) 「スクロール用アイコン」対応 by 吉村
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If apblnSelectDispFlg Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpo_tafb30_SelectHeader_Param("intTenpo", apblnConst_DebugMode)
        Call csIncludeTenpo_tafb30_SearchHeader_Param(True, apblnConst_DebugMode)
        '地区セレクト・検索レイヤを使用
        Call csIncludeChiku_tafb30_SelectHeader_Param("intChiku", apblnConst_DebugMode)
        Call csIncludeChiku_tafb30_SearchHeader_Param(True, apblnConst_DebugMode)
        '業態セレクト・検索レイヤを使用
        Call csIncludeGyotai_tafb30_SelectHeader_Param("intGyotai", apblnConst_DebugMode)
        Call csIncludeGyotai_tafb30_SearchHeader_Param(True, apblnConst_DebugMode)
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
var apInsertParameter;
var apTaishoKikanFrom;
var apTaishoKikanTo;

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
    apKensakuParameter.addCookieDef("intSearchContent");
    apKensakuParameter.addCookieDef("intSearchCondition");
    apKensakuParameter.addCookieDef("intTaishoKikan");
    apKensakuParameter.addCookieDef("intCommentState");
    apKensakuParameter.addCookieDef("intOutPutKbn");
    apKensakuParameter.addCookieDef("intChikuSelect");
    apKensakuParameter.addCookieDef("intGyotaiSelect");
    apKensakuParameter.addCookieDef("blnIsShowContent");
    apKensakuParameter.addCookieDef("hidAllTenpo");
    apKensakuParameter.addCookieDef("hidAllGyotai");
    apKensakuParameter.addCookieDef("intCommentInput");
    apKensakuParameter.addCookieDef("hidAllChiku");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apTaishoKikanFrom = cfCreateDateObj("dateTaishoKikanFrom", "対象期間(From)", null, "<% = P_CON_MIN_YEAR%>", "<% = P_CON_MAX_YEAR%>");
    apTaishoKikanTo = cfCreateDateObj("dateTaishoKikanTo", "対象期間(To)", null, "<% = P_CON_MIN_YEAR%>", "<% = P_CON_MAX_YEAR%>");
    $(".HideSearchCondition").css("border-color","transparent");   //検索後の検索条件部にグレーの枠線が残ってしまう対策
    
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
 
            <%' セレクトボックスの全ての値を取得 '%>
            asGetAllSelect();
            
            <%'状況一覧選択時は店舗固定 '%>
            var xSearchContent = $("#idSearchContentDisp input[name=intSearchContent]:checked").val();
            if (xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>") {
                $("#intOutPutKbn_" + <% cwStr(P_CON_OUTPUT_KUBUN_TENPO) %>).prop("checked","checked");
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch('Kensaku');

            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgTaishoKikanFrom_Calender":  <%' 『対象期間(From)』（カレンダー） '%>
            apTaishoKikanFrom.showCalendar();
            break;
        case "imgTaishoKikanTo_Calender":    <%' 『対象期間(To)』（カレンダー） '%>
            apTaishoKikanTo.showCalendar();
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
    
    <%'検索内容 '%>
    $("#idSearchContentDisp input[name=intSearchContent]").click(asChangeSearchContent);
    <%'対象期間 '%>
    $("#idTaishoKikan input[name=intTaishoKikan]").click(asChangeTaishoKikan);
    <%'出力区分 '%>
    $("#idOutPutKbn input[name=intOutPutKbn]").click(asChangeOutPutKbn);
    <%'カレンダーの設定 '%>
    $("#dateTaishoKikanFrom_Y, #dateTaishoKikanFrom_M, #dateTaishoKikanFrom_D").change(apTaishoKikanFrom.setWeekName);
    $("#dateTaishoKikanTo_Y, #dateTaishoKikanTo_M, #dateTaishoKikanTo_D").change(apTaishoKikanTo.setWeekName);
    
    <%'スクロール用アイコン'%>
    var $idScrollBlock = $("#idScrollBlock");
    $(window).scroll(function () {
        var scrollTop = jQuery(window).scrollTop();
        if (scrollTop <= 0) {
            $idScrollBlock.css("display", "none");
        } else {
            $idScrollBlock.css("display", "block");
        }
    });
    $idScrollBlock.on("click", function () {
        window.scrollTo(0, 0);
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
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by中間
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'初期選択状態に戻す '%>

        frmKensaku.reset();

        var xReplaceTenpo = "<% cwStr(apintKensakuTenpo) %>"
        xReplaceTenpo = xReplaceTenpo.replace(/a/g, ",");
        var arrayTenpo = xReplaceTenpo.split(",");
        $('#intTenpo').val(arrayTenpo);

        var xReplaceChiku = "<% cwStr(apintKensakuChiku) %>"
        xReplaceChiku = xReplaceChiku.replace(/a/g, ",");
        var arrayChiku = xReplaceChiku.split(",");
        if(arrayChiku != ""){
            $('#intChiku').val(arrayChiku);
        }

        var xReplaceGyotai = "<% cwStr(apintKensakuGyotai) %>"
        xReplaceGyotai = xReplaceGyotai.replace(/a/g, ",");
        var arrayGyotai = xReplaceGyotai.split(",");
        if(arrayGyotai != ""){
            $('#intGyotai').val(arrayGyotai);
        }
    }
    <% If apintPopupMode <> "1" Or (apintPopupMode = "1" And (apstrMoveFrom = "tafb40" Or apstrMoveFrom = "tafb43")) Then %>
        <%'クッキー値の適用 '%>$('input[name="checkbox"]').prop("checked",true);
        $("#intSearchContent_" + csLoadCookie("intSearchContent", <% cwStr(apintSearchContent) %>)).prop("checked","checked");
        $("#intSearchCondition_" + csLoadCookie("intSearchCondition", <% cwStr(apintSearchCondition) %>)).prop("checked","checked");
        $("#intTaishoKikan_" + csLoadCookie("intTaishoKikan", <% cwStr(apintTaishoKikan) %>)).prop("checked","checked");
        $("#intCommentState_" + csLoadCookie("intCommentState", <% cwStr(apintCommentState) %>)).prop("checked","checked");
        $("#intOutPutKbn_" + csLoadCookie("intOutPutKbn", <% cwStr(apintOutPutKbn) %>)).prop("checked","checked");
        $("#intChikuSelect_" + csLoadCookie("intChikuSelect", <% cwStr(apintChikuSelect) %>)).prop("checked","checked");
        $("#intGyotaiSelect_" + csLoadCookie("intGyotaiSelect", <% cwStr(apintGyotaiSelect) %>)).prop("checked","checked");
        $("#blnIsShowContent").prop("checked", (csLoadCookie("blnIsShowContent", <% = cfIIf(apblnIsShowContent, "1", "0") %>) == "1"));
        $("#hidAllTenpo").val(csLoadCookie("hidAllTenpo",0));
        $("#hidAllGyotai").val(csLoadCookie("hidAllGyotai",0));
        $("#hidAllChiku").val(csLoadCookie("hidAllChiku",0));
        $("#intCommentInput_" + csLoadCookie("intCommentInput", <% cwStr(apintCommentInput) %>)).prop("checked","checked");
    <% End If %>

    <%'表示制御 '%>
    asChangeSearchContent();
        var disabledCheck = function(){
        //セレクトボックス生成後実行
        var id = setTimeout(disabledCheck, 100);
        if($("#intChiku").val() && $("#intGyotai").val()){　
            asChangeTaishoKikan();
            clearTimeout(id);
        }
    }
    disabledCheck();

    var xSearchContent = $("#idSearchContentDisp input[name=intSearchContent]:checked").val();
    if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>"){
        asChangeOutPutKbn();
    }

    apTaishoKikanFrom.setWeekName();
    apTaishoKikanTo.setWeekName();

    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        <%'営業日報入力からの遷移時'%>
        <% If apstrMoveFrom = "tafb40" Or apstrMoveFrom = "tafb43" Then %>
            asToggleDivKensaku(false);
            window.setTimeout(function() {
                apKensakuParameter.saveCookie();
                if (!asMeisaiSearch('MoveWindow')) {
                    <%'明細表示エラー'%>
                    asConsoleLog("画面遷移時検索エラー");
                }
                <%'コマンド部の横幅調整 '%>
                csSetCommandWidth();
            }, 1);
        <% Else %>
            <%'コマンド部の横幅調整 '%>
            csSetCommandWidth();
            $("#divKensaku").removeClass("nodisp");
            asToggleDivKensaku(true);
            <% If apstrWkComType <> CON_TENPO And apintPopupMode = "1" Then %>
                <%'店舗以外かつポップアップ起動時 '%>
            var automaticSearch = function(){
                //セレクトボックス生成後実行
                var id = setTimeout(automaticSearch, 100);
                if($("#intChiku").val() && $("#intGyotai").val()){　
                    apKensakuParameter.saveCookie();
                    asMeisaiSearch('Kensaku');
                    clearTimeout(id);
                }
            }
            automaticSearch();
            <% End If %>
        <% End If %>
        }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
%>
function afValidateInput(){
    
    <%'対象期間：[管理者ログイン時]必須チェック '%>
    <%
    If apblnIsAspit Then
    %>
        $xObj = $("#dateTaishoKikanFrom_Y");
        if (!cfValidateIsBlank_jQueryObj($xObj, "対象期間(From)")) {
            return false;
        }
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
            return false;
        }
        $xObj = $("#dateTaishoKikanTo_Y");
        if (!cfValidateIsBlank_jQueryObj($xObj, "対象期間(To)")) {
            return false;
        }
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
            return false;
        }
    <%
    End If
    %>

    <%'対象期間：日付妥当性チェック・大小比較チェック '%>
    var $xFromY = $("#dateTaishoKikanFrom_Y");
    var $xFromM = $("#dateTaishoKikanFrom_M");
    var $xFromD = $("#dateTaishoKikanFrom_D");
    var $xToY = $("#dateTaishoKikanTo_Y");
    var $xToM = $("#dateTaishoKikanTo_M");
    var $xToD = $("#dateTaishoKikanTo_D");
    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
    }

    var xTaishoKikan = $("#idTaishoKikan input[name=intTaishoKikan]:checked").val();
    if (xTaishoKikan == "<% cwStr(P_CON_TAISHO_KIKAN_RANGE) %>") {
        <%'範囲指定 '%>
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
    }

    <%'対象期間：31日以上は選択できない(実績項目集計時/表示内容が「集計値のみ」以外) '%>
    var xSearchContent = $("#idSearchContentDisp input[name=intSearchContent]:checked").val();
    if (xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>") {
        var xIsShowContent = $("#blnIsShowContent").prop("checked");
        if (!xIsShowContent) {
            if (xTaishoKikan == "<% cwStr(P_CON_TAISHO_KIKAN_RANGE) %>") {
                var xFromDate = $("#dateTaishoKikanFrom_Y").val() + "/" + $("#dateTaishoKikanFrom_M").val() + "/" + $("#dateTaishoKikanFrom_D").val();
                var xToDate = $("#dateTaishoKikanTo_Y").val() + "/" + $("#dateTaishoKikanTo_M").val() + "/" + $("#dateTaishoKikanTo_D").val();
                var xRetDiff = asGetDiff(xFromDate, xToDate)
                if (xRetDiff > 31) {
                    alert("日付の指定は31日以内としてください。");
                    csFocus($("#dateTaishoKikanFrom_Y"));
                    return false;
                }
            }
        }
    }

    <%'セレクトボックス選択チェック '%>
    var xSelectDispFlg = $("#hidSelectDispFlg").val();
    if (xSelectDispFlg) {
        var xSearchContent = $("#idSearchContentDisp input[name=intSearchContent]:checked").val();
        switch (xSearchContent) {
        case "<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>":
            <%'状況一覧 '%>
            <%'店舗セレクト：選択チェック '%>
            $xObj = $("#intTenpo");
            if ($xObj.val() == null) {
                alert(cfReplaceMessage(MSG_ERR001, '店舗名'));
                csFocus($xObj);
                return false;
            }
            break;
        case "<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>":
            <%'実績項目集計 '%>
            var xOutPutKbn = $("#idOutPutKbn input[name=intOutPutKbn]:checked").val();
            switch (xOutPutKbn) {
            case "<% cwStr(P_CON_OUTPUT_KUBUN_CHIKU) %>":
                <%'地区セレクト：選択チェック '%>
                $xObj = $("#intChiku");
                if ($xObj.val() == null) {
                    alert(cfReplaceMessage(MSG_ERR001, '地区名'));
                    csFocus($xObj);
                    return false;
                }
                break;
            case "<% cwStr(P_CON_OUTPUT_KUBUN_GYOTAI) %>":
                <%'業態セレクト：選択チェック '%>
                $xObj = $("#intGyotai");
                if ($xObj.val() == null) {
                    alert(cfReplaceMessage(MSG_ERR001, '業態名'));
                    csFocus($xObj);
                    return false;
                }
                break;
            case "<% cwStr(P_CON_OUTPUT_KUBUN_TENPO) %>":
                <%'店舗セレクト：選択チェック '%>
                $xObj = $("#intTenpo");
                if ($xObj.val() == null) {
                    alert(cfReplaceMessage(MSG_ERR001, '店舗名'));
                    csFocus($xObj);
                    return false;
                }
                break;
            }
            break;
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
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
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
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) テーブルヘッダ固定 by 吉村
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
    if ($("#detailTable_loadMeisai").length) {
        FixedMidashi.create();
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeSearchContent
'*  機能概要    : 検索内容変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
%>
function asChangeSearchContent() {
    var xSearchContent = $("#idSearchContentDisp input[name=intSearchContent]:checked").val();
    var xOutPutKbn = $("#idOutPutKbn input[name=intOutPutKbn]:checked");
    switch (xSearchContent) {
    case "<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>":
        <%'状況一覧 '%>
        $("#intTenpo").prop("disabled", false).addClass("txtDisabled");
        $("#idSearchGlassTenpo").addClass("Tenpo_tafb30_SearchAreaOpenerSecond");
        $("#TenpoDisp").show();
        $("#idTenpo").show();
        $("#idCommentState").show();
        $("#idSearchConditionDisp").show();
        $("#idOutPutKbn").hide();
        $("#idChiku").hide();
        $("#idChikuSelect").hide();
        $("#idGyotai").hide();
        $("#idGyotaiSelect").hide();
        $("#idShowContent").hide();
        $("#idCommentInput").hide();
        break;
    case "<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>":
        <%'実績項目集計 '%>
        $("#idShowContent").show();
        $("#idSearchConditionDisp").hide();
        $("#idCommentState").hide();
        <%'セレクトボックスを表示できない権限の場合、出力区分は店舗固定 '%>
        <% If apblnSelectDispFlg Then %>
            $("#idOutPutKbn").show();
        if(xOutPutKbn.val() == "<% cwStr(P_CON_OUTPUT_KUBUN_KEI) %>"){
            $("#idTenpo").show();
            $("#idSearchGlassTenpo").attr("disabled",false);
            $("#idSearchGlassTenpo").addClass("Tenpo_tafb30_SearchAreaOpenerSecond");
            $("#intTenpo").prop("disabled", false).addClass("txtDisabled");
            $("#idChiku").hide();
            $("#idGyotai").hide();
        }
            asChangeOutPutKbn();
        <% Else %>
            xOutPutKbn.val("<% cwStr(P_CON_OUTPUT_KUBUN_TENPO) %>");
        <% End If %>
        $("#idCommentInput").hide();
        break;
    case "<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>":
        <%'コメント一覧 '%>
        $("#idSearchConditionDisp").hide();
        $("#idCommentState").hide();
        $("#idOutPutKbn").hide();
        $("#idShowContent").hide();
        $("#idTaishoKikanSelect").show();
        $("#idSearchGlassChiku").attr("rowspan","1");
        $("#idSearchGlassChiku").addClass("Chiku_tafb30_SearchAreaOpenerSecond");
        $("#idChikuSelect").hide();
        $("#idChiku").show();
        $("#idSearchGlassGyotai").attr("rowspan","1");
        $("#idSearchGlassGyotai").addClass("Gyotai_tafb30_SearchAreaOpenerSecond");
        $("#idGyotaiSelect").hide();
        $("#idGyotai").show();
        $("#idSearchGlassTenpo").attr("disabled",false);
        $("#idSearchGlassTenpo").addClass("Tenpo_tafb30_SearchAreaOpenerSecond");
        $("#intTenpo").prop("disabled", false).addClass("txtDisabled");
        $("#idTenpo").show();
        $("#idCommentInput").show();
        asChangeTaishoKikan()
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeTaishoKikan
'*  機能概要    : 対象期間変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
%>
function asChangeTaishoKikan() {
    var xTaishoKikan = $("#idTaishoKikan input[name=intTaishoKikan]:checked").val();
    var xSearchContent = $("#idSearchContentDisp input[name=intSearchContent]:checked").val();
    switch (xTaishoKikan) {
    case "<% cwStr(P_CON_TAISHO_KIKAN_VALUE) %>":
        <%'単日指定 '%>
        $("#idTaishoKikanTo select, #idTaishoKikanTo input").attr("disabled", true);
        $("#idTaishoKikanTo_Calender").hide();
        $("#idTaishoKikanTo_Calender_Dis").show();
        if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>"){
            <%'コメント一覧 '%>
            $("#intChiku").prop("disabled", false).addClass("txtDisabled");
            $("#idSearchGlassChiku").attr("disabled",false);
            $("#idSearchGlassChiku").addClass("Chiku_tafb30_SearchAreaOpenerSecond");
            $("#intGyotai").prop("disabled", false).addClass("txtDisabled");
            $("#idSearchGlassGyotai").attr("disabled",false);
            $("#idSearchGlassGyotai").addClass("Gyotai_tafb30_SearchAreaOpenerSecond");
        }
        break;
    case "<% cwStr(P_CON_TAISHO_KIKAN_RANGE) %>":
        <%'範囲指定 '%>
        $("#idTaishoKikanTo select, #idTaishoKikanTo input").attr("disabled", false);
        $("#idTaishoKikanTo_Calender").show();
        $("#idTaishoKikanTo_Calender_Dis").hide();
        if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>"){
            <%'コメント一覧 '%>
            $("#intChiku").prop("disabled", true).addClass("txtDisabled");
            $("#idSearchGlassChiku").attr("disabled",true);
            $("#idSearchGlassChiku").removeClass("Chiku_tafb30_SearchAreaOpenerSecond");
            $("#intGyotai").prop("disabled", true).addClass("txtDisabled");
            $("#idSearchGlassGyotai").attr("disabled",true);
            $("#idSearchGlassGyotai").removeClass("Gyotai_tafb30_SearchAreaOpenerSecond");
        }
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeOutPutKbn
'*  機能概要    : 出力区分変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
%>
function asChangeOutPutKbn() {
    var xOutPutKbn = $("#idOutPutKbn input[name=intOutPutKbn]:checked").val();
    switch (xOutPutKbn) {
    case "<% cwStr(P_CON_OUTPUT_KUBUN_CHIKU) %>":
        <%'地区別 '%>
        $("#intChiku").prop("disabled", false).addClass("txtDisabled");
        $("#idSearchGlassChiku").attr("disabled",false);
        $("#idChikuSelect").prop("disabled", false).addClass("txtDisabled");
        $("#idSearchGlassChiku").addClass("Chiku_tafb30_SearchAreaOpenerSecond");
        $("#idChiku").show();
        $("#intChikuSelect_<%=P_CON_OUTPUT_CHIKU_SELECT_MEISAI %>").removeAttr( "disabled" ); 
        $("#intChikuSelect_<%=P_CON_OUTPUT_CHIKU_SELECT_KEI %>").removeAttr( "disabled" ); 
        $("#idChikuSelect").show();
        $("#idGyotai").hide();
        $("#idGyotaiSelect").hide();
        $("#idTenpo").hide();
        $("#idSearchGlassChiku").attr("rowspan","2");
        break;
    case "<% cwStr(P_CON_OUTPUT_KUBUN_GYOTAI) %>":
        <%'業態別 '%>
        $("#intGyotai").prop("disabled", false).addClass("txtDisabled");
        $("#idSearchGlassGyotai").attr("disabled",false);
        $("#idGyotaiSelect").prop("disabled", false).addClass("txtDisabled");
        $("#idChiku").hide();
        $("#idChikuSelect").hide();
        $("#idGyotai").show();
        $("#idSearchGlassGyotai").addClass("Gyotai_tafb30_SearchAreaOpenerSecond");
        $("#intGyotaiSelect_<%=P_CON_OUTPUT_GYOTAI_SELECT_MEISAI %>").removeAttr( "disabled" ); 
        $("#intGyotaiSelect_<%=P_CON_OUTPUT_GYOTAI_SELECT_KEI %>").removeAttr( "disabled" ); 
        $("#idGyotaiSelect").show();
        $("#idTenpo").hide();
        $("#idSearchGlassGyotai").attr("rowspan","2");
        break;
    case "<% cwStr(P_CON_OUTPUT_KUBUN_TENPO) %>":
        <%'店舗別 '%>
        $("#intTenpo").prop("disabled", false).addClass("txtDisabled");
        $("#idSearchGlassTenpo").attr("disabled",false);
        $("#idChiku").hide();
        $("#idChikuSelect").hide();
        $("#idGyotai").hide();
        $("#idGyotaiSelect").hide();
        $("#idSearchGlassTenpo").addClass("Tenpo_tafb30_SearchAreaOpenerSecond");
        $("#idTenpo").show();
        break;
    case "<% cwStr(P_CON_OUTPUT_KUBUN_KEI) %>":
        <%'総合計 '%>
        $("#intChiku").prop("disabled", true).addClass("txtDisabled");
        $("#idChikuSelect").prop("disabled", true).addClass("txtDisabled");
        $("#intGyotai").prop("disabled", true).addClass("txtDisabled");
        $("#idGyotaiSelect").prop("disabled", true).addClass("txtDisabled");
        $("#imgSearchGlass").prop("disabled", true).addClass("txtDisabled");
        $("#intTenpo").prop("disabled", true).addClass("txtDisabled");
        $("#idSearchGlassTenpo").attr("disabled",true);
        $("#idSearchGlassTenpo").removeClass("Tenpo_tafb30_SearchAreaOpenerSecond");
        $("#idSearchGlassChiku").attr("disabled",true);
        $("#idSearchGlassChiku").removeClass("Chiku_tafb30_SearchAreaOpenerSecond");
        $("#idSearchGlassGyotai").attr("disabled",true);
        $("#idSearchGlassGyotai").removeClass("Gyotai_tafb30_SearchAreaOpenerSecond");

        $("#intGyotaiSelect_<%=P_CON_OUTPUT_GYOTAI_SELECT_MEISAI %>").attr( "disabled", "disabled" );  
        $("#intGyotaiSelect_<%=P_CON_OUTPUT_GYOTAI_SELECT_KEI %>").attr( "disabled", "disabled" );  

        $("#intChikuSelect_<%=P_CON_OUTPUT_CHIKU_SELECT_MEISAI %>").attr( "disabled", "disabled" );  
        $("#intChikuSelect_<%=P_CON_OUTPUT_CHIKU_SELECT_KEI %>").attr( "disabled", "disabled" );  

        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) テーブルヘッダ固定 by 吉村
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
%>
function asMeisaiSearch(vMode) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();

    if (vMode == 'MoveWindow') {
        var xReplaceTenpo = "<% cwStr(apintKensakuTenpo) %>"
        xReplaceTenpo = xReplaceTenpo.replace(/a/g, ",");
        xDataMap["intTenpo"] = xReplaceTenpo;

        var xReplaceChiku = "<% cwStr(apintKensakuChiku) %>"
        xReplaceChiku = xReplaceChiku.replace(/a/g, ",");
        xDataMap["intChiku"] = xReplaceChiku;

        var xReplaceGyotai = "<% cwStr(apintKensakuGyotai) %>"
        xReplaceGyotai = xReplaceGyotai.replace(/a/g, ",");
        xDataMap["intGyotai"] = xReplaceGyotai;

        xDataMap["hidMoveFromWindow"] = 'tafb30';
    } else {
        xDataMap["hidMoveFromWindow"] = '';
    }
    
    xDataMap["hidAllTenpo"] = xDataMap["hidAllTenpo"].replace(/a/g, ",");;
    xDataMap["hidAllGyotai"] = xDataMap["hidAllGyotai"].replace(/a/g, ",");;
    xDataMap["hidAllChiku"] = xDataMap["hidAllChiku"].replace(/a/g, ",");;


    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");

    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});

    var xSearchContent = $("#idSearchContentDisp input[name=intSearchContent]:checked").val();
    switch (xSearchContent) {
    case "<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>":
        <%'状況一覧 '%>
        $("#divMeisai").load
            (  "../tafb40/kensakuLoad_meisai_itiran.asp"
              , xDataMap
              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
            );
        break;
    case "<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>":
        <%'実績項目集計 '%>
        $("#divMeisai").load
            (  "../tafb40/kensakuLoad_meisai_jisseki.asp"
              , xDataMap
              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
            );
        break;
    case "<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>":
        <%'コメント一覧 '%>
        $("#divMeisai").load
            (  "../tafb40/kensakuLoad_meisai_comment_itiran.asp"
              , xDataMap
              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
            );
        break;
    }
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
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("strSourceId");
            apMeisaiParameter.addFormDefById("hidSearchContent");
            apMeisaiParameter.addFormDefById("hidCurrentPage");

            apMeisaiParameter.addFormDefById("hidTaishoKikan");
            apMeisaiParameter.addFormDefById("hidTaishoKikanFrom");
            apMeisaiParameter.addFormDefById("hidTaishoKikanTo");
            
            apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
            apMeisaiParameter.addFormDefById("idSelect_Common_KitenDay");

            var xSearchContent = $("#hidSearchContent").val();
            if (xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>") {
                <%'状況一覧 '%>
                apMeisaiParameter.addFormDefById("hidSearchCondition");
                var xSearchCondition = $("#hidSearchCondition").val();
                switch (xSearchCondition) {
                case "<% cwStr(P_CON_SEARCH_CONDITION_URIAGE) %>":
                    <%'売上日 '%>
                    apMeisaiParameter.addFormDefById("strSelUriageDate_itiran");
                    break;
                case "<% cwStr(P_CON_SEARCH_CONDITION_TENPO) %>":
                    <%'店舗 '%>
                    apMeisaiParameter.addFormDefById("intSelTenpoCd_itiran");
                    break;
                }
                apMeisaiParameter.addFormDefById("hidCommentState");
            } else if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>"){
                <%'実績項目集計 '%>
                apMeisaiParameter.addFormDefById("hidIsShowContent");
                apMeisaiParameter.addFormDefById("lngSelKey_jisseki");
                apMeisaiParameter.addFormDefById("hidChikuSelect");
                apMeisaiParameter.addFormDefById("hidGyotaiSelect");
                apMeisaiParameter.addFormDefById("hidOutPutKbn");
            }else if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>"){
                <%'コメント一覧 '%>
                apMeisaiParameter.addFormDefById("hidCommentInput");
            }

            var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
            for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                apMeisaiParameter.addFormDefById("intTenpoCd_" + xIdx);
            }
            asConsoleLog("明細ParameterObjの初期化完了");
            if (xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>") {
                asConsoleLog("固定見出し生成");
                FixedMidashi.create();
            }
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
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    var xSelectIndex = 0;
    var xValue;

    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        var xSearchContent = $("#idSearchContentDisp input[name=intSearchContent]:checked").val();
        if (xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>") {
            <%'状況一覧 '%>
            var xSearchCondition = $("#hidSearchCondition").val();
            switch (xSearchCondition) {
            case "<% cwStr(P_CON_SEARCH_CONDITION_URIAGE) %>":
                <%'売上日 '%>
                $xObj = $("#strSelUriageDate_itiran");
                break;
            case "<% cwStr(P_CON_SEARCH_CONDITION_TENPO) %>":
                <%'店舗 '%>
                $xObj = $("#intSelTenpoCd_itiran");
                break;
            }
        } else if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>") {
            <%'実績項目集計 '%>
            $xObj = $("#lngSelKey_jisseki");
        } else if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>"){
            <%'コメント一覧 '%>
            $xObj = $("#intSelTenpoCd_itiran");
        }

        xSelectIndex = $xObj.prop("selectedIndex");

        switch (vObj.id) {
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            xSelectIndex = xSelectIndex - 1;
            $xObj.prop("selectedIndex", xSelectIndex);
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            xSelectIndex = xSelectIndex + 1;
            $xObj.prop("selectedIndex", xSelectIndex);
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
    xDataMap["hidCurrentPage"] = xSelectIndex + 1;

    xDataMap["hidTaishoKikan"] = $("#hidTaishoKikan").val();
    xDataMap["hidTaishoKikanFrom"] = $("#hidTaishoKikanFrom").val();
    xDataMap["hidTaishoKikanTo"] = $("#hidTaishoKikanTo").val();

    var xSearchContent = $("#hidSearchContent").val();
    if (xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>") {
        <%'状況一覧 '%>
        var xSearchCondition = $("#hidSearchCondition").val();
        switch (xSearchCondition) {
        case "<% cwStr(P_CON_SEARCH_CONDITION_URIAGE) %>":
            <%'売上日 '%>
            xDataMap["strSelUriageDate_itiran"] = $("#strSelUriageDate_itiran").val();
            break;
        case "<% cwStr(P_CON_SEARCH_CONDITION_TENPO) %>":
            <%'店舗 '%>
            xDataMap["intSelTenpoCd_itiran"] = $("#intSelTenpoCd_itiran").val();
            break;
        }
    } else if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>"){
        <%'実績項目集計 '%>
        xDataMap["lngSelKey_jisseki"] = $("#lngSelKey_jisseki").val();
    } else if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>"){
        <%'コメント一覧 '%>
        xDataMap["intSelTenpoCd_itiran"] = $("#intSelTenpoCd_itiran").val();
    }
asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    $.ajaxSetup({timeout:P_CON_AJAX_TIMEOUT, type:"POST", cache: false});
    var xSearchContent = xDataMap["hidSearchContent"];
    if (xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_ITIRAN) %>") {
        <%'状況一覧 '%>
        $("#divResult_MeisaiSearch").load
            (  "../tafb40/kensakuLoad_meisai_itiran.asp"
              , xDataMap
              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
            );
    } else if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_JISSEKI) %>"){
        <%'実績項目集計 '%>
        $("#divResult_MeisaiSearch").load
            (  "../tafb40/kensakuLoad_meisai_jisseki.asp"
              , xDataMap
              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
            );
    }else if(xSearchContent == "<% cwStr(P_CON_SEARCH_CONTENT_COMMENT_ITIRAN) %>"){
        <%'コメント一覧 '%>
        $("#divResult_MeisaiSearch").load
            (  "../tafb40/kensakuLoad_meisai_comment_itiran.asp"
              , xDataMap
              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
            );
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMovePageTEFB30
'*  機能概要    : 画面遷移処理(TEFB30)
'*  引数        : vType      : 1(日付/店舗リンク押下時)、2(未確認/未回答件数リンク押下時)
'*              : vDate      : 日付(yyyy/MM/dd)
'*              : vTenpoIdx  : 店舗ｲﾝﾃﾞｯｸｽ
'*              : vTenpoCd   : 店舗CD
'*              : vTenpoName : 店舗名称
'*              : vHeitenFlg : 閉店店舗フラグ(0:閉店店舗でない/1:閉店店舗)
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************
%>
function asMovePageTEFB30(vType, vDate, vTenpoIdx, vTenpoCd, vTenpoName, vHeitenFlg) {
    
    var jData
    var xPage
    jData = ''
    jData = jData +  '&hidMoveFrom=tafb4' + '<% cwStr(apintFcMode) %>';
    jData = jData +  '&hidUriageDate=' + vDate;
    jData = jData +  '&hidTenpoIdx=' + vTenpoIdx;
    jData = jData +  '&hidTenpoCD=' + vTenpoCd;
    jData = jData +  '&hidDispPosition=' + vType;
    jData = jData +  '&hidTaishoKikanFrom=' + $("#hidTaishoKikanFrom").val();
    jData = jData +  '&hidTaishoKikanTo=' + $("#hidTaishoKikanTo").val();
    jData = jData +  '&hidSelTenpoCd=' + $("#intTenpo").val();
    jData = jData +  '&hidSelChikuCd=' + $("#intChiku").val();
    jData = jData +  '&hidSelGyotaiCd=' + $("#intGyotai").val();
    jData = jData +  '&hidSelTenpoName=' + vTenpoName;
    jData = jData +  '&hidHeitenFlg=' + vHeitenFlg;

    <% If apstrWkComType = CON_SV Then %>
        xPage = 'tafb33'
    <% Else %>
        xPage = 'tafb30'
    <% End If %>
    frmMovePageTEFB30 = window.open("../../../food/ta/" + xPage + "/default.asp?hidStartMode=2" + jData
					, "WindowTEFB30"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    frmMovePageTEFB30.focus();
    frmMovePageTEFB30.submit();
    
}

<%'
'************************************************************************
'*  JS関数名    : asMovePageTBF050
'*  機能概要    : 画面遷移処理(TBF050)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
%>
function asMovePageTBF050() {
    frmMovePageTBF050.submit();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asGetDiff
'*  機能概要    : 日付の範囲を求める
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
%>
function asGetDiff(vDateFrom, vDateTo) {
    var xDateFrom = new Date(vDateFrom);
    var xDateTo = new Date(vDateTo);
    
    var xMsDiff = xDateTo.getTime() - xDateFrom.getTime();
    var xDaysDiff = Math.floor(xMsDiff / (1000 * 60 * 60 * 24));
    
    return ++xDaysDiff;
}

<%'
'************************************************************************
'*  JS関数名    : asGetAllSelect
'*  機能概要    : セレクトボックスの全ての値を取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.1.19 新規作成 by 江崎
'************************************************************************
%>
function asGetAllSelect() {
    <%' 全店を取得 '%>
    var xAllTenpo='';
    xAllTenpo = "<% cwStr(apintDefaultTenpoIndex) %>";
    $("#hidAllTenpo").val(xAllTenpo);

    <%' 全業態を取得 '%>
    var xAllGyotai='';
    xAllGyotai = "<% cwStr(apintDefaultGyotaiCd) %>";
    $("#hidAllGyotai").val(xAllGyotai);

    <%' 全地区を取得 '%>
    var xAllChiku='';
    xAllChiku = "<% cwStr(apintDefaultChikuCd) %>";
    $("#hidAllChiku").val(xAllChiku);
}

// -->
</script>
<%
End Sub
%>

