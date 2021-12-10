<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    '科目セレクトを使用
    Call csIncludeKamokuSelectHeader_Param("lngKamoku", agblnDebugMode)
    '仕入先セレクト・検索レイヤを使用
    Call csIncludeShiiresaki_thf020_SelectHeader_Param("strShiiresakiHaisou", agblnDebugMode)
    Call csIncludeShiiresaki_thf020_SearchHeader_Param(True, agblnDebugMode)
    '仕入先配送パターンセレクトを使用
    Call csIncludeShiiresakiHaisouPattern_thf040_SelectHeader_Param("lngHaisouPattern", agblnDebugMode)
    '企業食材検索レイヤを使用
    Call csIncludeKigyoShokuzaiSearchHeader_Param(True, agblnDebugMode)
    '業態セレクト・検索レイヤを使用
    Call csIncludeGyotaiSelectHeader_Param("strGyotai", agblnDebugMode)
    Call csIncludeGyotaiSearchHeader_Param(True, agblnDebugMode)
    '地区セレクト・検索レイヤを使用
    Call csIncludeChikuSelectHeader_Param("strChiku", agblnDebugMode)
    Call csIncludeChikuSearchHeader_Param(True, agblnDebugMode)
    '店舗セレクト・検索レイヤを使用
    Call csIncludeTenpoSelectHeader_Param("strTenpo", agblnDebugMode)
    Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    '食の安心情報レイヤを使用
    Call csIncludeSafetyFoodInfoLayer(agblnDebugMode)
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
var apNouhinDate;
var apModified;
var apExistsNotUpdatedOuter;
var apCaluculateTable;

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
    apKensakuParameter.addCookieDef("lngSortOrder");
    apKensakuParameter.addCookieDef("blnWithoutNoOrderbook");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apNouhinDate = cfCreateDateObj("dateNouhinDate", "納品日");
    apNouhinDate.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apNouhinDate.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    <%'カレンダーの位置設定を殺してcfOpenPopupの自動調整を有効にする'%>
    csSetPosition = function(){};
    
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
        case "imgCmdOrderEnteredSearch":    <%'『発注入力済検索』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            if (apModified) {
                <%'入力途中のデータが存在します。\n新たに検索実行するとそのデータがクリアされますがよろしいですか？'%>
                if (!confirm("<% cwStr(MSG_COMF006) %>")) {
                    break;
                }
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch(xName);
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
        case "imgNouhinDate_Calender":  <%' 『納品日』（カレンダー） '%>
            apNouhinDate.showCalendar();
            $("#divCalender").css("left", "350px");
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
    
    <%'現在時刻の定期更新'%>
    var xMomentServerDateTime = moment("<% cwStr(apstrServerDateTime) %>", "YYYY/MM/DD HH:mm:ss");
    var $xCurrentTimeMain = $("#idCurrentTimeMain");
    setInterval(function() {
        xMomentServerDateTime.add(1, "seconds");
        $xCurrentTimeMain.text(xMomentServerDateTime.format("HH:mm"));
    }, 1000);
    
    <%'仕入先セレクト'%>
    $(document).on("change", "#strShiiresakiHaisou", asChangeShiiresakiHaisou);
    <%'コードによる食材検索(Enter押下時)'%>
    $("#strKigyoShokuzaiSearch").keydown(function(e) {
        if (cfIsKeyPressEnter(e)) {
            asSearchShokuzaiByCode();
        }
    });
    <%'部門コード・指定方法'%>
    $(document).on("click", "#idBumonCdShiteiMethod input[name=lngBumonCdShiteiMethod]", asChangeBumonCdShiteiMethod);
    <%'部門設定なし'%>
    $(document).on("click", "#blnOnlyNoBumon", asChangeOnlyNoBumon);
    <%'カレンダーの設定'%>
    $(document).on("change", "#dateNouhinDate_Y, #dateNouhinDate_M, #dateNouhinDate_D", apNouhinDate.setWeekName);
    <%'食の安心情報レイヤ表示'%>
    $(document).on("click", "#idShokuzaiNameLink", asOpenPopupSafetyFoodLayer);
    <%'明細編集'%>
    $(document).on("keydown", "#tblMeisai_Meisai input.curHacchuAmount", function(e){
        if (cfIsKeyPressEnter(e)) {
            <%'Enter押下時'%>
            var $curHacchuAmount = $("#tblMeisai_Meisai input.curHacchuAmount");
            var xNextIdx = $curHacchuAmount.index(this) + 1;
            if (xNextIdx < $curHacchuAmount.length) {
                <%'次の発注量へフォーカス移動'%>
                $(this).blur();
                $curHacchuAmount.eq(xNextIdx).focus().select();
            } else {
                $(this).change();
                $(this).blur();
                if ($("#imgPageNext_MeisaiSearch").css("visibility") == "visible") {
                    <%'次ページボタンへフォーカス移動'%>
                    $("#idPageNext_MeisaiSearch").focus();
                }
            }
            return false;
        } else {
            return true;
        }
    });
    $(document).on("focus blur", "#tblMeisai_Meisai input.curHacchuAmount", asOnChangeHacchuAmount);
    
    <%'ﾒﾆｭｰに戻る・閉じるボタンの処理を上書き'%>
    var xConfirmDefault  = "<% Response.Write Replace(MSG_COMF001, "{0}", "本部発注入力") %>";
    var xConfirmModified = "入力途中のデータが存在します。\n本部発注入力を終了してよろしいですか？";
    $("#imgBackToMenu").attr("onclick", false);
    $("#imgClose").attr("onclick", false);
    $("#imgBackToMenu").click(function () {
        var xConfirmMessage = apModified ? xConfirmModified : xConfirmDefault;
        if(confirm(xConfirmMessage)) {
            frmMenu.submit();
        }
    });
    $("#imgClose").click(function () {
        var xConfirmMessage = apModified ? xConfirmModified : xConfirmDefault;
        if(confirm(xConfirmMessage)) {
            window.close();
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
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("input[name=lngSortOrder]").val([csLoadCookie("lngSortOrder", <% cwStr(aplngSortOrder) %>)]);
    $("#blnWithoutNoOrderbook").val([csLoadCookie("blnWithoutNoOrderbook", <% cwStr(cfIIf(apblnWithoutNoOrderbook, 1, 0)) %>)]);
    <%'表示制御 '%>
    asChangeBumonCdShiteiMethod();
    asChangeOnlyNoBumon();
    apNouhinDate.setWeekName();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        asToggleHeaderLock(false);
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdOrderEnteredSearch]").show();
        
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
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput(){
    var $xObj;
    var $xObj2;
    
    <%'納品日：日付妥当性チェック・過去日付チェック '%>
    var $xDateY = $("#dateNouhinDate_Y");
    var $xDateM = $("#dateNouhinDate_M");
    var $xDateD = $("#dateNouhinDate_D");
    if ($xDateY.val() != "" && $xDateM.val() != "" && $xDateD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
            return false;
        }
    }
    if (cfGetDateByKey("dateNouhinDate") < $("#idSelect_Common_KitenDay").val()) {
        alert("過去日付は入力できません。");
        $xDateY.focus();
        return false;
    }
    
    <%'食材指定：必須チェック '%>
    if ($("#strKigyoShokuzai").val() == "") {
        alert(cfReplaceMessage(MSG_ERR001, "食材"));
        $("#strKigyoShokuzaiSearch").focus();
        return false;
    }
    
    <%'業態名：必須チェック '%>
    $xObj = $("#strGyotai");
    if ($xObj.val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, "業態名"));
        $xObj.focus();
        return false;
    }
    
    <%'地区名：必須チェック '%>
    $xObj = $("#strChiku");
    if ($xObj.val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, "地区名"));
        $xObj.focus();
        return false;
    }
    
    <%'店舗名：必須チェック '%>
    $xObj = $("#strTenpo");
    if ($xObj.val() == null) {
        alert(cfReplaceMessage(MSG_ERR001, "店舗名"));
        $xObj.focus();
        return false;
    }
    if ($("#idBumonCdText").size()) {
        <%'部門コード：コードチェック・半角文字数チェック(4)・大小比較チェック '%>
        var xMethod = $("#idBumonCdShiteiMethod input[name=lngBumonCdShiteiMethod]:checked").val();
        switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            $xObj = $("#strBumonCdFrom");
            $xObj2 = $("#strBumonCdTo");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateIsCode_jQueryObj($xObj)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj, 4)) {
                return false;
            }
            if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
                cfValidateSQL_jQueryObj($xObj2);
                if (!cfValidateIsCode_jQueryObj($xObj2)) {
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 4)) {
                    return false;
                }
                if ($xObj.val() != "" && $xObj2.val() != "") {
                    if ($xObj.val()-0 > $xObj2.val()-0) {
                        alert("部門コードの範囲指定が誤っています");
                        $xObj.focus();
                        return false;
                    }
                }
            } else {
                $xObj2.val("");
            }
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            $xObj = $("#strBumonCd");
            $xObj2 = $("#strBumonCdTemp");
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
                    if (!cfValidateHankakuLength_jQueryObj($xObj2, 4)) {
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
            xArray = _.map(xArray, function(str) {return "" + (str - 0)});
            $xObj.val(xArray.join("\n"));
            break;
        }
        <%'部門名称：禁則チェック・全角文字数チェック(50)'%>
        $xObj = $("#strBumonName");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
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
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
    asAdjustMeisaiLayout();
}
<%'
'************************************************************************
'*  JS関数名    : asToggleHeaderLock
'*  機能概要    : 明細画面用のヘッダ固定のON/OFF処理
'*  引数        : vFlg：true:ヘッダ固定を有効にする(明細画面)、false:ヘッダ固定を無効にする(その他画面)
'*  備考        : PCで利用の前提
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asToggleHeaderLock(vFlg) {
    if (vFlg) {
        <%'固定する'%>
        $("div.divCommand").removeClass("divCommandLock");
        $("div.divHeader, #divWrapKensaku, #idCommonMessageBlock, #divMeisai_Head, #divMeisai_TableHeader").addClass("headerLock");
        asAdjustMeisaiLayout();
        <%'windowスクロールに合わせてテーブルヘッダも疑似スクロールさせる'%>
        $(window).scroll(function(){
            $("#divMeisai_TableHeader").css("left", -$(window).scrollLeft()+10);
        });
    } else {
        <%'解除する'%>
        $("div.divCommand").addClass("divCommandLock");
        $("div.divHeader, #divWrapKensaku, #idCommonMessageBlock, #divMeisai_Head, #divMeisai_TableHeader").removeClass("headerLock");
        $("#divWrapKensaku").css("width", "auto");
        $(window).scroll(function(){
        });
    }
}
<%'
'************************************************************************
'*  JS関数名    : asAdjustMeisaiLayout
'*  機能概要    : 明細画面のレイアウト調整処理
'*  引数        : 無し
'*  備考        : PCで利用の前提
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asAdjustMeisaiLayout() {
    if ($("#divMeisai_Head").css("display") == "block") {
        <%'各ブロック要素の高さを元に、オフセット位置(cssのtop要素)を決定する'%>
        var xHeight = $("div.divHeader").outerHeight(true);
        if ($("#divKensaku").css("display") == "block") {
            xHeight += $("#divWrapKensaku").css("top", xHeight + "px").outerHeight(true);
        }
        if ($("#idCommonMessageBlock").css("display") == "block") {
            xHeight += $("#idCommonMessageBlock").css("top", xHeight + "px").outerHeight(true);
        }
        xHeight += $("#divMeisai_Head").css("top", xHeight + "px").outerHeight(true);
        xHeight += $("#divMeisai_TableHeader").css("top", xHeight + "px").outerHeight(true);
        <%'テーブル明細については、margin-topでオフセット'%>
        $("#tblMeisai_Meisai").css("margin-top", (xHeight - 5) + "px");
        <%'スクロール時のテーブル明細が透けないように、幅を調整する'%>
        var xWidth = $("#tblMeisai_Meisai").width();
        if (xWidth < 1090 && $("#blnShowKeikakuWarn").val()) {
            $("#divWrapKensaku, #divMeisai_Head").css("width", "1090px");
        } else {
            $("#divWrapKensaku, #divMeisai_Head").css("width", xWidth + "px");
        }
        $("#divMeisai_TableHeader").css("width", (xWidth + 1) + "px");
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShiiresakiHaisou
'*  機能概要    : 仕入先セレクトの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asChangeShiiresakiHaisou() {
    var xValue = $("#strShiiresakiHaisou").val();
    if (xValue) {
        switch (xValue.substring(0,1)-0) {
        case 1:
            $("#lngShiiresaki").val(xValue.substring(1)-0);
            $("#lngHaisou").val(0);
            break;
        case 2:
            $("#lngShiiresaki").val(0);
            $("#lngHaisou").val(xValue.substring(1)-0);
            break;
        }
    }
    $("#strKigyoShokuzai").val("");
    $("#lblKigyoShokuzaiName").text("");
}
<%'
'************************************************************************
'*  JS関数名    : asSearchShokuzaiByCode
'*  機能概要    : コードによる食材検索
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asSearchShokuzaiByCode() {
    var $xObj = $("#strKigyoShokuzaiSearch");
    if ($xObj.val() == "") {
        return;
    }
    <%'コード：コードチェック・半角文字数チェック(13)'%>
    if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
        return;
    }
    if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
        return;
    }
    <%' 設定クリア '%>
    $("#strKigyoShokuzai").val("");
    $("#lblKigyoShokuzaiName").text("");
    <%' Ajax実行 '%>
    afAjaxWaitShow()
    var xDataMap = {
         "strLogName"    : agstrLogName
        ,"lngKigyoCd"    : aplngLogonKigyoCd
        ,"lngShiiresaki" : $("#lngShiiresaki").val()
        ,"lngHaisou"     : $("#lngHaisou").val()
        ,"strShokuzaiCd" : $xObj.val()
        ,"strTargetDate" : cfGetDateByKey("dateNouhinDate")
    };
    csAspitAjaxJSON({
         name       : "asSearchShokuzaiByCode"
        ,url        : "../thf040/kensakuAjax_searchShokuzai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch(json.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                $("#strKigyoShokuzai").val(json.strShokuzaiCd);
                $("#lblKigyoShokuzaiName").text(json.strShokuzaiName);
                break;
            case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                <%' データ無し '%>
                alert("<% Response.Write MSG_INF007 %>");
                break;
            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                <%' エラー（リトライ可能） '%>
                alert("<% Response.Write Replace(afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE),"<br>","\n") %>");
                break;
            default:
                <%' エラー '%>
                asToggleDivKensaku(false);
                asToggleHeaderLock(false);
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asToggleDivKensaku(false);
            asToggleHeaderLock(false);
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : asChangeBumonCdShiteiMethod
'*  機能概要    : 部門コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asChangeBumonCdShiteiMethod() {
    var xBumonCdShiteiMethod = $("#idBumonCdShiteiMethod input[name=lngBumonCdShiteiMethod]:checked").val();
    switch (xBumonCdShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strBumonCdFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strBumonCdTo").prop("disabled", true).addClass("txtDisabled");
        $("#strBumonCd").prop("disabled", true).addClass("txtDisabled");
        $("#idBumonCdTextArea").hide();
        $("#idBumonCdText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strBumonCdFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strBumonCdTo").prop("disabled", true).addClass("txtDisabled");
        $("#strBumonCd").prop("disabled", false).removeClass("txtDisabled");
        $("#idBumonCdText").hide();
        $("#idBumonCdTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strBumonCdFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strBumonCdTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strBumonCd").prop("disabled", true).addClass("txtDisabled");
        $("#idBumonCdTextArea").hide();
        $("#idBumonCdText").show();
        break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeOnlyNoBumon
'*  機能概要    : 部門設定なしの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asChangeOnlyNoBumon() {
    $("td.bumonSetting").prop("disabled", $("#blnOnlyNoBumon").prop("checked"));
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : vName : "imgCmdSearch":検索実行、"imgCmdOrderEnteredSearch":発注入力済検索
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asMeisaiSearch(vName) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["strKensakuType"] = vName;
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    apModified = false;
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../thf040/kensakuLoad_meisai.asp"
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
        <%'再計算用管理テーブル初期化'%>
        try {
            apCaluculateTable = $.parseJSON($("#idJsonArea_Meisai").text());
        } catch (e) {
            <%' エラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            asAdjustMeisaiLayout();
            break;
        }
        <%'科目名称の表示制御'%>
        if ($("#hidKamoku").val() > 0) {
            $("#idKamokuName").show();
            $("#idKamokuNameMain").text($("#lngKamoku option[value='" + $("#hidKamoku").val() + "']").text());
        } else {
            $("#idKamokuName").hide();
        }
        <%'明細Div・コマンドボタンを表示 '%>
        $("#divMeisai").show();
        $("img[name=imgCmdUpdate]").show();
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
        apMeisaiParameter.initialize();
        apMeisaiParameter.addFormDefById("strWorkCreateDate");
        apMeisaiParameter.addFormDefById("strKensakuType");
        apMeisaiParameter.addFormDefById("lngRecordCnt");
        apMeisaiParameter.addFormDefById("lngRcdNumber");
        apMeisaiParameter.addFormDefById("hidMaxRowIdx");
        for (var xIdx = 0; xIdx <= apCaluculateTable.lngMaxRowIdx ; xIdx++) {
            apMeisaiParameter.addFormDefById("curHacchuAmount_" + xIdx);
            apMeisaiParameter.addFormDefById("lngTenpoCd_" + xIdx);
            apMeisaiParameter.addFormDefById("lngBumonCd_" + xIdx);
            apMeisaiParameter.addFormDefById("lngKamokuCd_" + xIdx);
            apMeisaiParameter.addFormDefById("lngShiiresakiCd_" + xIdx);
            apMeisaiParameter.addFormDefById("lngHaisouBumonCd_" + xIdx);
            apMeisaiParameter.addFormDefById("lngHaisouPatternCd_" + xIdx);
        }
        apExistsNotUpdatedOuter = ($("#hidExistsNotUpdated").val() == "True");
        if (apExistsNotUpdatedOuter) {
            apModified = true;
        } else {
            apModified = false;
            $("#tblMeisai_Meisai span.notUpdated").each(function() {
                if ($(this).css("visibility") == "visible") {
                    apModified = true;
                }
            });
        }
        asToggleHeaderLock(true);
        $("#tblMeisai_Meisai input.curHacchuAmount").eq(0).focus().select();
        asConsoleLog("明細ParameterObjの初期化完了");
        break;
    case <% cwStr(P_CON_RESULT_CODE_NO_TENPO) %>:
        <%' 発注可能な店舗無し '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_NO_TENPO) %>");
        asToggleHeaderLock(false);
        break;
    case <% cwStr(P_CON_RESULT_CODE_NO_HAISOU_PATTERN) %>:
        <%' 配送パターン無し '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_NO_HAISOU_PATTERN) %>");
        asToggleHeaderLock(false);
        break;
    case <% cwStr(P_CON_RESULT_CODE_NO_TENPO_HAISOU_PATTERN) %>:
        <%' 店舗・配送パターン無し '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_NO_TENPO_HAISOU_PATTERN) %>");
        asToggleHeaderLock(false);
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>");
        asToggleHeaderLock(false);
        break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        asToggleHeaderLock(false);
        break;
    }
}
function asMeisaiSearch_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
    asToggleHeaderLock(false);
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
<%
'************************************************************************
'*  JS関数名    : asOnChangeHacchuAmount
'*  機能概要    : 発注量変更時の処理
'*  引数        : 無し
'*  備考        : thisは発注量テキストフィールド
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeHacchuAmount() {
    var xIdx = this.id.substring(16) - 0;
    var $curHacchuAmount = $(this);
    <%'未更新マーク表示判定'%>
    var xHacchuAmount = $curHacchuAmount.val() - 0;
    if (xHacchuAmount == apCaluculateTable.arrRecords[xIdx].DefaultAmount) {
        $("#idNotUpdated_" + xIdx).css("visibility", "hidden");
        if (apExistsNotUpdatedOuter) {
            apModified = true;
        } else {
            apModified = false;
            $("#tblMeisai_Meisai span.notUpdated").each(function() {
                if ($(this).css("visibility") == "visible") {
                    apModified = true;
                }
            });
        }
    } else {
        $("#idNotUpdated_" + xIdx).css("visibility", "visible");
        apModified = true;
    }
    <%'非数値の場合、０とみなす'%>
    if (xHacchuAmount) {
        apCaluculateTable.arrRecords[xIdx].HacchuAmount = xHacchuAmount - 0;
    } else {
        apCaluculateTable.arrRecords[xIdx].HacchuAmount = 0;
    }
    <%'金額の再計算'%>
    apCaluculateTable.arrRecords[xIdx].Kingaku = Math.ceil(apCaluculateTable.arrRecords[xIdx].HacchuAmount * apCaluculateTable.arrRecords[xIdx].HacchuTanka);
    $("#idKingaku_" + xIdx).text(cfNumericToCommaString(apCaluculateTable.arrRecords[xIdx].Kingaku + apCaluculateTable.arrRecords[xIdx].ShimezumiKingaku));
    <%'合計値の再計算'%>
    var xTotalHacchuAmount = apCaluculateTable.Hidden_TotalAmount;
    var xTotalHacchuKingaku = apCaluculateTable.Hidden_TotalKingaku;
    for (var xIdx = 0; xIdx <= apCaluculateTable.lngMaxRowIdx ; xIdx++) {
        xTotalHacchuAmount += apCaluculateTable.arrRecords[xIdx].HacchuAmount + apCaluculateTable.arrRecords[xIdx].ShimezumiAmount;
        xTotalHacchuKingaku += apCaluculateTable.arrRecords[xIdx].Kingaku + apCaluculateTable.arrRecords[xIdx].ShimezumiKingaku;
    }
    $("#idTotalHacchuAmount").text(cfNumericToCommaString(xTotalHacchuAmount));
    $("#idTotalHacchuKingaku").text(cfNumericToCommaString(xTotalHacchuKingaku));
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
    var $xObj;
    for (var xIdx = 0; xIdx <= apCaluculateTable.lngMaxRowIdx ; xIdx++) {
        <%'発注量：数値チェック(7,?)・マイナスチェック・発注量制限チェック '%>
        $xObj = $("#curHacchuAmount_" + xIdx);
        if ($xObj.val() != "") {
            if (!cfValidateIsNumeric2_jQueryObj($xObj, 7, apCaluculateTable.arrRecords[xIdx].DecimalHacchu)) {
                return false;
            }
            if (!cfValidateMinus_jQueryObj($xObj)) {
                return false;
            }
            if (apCaluculateTable.arrRecords[xIdx].LimitAmount > 0) {
                if ($xObj.val() > apCaluculateTable.arrRecords[xIdx].LimitAmount) {
                    alert(apCaluculateTable.arrRecords[xIdx].LimitAmount + "以内で入力してください。");
                    $xObj.focus();
                    return false;
                }
            }
            <%'金額：7桁チェック '%>
            if (apCaluculateTable.arrRecords[xIdx].Kingaku + apCaluculateTable.arrRecords[xIdx].ShimezumiKingaku > 9999999) {
                alert("規定以上の数値を入力しています");
                $xObj.focus();
                return false;
            }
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
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    <%'入力値を検証する '%>
    if (!afValidateInput_MeisaiSearch()) {
        if (vObj.tagName.toLowerCase() == "select") {
            vObj.value = vObj.prevValue;
        }
        return;
    }
    var xlngMeisaiDisplayCount = $("#lngMeisaiDisplayCount").val() - 0;
    var xlngRcdNumber;
    var xlngPageHoukou;
    if (vObj != undefined) {
        switch (vObj.id) {
        case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
            xlngPageHoukou = 2;
            xlngRcdNumber = xlngMeisaiDisplayCount;
            break;
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
            xlngPageHoukou = 2;
            xlngRcdNumber = $("#lngRcdNumber").val();
            break;
        case "lngCurrentPage":              <%'指定ページへ移動'%>
            xlngPageHoukou = 2;
            xlngRcdNumber = xlngMeisaiDisplayCount * ($("#lngCurrentPage").val() - 0);
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
        case "idPageNext_MeisaiSearch":
            xlngPageHoukou = 1;
            xlngRcdNumber = $("#lngRcdNumber").val();
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            xlngPageHoukou = 2;
            xlngRcdNumber = xlngMeisaiDisplayCount * ($("#hidMaxPage").val() - 0);
            break;
        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
            xlngPageHoukou = 2;
            xlngRcdNumber = xlngMeisaiDisplayCount;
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
    xDataMap["dateNouhinDate"]   = $("#hidNouhinDate").val();
    xDataMap["lngKamoku"]        = $("#hidKamoku").val();
    xDataMap["strKigyoShokuzai"] = $("#hidKigyoShokuzai").val();
    xDataMap["lngShiiresaki"]    = $("#hidShiiresaki").val();
    xDataMap["lngHaisou"]        = $("#hidHaisou").val();
    xDataMap["lngSortOrder"]     = $("#hidSortOrder").val();
    xDataMap["lngDisplayCount"] = xlngMeisaiDisplayCount;
    xDataMap["lngPageHoukou"] = xlngPageHoukou;
    xDataMap["lngRcdNumber"] = xlngRcdNumber;
    xDataMap["strSourceId"] = vObj.id;
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../thf040/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 明細更新処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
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
    xDataMap["dateNouhinDate"]   = $("#hidNouhinDate").val();
    xDataMap["strKigyoShokuzai"] = $("#hidKigyoShokuzai").val();
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asUpdate_Meisai"
        ,url        : "../thf040/kensakuLoad_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%'明細Divを表示 '%>
            $("#divMeisai").show();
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
            asToggleHeaderLock(false);
            afAjaxWaitHide();
            apCaluculateTable = {};
            apModified = false;
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupSafetyFoodLayer
'*  機能概要    : 食の安心情報レイヤ表示(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupSafetyFoodLayer() {
    var xShokuzaiCd = $("#hidShokuzaiCd").val();
    var xShokuzaiName = $("#hidShokuzaiName").val();
    var xShiiresakiCd = $("#hidShiiresakiCd").val();
    var xGyoshaShokuzaiCd = $("#hidGyoshaShokuzaiCd").val();
    asConsoleLog({"食材CD":xShokuzaiCd, "食材名称":xShokuzaiName, "業者CD":xShiiresakiCd, "業者食材CD":xGyoshaShokuzaiCd}, "asOpenPopupSafetyFoodLayer")
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'food\common_t\layer\safetyfoodinfo\SafetyFoodInfoLayer_js.aspを参照'%>
    $.ajaxSetup({timeout:0, type:"POST"});<%'Require For csOpenSafetyFoodInfoLayer'%>
    csOpenSafetyFoodInfoLayer(aplngLogonKigyoCd, 0, <% cwStr(apstrWkComType) %>, aplngFcMode, xShokuzaiCd, xShokuzaiName, xShiiresakiCd, xGyoshaShokuzaiCd, "", {});
}

// -->
</script>
<%
End Sub
%>
