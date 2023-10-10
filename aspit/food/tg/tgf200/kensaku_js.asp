<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応・取扱終了分表示対応 by 吉村
'*              : Rev 16.4.19  棚卸カレンダの仕様変更対応 by 土井
'*              : Rev 16.4.26  No.16_009 棚卸入力検索条件(半製品）追加 『検索条件「半製品区分の「半製品のみ」非活性条件を追加』by 江崎
'*              : Rev.16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev 17.1.11  棚卸カレンダーの初期値選択で未来日を選択しないよう修正 by 末永
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) by 藤本
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 19.4.17  【保守対応】他ユーザ検索実行時のアラート非表示対応(help-3927) by 末永
'*              : Rev 19.9.10 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'*              : Rev 19.11.19 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 20.3.10  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 23.4.06  V2A9-419 iOS16・Android12対応（s-1161）ランクAB_No.6 by 川上
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 16.4.26  No.16_009 棚卸入力検索条件(半製品）追加 『検索条件「半製品区分の「半製品のみ」非活性条件を追加』by 江崎
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) by 藤本
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'************************************************************************
    
        
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If apintFcMode = G_CON_FC_MODE_SEE Then
        '企業セレクト・検索レイヤを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", apblnConst_DebugMode)
        Call csIncludeKigyoSearchHeader_Param(True, apblnConst_DebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("intTenpo", apblnConst_DebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)
    End If
    If apblnExistBumon Then
        '部門セレクト・検索レイヤを使用
        Call csIncludeBumonSelectHeader_Param("intBumon", apblnConst_DebugMode)
        Call csIncludeBumonSearchHeader_Param(True, apblnConst_DebugMode)
    End If
    '発注分類セレクト・検索レイヤ(tg用)を使用
    Call csIncludeHacchuBunrui_tg_SelectHeader_Param("lngHacchuBunrui", apblnConst_DebugMode)
    Call csIncludeHacchuBunrui_tg_SearchHeader_Param(True, apblnConst_DebugMode)
    '食材大分類セレクト・検索レイヤを使用
    Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("intDaiBunrui", apblnConst_DebugMode)
    Call csIncludeDaiBunruiSearchHeader_Param(True, apblnConst_DebugMode)
    '食材中分類セレクト・検索レイヤを使用
    Call csIncludeShokuzaiChuBunruiSelectHeader_Param("intChuBunrui", apblnConst_DebugMode)
    Call csIncludeChuBunruiSearchHeader_Param(True, apblnConst_DebugMode)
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
var apTanaoroshiDate;
var apZaikoShimeZumiDate;
var apInputNumber;
var aparrMeisaiData;
var apintKessanDay;
var apintGatsudoFlg;
var apobjZaikoCtl;
var aparrTanaCalendar;
var apblnTanaoroshiDateList_LoadFlag = false;
var apblnModified;
var apstrEvent;
<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    <%
    '---------------------------------------------------'
    ' ブラウザ閉じる押下時の処理                        '
    '---------------------------------------------------'
    %>
    $(window).on('beforeunload', function() {
        asUpdate_EditFlgOff();
        return ;
    });
});
$(function(){
    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
    <%'ParameterObj取得'%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addCookieDef("intDisplayCount");
    apKensakuParameter.addCookieDef("intSortOrder");
    apKensakuParameter.addCookieDef("intShowShokuzaiCode");
    apKensakuParameter.addCookieDef("intKigyoShokuzaiCodeShiteiMethod");
    apKensakuParameter.addCookieDef("intHanseihinKubun");
    apKensakuParameter.addCookieDef("intIncludeKeihiKamokuShokuzai");
    apKensakuParameter.addCookieDef("blnShowOnlyZaikoPositive");
    apKensakuParameter.addCookieDef("blnFilterNoUseShokuzai");
    apKensakuParameter.addCookieDef("intMonthOfNoUseForFilter");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apTanaoroshiDate = cfCreateDateObj("dateTanaoroshiDate", "棚卸実施日");
    apZaikoShimeZumiDate = cfCreateDateObj("dateZaikoShimeZumiDate", "在庫締済み日");
    if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
        <%'数値入力用オブジェクト取得'%>
        apInputNumber = new InputNumber();
        apInputNumber.addInput("lblAmount", {"fieldId": "intAmount", "intlength":9, "declength":3, "AllowNegative":false, "name":"棚卸数量"});
    }
    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $(document).on("click", "img.img_button", function() {

        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        apstrEvent = $(this).attr("name");
        switch (apstrEvent) {
        case "imgCmdSearch":    <%'『検索実行』（コマンド） '%>

            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
                        
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'半製品区分クッキー値取得 '%>
            var xHaseihinKubunCookieValue = csLoadCookie("intHanseihinKubun", <% cwStr(P_CON_HANSEIHIN_KUBUN_ALL) %>);

            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'半製品区分制御機能使用ﾌﾗｸﾞ[使用する]・店舗ログイン時、検索時選択値をクッキー保存しない'%>
            if (apblnIsTenpo) {
                if (apobjZaikoCtl.blnHanseihinControlFlg) {
                    csSaveCookie("intHanseihinKubun", xHaseihinKubunCookieValue);
                }
            }
            
            <%'検索実行 '%>
            if ($("#strWorkCreateDate").val() != undefined) {        
                asMeisaiSearchWithEditFlgOff();
            } else {
                asMeisaiSearch();
            }

            break;
        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力値を検証する '%>
            if (!afValidateForUpdate()) {
                break;
            }
            
            <%'明細更新実行 '%>
            asUpdate_Meisai();

            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgTanaoroshiDate_Calender":  <%' 『棚卸実施日』（カレンダー） '%>
            apTanaoroshiDate.showCalendar();
            break;
        case "imgZaikoShimeZumiDate_Calender":  <%' 『在庫締済み日』（カレンダー） '%>
            apZaikoShimeZumiDate.showCalendar();
            break;
            case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        }
        var xId = $(this).attr("id");
        switch (xId) {
            case "imgBackToMenu":    <%'『メニューへ戻る』 '%>
                asUpdate_EditFlgOff();
                break;
            case "imgClose":    <%'『閉じる』 '%>
                asUpdate_EditFlgOff();
                break;
         }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    if (cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) || cfEqDeviceType(G_CON_DEVICE_TABLET)) {
        
        <%'トップ・メニュー押下時の確認関数を書き換え'%>
        apConfirmForBackToMenu = (function(vConfirmForBackToMenuOriginal) {
            return function() {
                if (apblnModified) {
                    //未更新データ有り
                    return confirm(MSG_COMF010);
                } else {
                    return vConfirmForBackToMenuOriginal();
                }
            }
        })(apConfirmForBackToMenu);

        <%'メニューへ'%>
        $("#divArrowBtnMenu").click(function() {
            if (apblnModified) {
                if (!confirm(MSG_COMF010)) {
                    return;
                }
            }
            asUpdate_EditFlgOff();
            asHideMessage();
        });
        <%'TOPへ'%>
        $("#divArrowBtnTop").click(function() {
            if (apblnModified) {
                if (!confirm(MSG_COMF010)) {
                    return;
                }
            }
            asUpdate_EditFlgOff();
            asHideMessage();
        });
        <%'戻る'%>
        $("#divArrowBtnBack").click(function() {
            if (apblnModified) {
                if (!confirm(MSG_COMF010)) {
                    return;
                }
            }
            asUpdate_EditFlgOff();
            asHideMessage();
            $("#idUpdate").hide();
            $("#footer").hide();
            $("#divMeisai").hide().html("");
            asToggleDivKensaku(true);
            $("#divArrowBtnBack").hide();

            apblnModified = false;
        });

        <%'検索実行'%>
        $("#idSearch").click(function() {
            apstrEvent = "imgCmdSearch"
            asHideMessage();
            if (!afValidateInput()) {
                return;
            }
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'半製品区分クッキー値取得 '%>
            var xHaseihinKubunCookieValue = csLoadCookie("intHanseihinKubun", <% cwStr(P_CON_HANSEIHIN_KUBUN_ALL) %>);

            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'半製品区分制御機能使用ﾌﾗｸﾞ[使用する]・店舗ログイン時、検索時選択値をクッキー保存しない'%>
            if (apblnIsTenpo) {
                if (apobjZaikoCtl.blnHanseihinControlFlg) {
                    csSaveCookie("intHanseihinKubun", xHaseihinKubunCookieValue);
                }
            }

            asMeisaiSearch();
        });
        <%'明細更新実行'%>
        $("#idUpdate").click(function() {
            asHideMessage();
            if (!afValidateForUpdate()) {
                return;
            }
            $("#idUpdate").hide();
            $("#footer").hide();
            asUpdate_Meisai();
        });
        <%'前のデータ'%>
        $("#imgPagePrev_Footer").click(function() {
            $("#idUpdate").hide();
            $("#footer").hide();
            asReDisplay_MeisaiSearch(this)
        });
        <%'次のデータ'%>
        $("#imgPageNext_Footer").click(function() {
            $("#idUpdate").hide();
            $("#footer").hide();
            asReDisplay_MeisaiSearch(this)
        });
    }
    if (cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) {
        <%'iPhoneでは$(document).on()では動かないので仕込む'%>
        $("#imgKigyoSearchAreaOpenerSecond").click(function(){$(".KigyoSearchAreaOpenerSecond").trigger("click");});
        $("#imgTenpoSearchAreaOpenerSecond").click(function(){$(".TenpoSearchAreaOpenerSecond").trigger("click");});
        $("#imgBumonSearchAreaOpenerSecond").click(function(){$(".BumonSearchAreaOpenerSecond").trigger("click");});
        $("#imgHacchuBunrui_tg_SearchAreaOpenerSecond").click(function(){$(".HacchuBunrui_tg_SearchAreaOpenerSecond").trigger("click");});
        $("#imgDaiBunruiSearchAreaOpenerSecond").click(function(){$(".DaiBunruiSearchAreaOpenerSecond").trigger("click");});
        $("#imgChuBunruiSearchAreaOpenerSecond").click(function(){$(".ChuBunruiSearchAreaOpenerSecond").trigger("click");});
    }
    <%'発注分類セレクト変更時処理'%>
    $("#lngHacchuBunrui").change(function(){
        $("#blnShowOnlyZaikoPositive, #blnFilterNoUseShokuzai").prop("disabled", ($(this).val() == 0));
        $("#blnFilterNoUseShokuzai").trigger("change");
    });
    <%'当月を含む過去Ｎヶ月で動きのある食材を表示 '%>
    $("#blnFilterNoUseShokuzai").change(function(){
        $("#intMonthOfNoUseForFilter").prop("disabled", ($("#lngHacchuBunrui").val() == 0) || !$(this).prop("checked"));
    });
    <% If apblnExistBumon And apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon = 1 Then %>
    if (apintFcMode != <% cwStr(G_CON_FC_MODE_SEE) %>) {
        <%'部門変更時に発注分類セレクトが変更されるように手動で紐付'%>
        $("#intBumon").change(function() {
            cfLoadSelect_lngHacchuBunrui();
        });
    }
    <% End If %>
    <%'棚卸実施日リストの更新'%>
    if (apblnIsTenpo) {
        apintKessanDay = <% cwStr(apintKessanDay) %>;
        apintGatsudoFlg = <% cwStr(apintGatsudoFlg) %>;
        apobjZaikoCtl = <% Response.Write apobjZaikoCtl.stringifyJSON() %>;
        aparrTanaCalendar = <% Response.Write afStringifyJSON_TanaoroshiCalendarInfo() %>;
        asRefreshTanaoroshiDateListSub();
        <% If apblnExistBumon Then %>
        cfLoadSelect_intBumon();
        <% End If %>
        <% If apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon <> 1 Or Not apblnExistBumon Then %>
        cfLoadSelect_lngHacchuBunrui();
        <% End If %>
    } else {
        $("#intTenpo").change(function() {
            <%'店舗変更時に棚卸実施日を変更'%>
            asRefreshTanaoroshiDateList();
            if (apintFcMode != <% cwStr(G_CON_FC_MODE_SEE) %>) {
                <%'店舗変更時に部門または発注分類セレクトが変更されるように手動で紐付'%>
                <% If apblnExistBumon Then %>
                cfLoadSelect_intBumon();
                <% End If %>
                <% If apobjHacchuControl.lngHacchuBunruiDispCtrl_Bumon <> 1 Or Not apblnExistBumon Then %>
                cfLoadSelect_lngHacchuBunrui();
                <% End If %>
            }
        });
    }
    <%'リセット時処理に部門セレクト・発注分類セレクトの初期化前処理を紐付'%>
    $("#frmKensaku").bind("reset", function() {
        <% If apblnExistBumon Then %>
        cfOnReset_intBumon(false);
        <% End If %>
        cfOnReset_lngHacchuBunrui(false);
    });
    $("#blnIsEndOfMonthTanaoroshi").click(asChangeIsEndOfMonthTanaoroshi);
    $("#idTanaoroshiCalendar").click(asOpenPopupTanaoroshiCalendarLayer);
    $("#blnEnableZaikoShimeZumiDate").click(asChangeEnableZaikoShimeZumiDate);
    <%'コード・指定方法 '%>
    $("#idKigyoShokuzaiCodeShiteiMethod input[name=intKigyoShokuzaiCodeShiteiMethod]").click(asChangeKigyoShokuzaiCodeShiteiMethod);
    <%'カレンダーの設定 '%>
    $("#dateTanaoroshiDate_Y, #dateTanaoroshiDate_M, #dateTanaoroshiDate_D").change(apTanaoroshiDate.setWeekName);
    $("#dateZaikoShimeZumiDate_Y, #dateZaikoShimeZumiDate_M, #dateZaikoShimeZumiDate_D").change(apZaikoShimeZumiDate.setWeekName);

    <%'半製品区分制御機能使用ﾌﾗｸﾞによる検索条件「半製品区分」の制御(店舗ログイン時のみ)'%>
    <%'「食材のみ」のみ選択'%>
    if (apblnIsTenpo) {
        if (apobjZaikoCtl.blnHanseihinControlFlg) {
            $("#intHanseihinKubun_<% cwStr(P_CON_HANSEIHIN_KUBUN_ALL) %>").prop("disabled", true);
            $("#intHanseihinKubun_<% cwStr(P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY) %>").prop("disabled", false);
            $("#intHanseihinKubun_<% cwStr(P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY) %>").prop("disabled", true);
            $("input[name=intHanseihinKubun]").val([<% cwStr(P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY) %>]);
        }
    }

    <%'表示初期化処理 '%>
    asInitialize(false);
    <% If apintPageMove = 1 Then '画面遷移してきた' %>
    var xFuncMeisaiSearch = function() {
        var xEnableSearch = true;
        var xintBumon_LoadFlag = <% cwStr(cfIIf(apblnExistBumon, "ag_intBumon_LoadFlag", "false")) %>
        if (apintFcMode == <% cwStr(G_CON_FC_MODE_SEE) %>) {<%'FCジー'%>
            if (ag_lngKigyo_LoadFlag || ag_intTenpo_LoadFlag || apblnTanaoroshiDateList_LoadFlag || xintBumon_LoadFlag || ag_lngHacchuBunrui_LoadFlag) {
                xEnableSearch = false;
            }
            if (ag_lngKigyo_LoadFlag || ag_intDaiBunrui_LoadFlag || ag_intChuBunrui_LoadFlag) {
                xEnableSearch = false;
            }
        } else if (!apblnIsTenpo) {<%'企業本部'%>
            if (ag_intTenpo_LoadFlag || xintBumon_LoadFlag || ag_lngHacchuBunrui_LoadFlag) {
                xEnableSearch = false;
            }
            if (apblnTanaoroshiDateList_LoadFlag) {
                xEnableSearch = false;
            }
            if (ag_intDaiBunrui_LoadFlag || ag_intChuBunrui_LoadFlag) {
                xEnableSearch = false;
            }
        } else {<%'店舗'%>
            if (xintBumon_LoadFlag || ag_lngHacchuBunrui_LoadFlag) {
                xEnableSearch = false;
            }
            if (apblnTanaoroshiDateList_LoadFlag) {
                xEnableSearch = false;
            }
            if (ag_intDaiBunrui_LoadFlag || ag_intChuBunrui_LoadFlag) {
                xEnableSearch = false;
            }
        }
        if (xEnableSearch) {
            asMeisaiSearch();
        } else {
            setTimeout(xFuncMeisaiSearch, 50);
        }
    }
    xFuncMeisaiSearch();
    <% End If %>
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
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% cwStr(apintDisplayCount) %>));
    <%'表示制御 '%>
    asChangeIsEndOfMonthTanaoroshi();
    asChangeKigyoShokuzaiCodeShiteiMethod();
    apTanaoroshiDate.setWeekName();
    apZaikoShimeZumiDate.setWeekName();
    $("#blnFilterNoUseShokuzai").trigger("change");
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
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 17.1.11  棚卸カレンダーの初期値選択で未来日を選択しないよう修正 by 末永
'*              : Rev 19.9.10 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'************************************************************************
%>
function afValidateInput() {
    if (!apobjZaikoCtl) {
        alert("<% Response.Write Replace(MSG_INF005, "{0}", "在庫基本") %>");
        csFocus($("#lngKigyo"));
        return false;
    }
    var xConfirmMessage = "";
    var xTanaoroshiDate;                //棚卸終了日取得用
    var xTanaoroshiGatsudo;             //棚卸実施日の指定年月日取得用
    var xRequireValidateWeek = false;   
    var xSysDate = apobjZaikoCtl.strSystemDate; //システム日付取得

    if (apobjZaikoCtl.blnShow_idNotUseTanaoroshiCalendar) {
        <%'棚卸実施日：日付妥当性チェック・未来日チェック '%>
        var $xFromY = $("#dateTanaoroshiDate_Y");
        var $xFromM = $("#dateTanaoroshiDate_M");
        var $xFromD = $("#dateTanaoroshiDate_D");
        if (apobjZaikoCtl.intMonthEndTanaKubun == <% cwStr(P_CON_MONTH_END_TANA_KUBUN_EXEC_END_ONLY) %> || $("#blnIsEndOfMonthTanaoroshi").prop("checked")) {
            <%'年月のみ・棚卸実施日を算出し未来日チェック'%>
            if ($xFromY.val() == "" || $xFromM.val() == "") {
                alert(cfReplaceMessage(MSG_ERR001, "棚卸実施日"));
                csFocus($xFromY);
                return false;
            }

            //入力フォームから指定年月を取得
            xTanaoroshiGatsudo = $xFromY.val() + "/" + $xFromM.val(); 
            //指定年月から棚卸範囲の終了日を取得
            xTanaoroshiDate = cfGetGetudoDate(xTanaoroshiGatsudo + "/01", apintKessanDay, apintGatsudoFlg).substr(10,10);
            //指定月度、本日月度取得
            var xTanaoroshiTodayDate;
            var xTanaoroshiSystemDate;
            xTanaoroshiGetsudo = cfGetGetudo(xTanaoroshiDate.substr(0,4),xTanaoroshiDate.substr(5,2),xTanaoroshiDate.substr(8,2), apintKessanDay, apintGatsudoFlg);
            xTanaoroshiTodayGetsudo = cfGetGetudo(xSysDate.substr(0,4),xSysDate.substr(5,2),xSysDate.substr(8,2),apintKessanDay, apintGatsudoFlg);
            
            <%'未来日入力"許可"の未来日チェック'%>
            if (apobjZaikoCtl.blnTanaorosiEndMonthFutureDayPermission == 1) {
                if (xTanaoroshiTodayGetsudo < xTanaoroshiGetsudo) { 
                    alert("棚卸実施日は当月度以内を指定してください");
                    csFocus($xFromY);
                    return false
                }
                if ( xTanaoroshiTodayGetsudo == xTanaoroshiGetsudo && xTanaoroshiDate != xSysDate) {
                        xConfirmMessage = "本日は月末日ではありませんが、月末の棚卸入力を実施しますか？"
                }
            }else {
                <%'未来日入力"未許可"の未来日チェック'%>
                if (!cfValidateNotFutureDate_ByVal(xTanaoroshiDate.substr(0,4), xTanaoroshiDate.substr(5,2), xTanaoroshiDate.substr(8,2))) {
                    alert("未来日は入力できません");
                    csFocus($xFromY);
                    return false;
                }
            }            
        } else {
            <%'年月日が有効・必須チェック＆日付妥当性チェック＆未来日チェック'%>
            if ($xFromY.val() == "" || $xFromM.val() == "" || $xFromD.val() == "") {
                alert(cfReplaceMessage(MSG_ERR001, "棚卸実施日"));
                csFocus($xFromY);
                return false;
            }
            if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
                return false;
            }
            if (!cfValidateNotFutureDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
                return false;
            }
            xTanaoroshiDate = $xFromY.val() + "/" + $xFromM.val() + "/" + $xFromD.val();
            xTanaoroshiGatsudo = cfGetGetudo($xFromY.val(), $xFromM.val(), $xFromD.val(), apintKessanDay, apintGatsudoFlg);
            if (xTanaoroshiDate != cfGetGetudoDate(xTanaoroshiGatsudo + "/01", apintKessanDay, apintGatsudoFlg).substr(10,10)) {
                xRequireValidateWeek = true;
            }
        }
    }
    if (apobjZaikoCtl.blnShow_idUseTanaoroshiCalendar) {
        if ($("#blnEnableZaikoShimeZumiDate").prop("checked")) {
            <%'在庫締済み日：日付妥当性チェック'%>
            var $xFromY = $("#dateZaikoShimeZumiDate_Y");
            var $xFromM = $("#dateZaikoShimeZumiDate_M");
            var $xFromD = $("#dateZaikoShimeZumiDate_D");
            if ($xFromY.val() == "" || $xFromM.val() == "" || $xFromD.val() == "") {
                alert(cfReplaceMessage(MSG_ERR001, "在庫締済み日"));
                csFocus($xFromY);
                return false;
            }
            if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
                return false;
            }
            xTanaoroshiDate = $xFromY.val() + "/" + $xFromM.val() + "/" + $xFromD.val();
        } else {
            var $xFromY = $("#dateTanaoroshiCalendarDate");<%'フォーカス移動用'%>
            xTanaoroshiDate = $xFromY.val();
            if (xTanaoroshiDate > moment().format("YYYY/MM/DD")) {
                xConfirmMessage = "未来日の棚卸ですが実施しますか？"
            }
        }
        xTanaoroshiGatsudo = cfGetGetudo(xTanaoroshiDate.substr(0,4), xTanaoroshiDate.substr(5,2), xTanaoroshiDate.substr(8,2), apintKessanDay, apintGatsudoFlg);
    }
    <%'棚卸実施日の範囲チェック'%>
    if (apobjZaikoCtl.strShimeYM != "") {
        var xTmpMomemt = moment(apobjZaikoCtl.strShimeYM, "YYYY/MM");
        var xMsg = "";
        if ($("#blnEnableZaikoShimeZumiDate").prop("checked")) {
            if (xTanaoroshiGatsudo > apobjZaikoCtl.strShimeYM) {
                xTmpMomemt = moment(apobjZaikoCtl.strShimeYM, "YYYY/MM");
                xMsg = xTmpMomemt.format("YYYY年MM月度") + "まで在庫締めが行われています。\n在庫締め月度以前の日付を指定してください。"
                alert(xMsg);
                csFocus($xFromY);
                return false;
            }
        } else {
            if (xTanaoroshiGatsudo < apobjZaikoCtl.strShimeYM) {
                xTmpMomemt = xTmpMomemt.add(-1, "months");
                alert(xTmpMomemt.format("YYYY年MM月度") + "以前は表示できません。棚卸一覧にてご確認ください。");
                csFocus($xFromY);
                return false;
            }
            xTmpMomemt = xTmpMomemt.add(2, "months");
            if (xTanaoroshiGatsudo > xTmpMomemt.format("YYYY/MM")) {
                xTmpMomemt = moment(apobjZaikoCtl.strShimeYMNext, "YYYY/MM");
                xMsg = xTmpMomemt.format("YYYY年MM月度") + "の在庫締めが行われていないため、\n指定日付での棚卸入力はできません。\n"
                xMsg += xTmpMomemt.format("YYYY年MM月度") + "～";
                xTmpMomemt = xTmpMomemt.add(1, "months");
                xMsg += xTmpMomemt.format("YYYY年MM月度") + "の棚卸入力のみ可能です。";
                alert(xMsg);
                csFocus($xFromY);
                return false;
            }
        }
    }
    if (xRequireValidateWeek) {
        <%'棚卸実施日の曜日チェック'%>
        var xTanaWeekDay = (new Date(xTanaoroshiDate)).getDay() + 1;
        if (apobjZaikoCtl["intWeekdayTanaKubun" + xTanaWeekDay] != 1) {
            switch (apobjZaikoCtl.intWeekTanaExecKubun) {
            case <% cwStr(P_CON_WEEK_TANA_EXEC_KUBUN_WEEKLY_FIXED) '曜日指定する（固定）' %>:
                alert("指定曜日以外の棚卸実施日は選択できません。");
                csFocus($xFromY);
                return false;
            case <% cwStr(P_CON_WEEK_TANA_EXEC_KUBUN_WEEKLY) '曜日指定する（任意）' %>:
                if (!confirm("棚卸実施日は指定曜日とは異なりますが、よろしいですか？")) {
                    csFocus($xFromY);
                    return false;
                }
                break;
            }
        }
    }
    <% If apblnExistBumon Then %>
    <%'部門名：必須チェック'%>
    $xintBumon = $("#intBumon");
    if ($xintBumon.children().length > 1) {
        if ($xintBumon.val() == "0") {
            alert("部門を選択してください。");
            csFocus($xintBumon);
            return false;
        }
    }
    <% End If %>
    <%'発注分類：条件付き必須チェック'%>
    if ($("#lngHacchuBunrui").val() == null) {
        alert("発注分類無しでは検索できません。");
        csFocus($("#intTenpo"));
        return false;
    }
    <%'企業食材コード：コードチェック・半角文字数チェック(13)・大小比較チェック '%>
    var $xObj;
    var $xObj2;
    var xMethod = $("#idKigyoShokuzaiCodeShiteiMethod input[name=intKigyoShokuzaiCodeShiteiMethod]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#strKigyoShokuzaiCodeFrom");
        $xObj2 = $("#strKigyoShokuzaiCodeTo");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj, "", true)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2, "", true)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
                return false;
            }
            if ($xObj.val() != "" && $xObj2.val() != "") {
                if ($xObj.val() > $xObj2.val()) {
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
        $xObj = $("#strKigyoShokuzaiCode");
        $xObj2 = $("#strKigyoShokuzaiCodeTemp");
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
                if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2)) {
                    $xObj.focus();
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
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
    <%'企業食材名称：禁則チェック・全角文字数チェック(50) '%>
    $xObj = $("#strKigyoShokuzaiName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    if (xConfirmMessage != "") {
        if (!confirm(xConfirmMessage)) {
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
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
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
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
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
'*  JS関数名    : asRefreshTanaoroshiDateList
'*  機能概要    : 棚卸実施日の表示制御起動処理
'*  引数        : 無し
'*  備考        : 店舗セレクトの変更時に起動
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) by 藤本
'************************************************************************
%>
function asRefreshTanaoroshiDateList() {
    asHideMessage();
    apblnTanaoroshiDateList_LoadFlag = true;
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asRefreshTanaoroshiDateList");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asRefreshTanaoroshiDateList"
        ,url        : "../tgf200/kensakuAjax_getTanaoroshiDateList.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.intResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%'棚卸実施日の表示制御を実施'%>
                apintKessanDay = json.intKessanDay;
                apintGatsudoFlg = json.intGatsudoFlg;
                apobjZaikoCtl = json.objZaikoCtl;
                if (apintFcMode == <% cwStr(G_CON_FC_MODE_SEE) %>) {
                    <% If apblnExistBumon Then %>
                    $("#intBumon_FlagNoSelect").val(apobjZaikoCtl.intBumon_FlagNoSelect);
                    $("#intBumon_EnableNoConfig").val(apobjZaikoCtl.intBumon_EnableNoConfig);
                    $("#intBumon_OneDataAutoSelected").val(apobjZaikoCtl.intBumon_OneDataAutoSelected);
                    $("#intBumon_BumonKitenDate").val(cfGetGetudoDate(apobjZaikoCtl.strShimeYM + "/01", apintKessanDay, apintGatsudoFlg).substr(0,10));
                    $("#intBumon").show();
                    <% End If %>
                    $("#lngHacchuBunrui_FlagNoSelect").val(json.lngHacchuBunrui_FlagNoSelect);
                    $("#lngHacchuBunrui_EnableNotIncluded").val(json.lngHacchuBunrui_EnableNotIncluded);
                    $("#lngHacchuBunrui_EnableIncludedAny").val(json.lngHacchuBunrui_EnableIncludedAny);
                    $("#lngHacchuBunrui_IdBumonSelect").val(json.intHacchuBunruiBindBumonKubun == 1 ? "intBumon" : "");
                    $("#lngHacchuBunrui_UseDateFrom").val(json.lngHacchuBunrui_UseDateFrom);
                    $("#lngHacchuBunrui_UseDateTo").val(json.lngHacchuBunrui_UseDateTo);
                    $("#lngHacchuBunrui").show();
                    <%'部門または発注分類の変更処理を発火'%>
                    <% If apblnExistBumon Then %>
                    cfLoadSelect_intBumon();
                    if (json.intHacchuBunruiBindBumonKubun !== 1) {
                        cfLoadSelect_lngHacchuBunrui();
                    }
                    <% Else %>
                    cfLoadSelect_lngHacchuBunrui();
                    <% End If %>
                }
                aparrTanaCalendar = json.arrTanaCalendar;
                asRefreshTanaoroshiDateListSub();
                break;
            case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
                apobjZaikoCtl = null;
                <%'データ無し時は全非表示'%>
                $("#idUseTanaoroshiCalendar").hide();
                $("#idNotUseTanaoroshiCalendar").hide();
                $("#idDateTanaoroshiDate").hide();
                $("#lblIsEndOfMonthTanaoroshi").hide();
                if (apintFcMode == <% cwStr(G_CON_FC_MODE_SEE) %>) {
                    $("#intBumon").hide();
                    $("#lngHacchuBunrui").hide();
                }
                break;
            case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                asToggleDivKensaku(false);
                asConsoleLog("G_CON_RESULT_CODE_NG_RETRY_POSSIBLE", "asRefreshTanaoroshiDateList");
                break;
            default:
                asShowMessage("<% Response.Write MSG_ERR057 %>");
                asToggleDivKensaku(false);
                asConsoleLog("G_CON_RESULT_CODE_NG", "asRefreshTanaoroshiDateList");
                break;
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            apblnTanaoroshiDateList_LoadFlag = false;
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : asRefreshTanaoroshiDateListSub
'*  機能概要    : 棚卸実施日の表示制御処理
'*  引数        : 無し
'*  備考        : ・棚卸カレンダーを使用しない場合
'*              :   ・月末は棚卸しない場合
'*              :     年/月/日セレクト＋カレンダー部品を表示
'*              :   ・月末と月末以外も棚卸する場合
'*              :     年/月/日セレクト＋カレンダー部品＋チェックボックスを表示
'*              :   ・月末のみ棚卸する場合
'*              :     年/月セレクトを表示
'*              : ・棚卸カレンダーを使用する場合
'*              :   棚卸カレンダーセレクトと在庫締済み日指定用フォームを表示
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 16.4.19  棚卸カレンダの仕様変更対応 by 土井
'*              : Rev 17.1.11  棚卸カレンダーの初期値選択で未来日を選択しないよう修正 by 末永
'************************************************************************
%>
var apblnFirstPageMove = ("<% cwStr(Request("dateTanaoroshiDate")) %>" != "");
var aplngPrevKigyo = 0;
function asRefreshTanaoroshiDateListSub() {
    if (!apobjZaikoCtl) {
        return ;
    }
    $("#idUseTanaoroshiCalendar").toggle(apobjZaikoCtl.blnShow_idUseTanaoroshiCalendar);
    $("#idNotUseTanaoroshiCalendar").toggle(apobjZaikoCtl.blnShow_idNotUseTanaoroshiCalendar);
    $("#idDateTanaoroshiDate").toggle(apobjZaikoCtl.blnShow_idDateTanaoroshiDate);
    $("#lblIsEndOfMonthTanaoroshi").toggle(apobjZaikoCtl.blnShow_lblIsEndOfMonthTanaoroshi);
    var xlngKigyo = (apintFcMode == <% cwStr(G_CON_FC_MODE_SEE) %>) ? $("#lngKigyo").val() : aplngLogonKigyoCd;
    if (aplngPrevKigyo != xlngKigyo) {
        if (apobjZaikoCtl.blnShow_idNotUseTanaoroshiCalendar) {
            if (apblnFirstPageMove) {
                apblnFirstPageMove = false;
            } else {
                <%'棚卸実施日の初期値を取得'%>
                if (apobjZaikoCtl.blnShow_idDateTanaoroshiDate) {
                    var xstrDefaultTanaDate = "";
                    if (apobjZaikoCtl.blnShowTanaDay) {
                        var xBaseMoment = moment().hours(0).minutes(0).seconds(0);
                        if (apobjZaikoCtl.intDefaultTanaDayKubun == <% cwStr(P_CON_DEFAULT_TANA_DAY_KUBUN_PREV_DAY_BEFORE) %>) {
                            xBaseMoment.add(-1, "day");
                        }
                        for (var xIdx = 0; xIdx < 7; xIdx++) {
                            if (apobjZaikoCtl.blnShow_lblIsEndOfMonthTanaoroshi) {
                                if ((apintKessanDay == 99 && xBaseMoment.date() == xBaseMoment.daysInMonth()) || (apintKessanDay == xBaseMoment.date())) {
                                    xstrDefaultTanaDate = xBaseMoment.format("YYYY/MM/DD");
                                    break;
                                }
                            }
                            if (apobjZaikoCtl.intWeekTanaExecKubun == <% cwStr(P_CON_WEEK_TANA_EXEC_KUBUN_WEEKLY) %> ||
                                apobjZaikoCtl.intWeekTanaExecKubun == <% cwStr(P_CON_WEEK_TANA_EXEC_KUBUN_WEEKLY_FIXED) %>) {
                                if (apobjZaikoCtl["intWeekdayTanaKubun" + (1 + xBaseMoment.day())] == 1) {
                                    xstrDefaultTanaDate = xBaseMoment.format("YYYY/MM/DD");
                                    break;
                                }
                            }
                            xBaseMoment.add(-1, "day");
                        }
                        if (!xstrDefaultTanaDate) {
                            if (apobjZaikoCtl.blnShow_lblIsEndOfMonthTanaoroshi) {
                                for (var xIdx = 0; xIdx < 30; xIdx++) {
                                    if ((apintKessanDay == 99 && xBaseMoment.date() == xBaseMoment.daysInMonth()) || (apintKessanDay == xBaseMoment.date())) {
                                        xstrDefaultTanaDate = xBaseMoment.format("YYYY/MM/DD");
                                        break;
                                    }
                                    xBaseMoment.add(-1, "day");
                                }
                            }
                        }
                    }
                    if (xstrDefaultTanaDate) {
                        $("#dateTanaoroshiDate_Y").val(xstrDefaultTanaDate.substr(0,4));
                        $("#dateTanaoroshiDate_M").val(xstrDefaultTanaDate.substr(5,2));
                        $("#dateTanaoroshiDate_D").val(xstrDefaultTanaDate.substr(8,2));
                    } else {
                        $("#dateTanaoroshiDate_Y, #dateTanaoroshiDate_M, #dateTanaoroshiDate_D").val("");
                    }
                    apTanaoroshiDate.setWeekName();
                } else {
                    $("#dateTanaoroshiDate_Y").val(apobjZaikoCtl.strShimeYMNext.substr(0,4));
                    $("#dateTanaoroshiDate_M").val(apobjZaikoCtl.strShimeYMNext.substr(5,2));
                }
            }
        }
        aplngPrevKigyo = xlngKigyo;
    }
    if (apobjZaikoCtl.intTanaCalenderUseKubun > <% cwStr(P_CON_TANA_CALENDER_USE_KUBUN_NONE) %>) {
        <%'棚卸カレンダー使用時は、棚卸カレンダーセレクトを再構築する(リスト内の最終行を選択状態とする※未来日がある場合は選択せず、直近過去日を初期選択)'%>
        var $xSelect = $("#dateTanaoroshiCalendarDate");
        $xSelect.prop("disabled", true);
        $xSelect.empty();
        var xLength = aparrTanaCalendar.length;
        if (xLength > 0) {
            var xRowLastEnabled = xLength - 1;
            while (xRowLastEnabled > 0) {
                if (aparrTanaCalendar[xRowLastEnabled].isEnabled) {
                    break;
                }
                xRowLastEnabled--;
            }
            for (var xRow = 0; xRow < xLength; xRow++) {
                var xTanaCalendar = aparrTanaCalendar[xRow];
                if (xTanaCalendar.isEnabled) {
                    var $xOption = $("<option>", {"value": xTanaCalendar.dateYMD, "text": xTanaCalendar.dateStr});
                    if (xTanaCalendar.dateYMD <= moment().format("YYYY/MM/DD")) {
                        $xOption.prop("selected", "selected");
                    }
                    $xSelect.append($xOption);
                }
            }
        } else {
            $xSelect.append($("<option>", {"value": "", "text": "　"}));
        }
        $xSelect.prop("disabled", false);
    }
    $("#blnEnableZaikoShimeZumiDate").prop("checked", false);
    asChangeEnableZaikoShimeZumiDate();
}
<%'
'************************************************************************
'*  JS関数名    : asChangeIsEndOfMonthTanaoroshi
'*  機能概要    : 月末の棚卸入力を行うチェックボックスの押下時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
%>
function asChangeIsEndOfMonthTanaoroshi() {
    var xIsEndOfMonthTanaoroshi = $("#blnIsEndOfMonthTanaoroshi").prop("checked");
    $("#dateTanaoroshiDate_D").prop("disabled", xIsEndOfMonthTanaoroshi);
    $("#imgTanaoroshiDate_Calender").toggle(!xIsEndOfMonthTanaoroshi);
    $("#imgTanaoroshiDate_Calender_Disabled").toggle(xIsEndOfMonthTanaoroshi);
}
<%'
'************************************************************************
'*  JS関数名    : asOpenPopupTanaoroshiCalendarLayer
'*  機能概要    : 棚卸カレンダーレイヤ表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
%>
function asOpenPopupTanaoroshiCalendarLayer() {
    if ($("#blnEnableZaikoShimeZumiDate").prop("checked")) {
        return;
    }
    asHideMessage();
    <%' 棚卸カレンダーレイヤを非表示 '%>
    $("#divTanaCalendarLayer").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    var xLength = aparrTanaCalendar.length;
    if (xLength > 0) {
        var $xTbody = $("#tbodyTanaCalendarLayerMeisai");
        var $xTemplate = $("#tbodyTanaCalendarLayerTemplate > tr.trTanaCalendarLayerMeisai");
        $xTbody.empty();
        $xTbody.append($("#trTanaCalendarLayerMeisaiHeader").clone());
        for (var xRow = 0; xRow < xLength; xRow++) {
            var xTanaCalendar = aparrTanaCalendar[xRow];
            var $xTr = $xTemplate.clone();
            var xText = xTanaCalendar.dateStr;
            if (xTanaCalendar.isEndDay) {
                xText += "【月末】"
            }
            var xLinkId = "linkTanaCalendarLayerMeisai_" + xRow;
            if (xTanaCalendar.isEnabled) {
                $xTr.find("td.cellTanaCalendar_dateStr").html($("<span>", {"class": "forLinkText", "text": xText, "id": xLinkId}));
            } else {
                $xTr.find("td.cellTanaCalendar_dateStr").html($("<span>", {"text": xText}));
            }
            $xTr.find("td.cellTanaCalendar_count").text(xTanaCalendar.count);
            $xTr.find("td.cellTanaCalendar_kingaku").text(xTanaCalendar.kingaku);
            $xTbody.append($xTr);
            if (xTanaCalendar.isEnabled) {
                $("#" + xLinkId).click((function(vDateYMD) {
                    return function() {
                        $("#dateTanaoroshiCalendarDate").val(vDateYMD);
                        cfClosePopup();
                    }
                })(xTanaCalendar.dateYMD));
            }
        }
        $("#tableTanaCalendarLayerMeisai").show();
    } else {
        $("#tableTanaCalendarLayerMeisai").hide();
    }
    <%'レイヤーを表示'%>
    asShowLayer("divTanaCalendarLayer");
    <%'ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : asChangeEnableZaikoShimeZumiDate
'*  機能概要    : 在庫締済み日を指定チェックボックスの押下時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
%>
function asChangeEnableZaikoShimeZumiDate() {
    var xEnabledZaikoShimeZumiDate = $("#blnEnableZaikoShimeZumiDate").prop("checked");
    $("#dateTanaoroshiCalendarDate").prop("disabled", xEnabledZaikoShimeZumiDate);
    $("#idTanaoroshiCalendar").css("cursor", (xEnabledZaikoShimeZumiDate ? "default" : "pointer"));
    $("#idTanaoroshiCalendar").css("border-color", (xEnabledZaikoShimeZumiDate ? "#606060" : "#E46C0A"));
    $("#idTanaoroshiCalendar").css("background-color", (xEnabledZaikoShimeZumiDate ? "#C0C0C0" : "#FFC000"));
    $("#imgTanaoroshiCalendar").toggle(!xEnabledZaikoShimeZumiDate);
    $("#imgTanaoroshiCalendar_Disabled").toggle(xEnabledZaikoShimeZumiDate);
    $("#dateZaikoShimeZumiDate_Y, #dateZaikoShimeZumiDate_M, #dateZaikoShimeZumiDate_D").prop("disabled", !xEnabledZaikoShimeZumiDate);
    $("#imgZaikoShimeZumiDate_Calender").toggle(xEnabledZaikoShimeZumiDate);
    $("#imgZaikoShimeZumiDate_Calender_Disabled").toggle(!xEnabledZaikoShimeZumiDate);
}
<%'
'************************************************************************
'*  JS関数名    : asChangeKigyoShokuzaiCodeShiteiMethod
'*  機能概要    : 企業食材コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
%>
function asChangeKigyoShokuzaiCodeShiteiMethod() {
    var xKigyoShokuzaiCodeShiteiMethod = $("#idKigyoShokuzaiCodeShiteiMethod input[name=intKigyoShokuzaiCodeShiteiMethod]:checked").val();
    switch (xKigyoShokuzaiCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strKigyoShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strKigyoShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strKigyoShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
        $("#idKigyoShokuzaiCodeTextArea").hide();
        $("#idKigyoShokuzaiCodeText").show();
        $("#idKigyoShokuzaiCodeTextTo").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strKigyoShokuzaiCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strKigyoShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strKigyoShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
        $("#idKigyoShokuzaiCodeText").hide();
        $("#idKigyoShokuzaiCodeTextTo").toggle(!cfEqDeviceType(G_CON_DEVICE_SMARTPHONE));
        $("#idKigyoShokuzaiCodeTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strKigyoShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strKigyoShokuzaiCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strKigyoShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
        $("#idKigyoShokuzaiCodeTextArea").hide();
        $("#idKigyoShokuzaiCodeText").show();
        $("#idKigyoShokuzaiCodeTextTo").show();
        break;
    }
}



<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
'*              : Rev.16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 19.4.17  【保守対応】他ユーザ検索実行時のアラート非表示対応(help-3927) by 末永
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asMeisaiSearch() {
    if (!apobjZaikoCtl) {
        return ;
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["intKessanDay"] = apintKessanDay;
    xDataMap["intGatsudoFlg"] = apintGatsudoFlg;
    if (apobjZaikoCtl.blnShow_idUseTanaoroshiCalendar) {
       if ($("#blnEnableZaikoShimeZumiDate").prop("checked")) {
            xDataMap["dateTanaoroshiDate"] = xDataMap["dateZaikoShimeZumiDate"];
        } else {
            xDataMap["dateTanaoroshiDate"] = xDataMap["dateTanaoroshiCalendarDate"];
        }
    } else {
        if (!apobjZaikoCtl.blnShow_idDateTanaoroshiDate || $("#blnIsEndOfMonthTanaoroshi").prop("checked")) {
            var xGatsudo = xDataMap["dateTanaoroshiDate"].substr(0, 7);
            xDataMap["dateTanaoroshiDate"] = cfGetGetudoDate(xGatsudo + "/01", apintKessanDay, apintGatsudoFlg).substr(10,10);
        }
    }
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    apblnModified = false;
    
    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に明細を表示する '%>
    var xCallback = function (vExeKickDateTime) {
        <%'パラメータ取得 '%>
        xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
        asDebugShowMap(xDataMap, "asMeisaiSearch")
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#divMeisai"
            ,name       : "asMeisaiSearch"
            ,url        : "../tgf200/kensakuLoad_meisai.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : asMeisaiSearch_success
            ,error      : asMeisaiSearch_error
            ,complete   : asMeisaiSearch_complete
        });
    };

    <%' 在庫単価計算共通バッチ実行 '%>
    asKickZaikoTankaBatch(xDataMap, null, xCallback);
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) {
    var xintResultCode = $("#hidMeisaiSearchResult").val() - 0;
    switch (xintResultCode) {
    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        try {
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            if (cfEqDeviceType(G_CON_DEVICE_PC)) {
                if ($("#strTanaoroshiGatsudo").val() > apobjZaikoCtl.strShimeYM) {
                    $("img[name=imgCmdUpdate]").show();
                }
            } else {
                var xlngRecordCnt = $("#lngRecordCnt").val()-0;
                var xintCurrentPage = $("#hidCurrentPage").val()-0;
                var xMaxPage = $("#hidMaxPage").val()-0;
                if ($("#strTanaoroshiGatsudo").val() > apobjZaikoCtl.strShimeYM) {
                    $("#idUpdate").show();
                    apblnModified = true;
                }
                if (xlngRecordCnt > 0) {
                    $("#idPageNumber_Footer").text(xintCurrentPage + "/" + xMaxPage);
                    $("#imgPagePrev_Footer").css("visibility", (xintCurrentPage > 1) ? "visible" : "hidden");
                    $("#imgPageNext_Footer").css("visibility", (xintCurrentPage < xMaxPage) ? "visible" : "hidden");
                    $("#footer").show();
                } else {
                    $("#footer").hide();
                }
                <%'明細部詳細表示切替'%>
                $("#divResult_MeisaiSearch button.disabledSwitchBtn").on("click", function () {
                    var xIdx = $("#divResult_MeisaiSearch button.disabledSwitchBtn").index(this);
                    var $xDetailInfo = $("#divResult_MeisaiSearch table.tblDetailInfo").eq(xIdx);
                    var $xTriangle = $("#divResult_MeisaiSearch span.clsTriangle").eq(xIdx);
                    $xDetailInfo.toggle();
                    $xTriangle.css("-webkit-transform", ($xDetailInfo.css("display") == "none") ? "rotate(-90deg)" : "rotate(0deg)");
                });
            }
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            if (cfEqDeviceType(G_CON_DEVICE_PC)) {
                apMeisaiParameter.addFormDefById("intCurrentPage");
            }
            apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("strTanaoroshiGatsudo");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidCurrentPage");
            apMeisaiParameter.addFormDefById("hidMaxPage");
            apMeisaiParameter.addFormDefById("strSourceId");
            apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
            apMeisaiParameter.addFormDefById("idSelect_Common_KitenDay");
            apMeisaiParameter.addFormDefById("dateZenTanaoroshiDate");
            apMeisaiParameter.addFormDefById("hidMinRowNumber");
            apMeisaiParameter.addFormDefById("hidMaxRowNumber");
            apMeisaiParameter.addFormDefById("blnExistsDiscontinued");
            var xMinRowNumber = $("#hidMinRowNumber").val() - 0;
            var xMaxRowNumber = $("#hidMaxRowNumber").val() - 0;
            aparrMeisaiData = {
                "curKonTanaKingakuExceptCurrent" : $("#curKonTanaKingakuExceptCurrent").val() - 0
            };
            for (var xRowNumber = xMinRowNumber; xRowNumber <= xMaxRowNumber; xRowNumber++) {
                var xMeisaiData = {
                     "curZenTanaAmount" : $("#curZenTanaAmount_" + xRowNumber).val() - 0
                    ,"curNyukoAmount"   : $("#curNyukoAmount_" + xRowNumber).val() - 0
                    ,"curShukkoAmount"  : $("#curShukkoAmount_" + xRowNumber).val() - 0
                    ,"blnIsWarning"     : ($("#idIsWarning_" + xRowNumber).css("display") == "inline")
                    ,"blnIsError"       : ($("#idIsError_" + xRowNumber).css("display") == "inline")
                };
                var xMaxRowNumber2 = $("#hidMaxRowNumber2_" + xRowNumber).val() - 0;
                for (var xRowNumber2 = 1; xRowNumber2 <= xMaxRowNumber2; xRowNumber2++) {
                    apMeisaiParameter.addFormDefById("txtTanaAmount_" + xRowNumber + "_" + xRowNumber2);
                    if (!cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) {
                        if($("#blnBikoDispFlg").val() == "1") {
                           apMeisaiParameter.addFormDefById("txtNohinbi_" + xRowNumber + "_" + xRowNumber2);
                           apMeisaiParameter.addFormDefById("txtShoumiKigen_" + xRowNumber + "_" + xRowNumber2);
                        }
                    }
                    xMeisaiData[xRowNumber2] = {
                         "curConvertRate"  : $("#curConvertRate_" + xRowNumber + "_" + xRowNumber2).val() - 0
                        ,"curTanaTanka"    : $("#curTanaTanka_" + xRowNumber + "_" + xRowNumber2).val() - 0
                        ,"curTanaKingaku"  : $("#curTanaKingaku_" + xRowNumber + "_" + xRowNumber2).val() - 0
                    };
                }
                apMeisaiParameter.addFormDefById("hidMaxRowNumber2_" + xRowNumber);
                aparrMeisaiData[xRowNumber] = xMeisaiData;
            }
            if (!cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) {
                apMeisaiParameter.addFormDefById("blnBikoDispFlg");
            }
            <%'棚卸数量入力用'%>
            if (!cfEqDeviceType(G_CON_DEVICE_PC)) {
                apInputNumber.clearInput();
            }
            for (var xRowNumber = xMinRowNumber; xRowNumber <= xMaxRowNumber; xRowNumber++) {
                var xMaxRowNumber2 = $("#hidMaxRowNumber2_" + xRowNumber).val() - 0;
                for (var xRowNumber2 = 1; xRowNumber2 <= xMaxRowNumber2; xRowNumber2++) {
                    if (cfEqDeviceType(G_CON_DEVICE_PC)) {
                        <%'棚卸数量テキストにイベント設定'%>
                        $("#txtTanaAmount_" + xRowNumber + "_" + xRowNumber2)
                            .change((function(vRowNumber, vRowNumber2) {
                                return function() {asOnchangeTanaAmount(vRowNumber, vRowNumber2);};
                            })(xRowNumber, xRowNumber2))
                            .keyup((function(vRowNumber, vRowNumber2) {
                                return function(e) {if (e.keyCode==13) {
                                    $txtTanaAmounts = $("#divResult_MeisaiSearch input.txtTanaAmount");
                                    var xNext = 1+$txtTanaAmounts.index(this);
                                    $("#divResult_MeisaiSearch input.txtTanaAmount").get(xNext==$txtTanaAmounts.length ? 0 : xNext).focus();
                                }};
                            })(xRowNumber, xRowNumber2));
                    } else {
                        <%'数値入力用InputNumberの紐付設定'%>
                        var xValidate = (function(vRowNumber, vRowNumber2){
                            return function() {asOnchangeTanaAmount(vRowNumber, vRowNumber2);return true;}
                        })(xRowNumber, xRowNumber2);
                        var xOptions = {"fieldId": "txtTanaAmount_" + xRowNumber + "_" + xRowNumber2, "intlength":7, "declength":3, "name":"棚卸数量", "validate": xValidate};
                        apInputNumber.addInput("lblTanaAmount_" + xRowNumber + "_" + xRowNumber2, xOptions);
                        <%'＋ボタン－ボタンにイベント設定'%>
                        $("#btnPlusAmount_" + xRowNumber + "_" + xRowNumber2).click((function(vRowNumber, vRowNumber2) {
                                return function() {asOnClickTanaAmountButton(vRowNumber, vRowNumber2, 1);};
                            })(xRowNumber, xRowNumber2));
                        $("#btnMinusAmount_" + xRowNumber + "_" + xRowNumber2).click((function(vRowNumber, vRowNumber2) {
                                return function() {asOnClickTanaAmountButton(vRowNumber, vRowNumber2, -1);};
                            })(xRowNumber, xRowNumber2));
                    }
                }
            }
            asConsoleLog("明細ParameterObjの初期化完了");
        } catch (e) {
            <%' エラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            asConsoleLog(e, "asMeisaiSearch");
            <%If apblnConst_DebugMode Then%>
            alert(e);
            <%End If%>
        }
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        break;
    case <% cwStr(P_CON_RESULT_CODE_ZAIKO_SHIME_WORK_IN_PROCESSING) %>:
        <%' 在庫締処理中 '%>
        var xstrShimeShoriYM = $("#hidShimeShoriYM").val();
        asShowMessage(xstrShimeShoriYM.substr(0,4) + "年" + xstrShimeShoriYM.substr(5,2) + "月度の在庫締め処理中です。<br>時間をおいて再度実行してください。");
        break;
    case <% cwStr(P_CON_RESULT_CODE_EXIST_HACCHU_BUNRUI_TANAOROSHI) %>:
        <%' データ不整合入力 '%>
        asShowMessage("発注分類単位での入力実績があるため、食材単位での入力はできません。");
        break;
    case <% cwStr(P_CON_RESULT_CODE_EXIST_SHOKUZAI_TANAOROSHI) %>:
        <%' データ不整合入力 '%>
        asShowMessage("食材単位での入力実績があるため、発注分類単位での入力はできません。");
        break;
    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
        <%' エラー（リトライ可能） '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        break;
        case <% cwStr(P_CON_RESULT_CODE_COUNT_OVER)%>:            
            <%' 抽出上限オーバー '%>
             asShowMessage("<% Response.Write Replace(MSG_INF024,"{0}",P_CON_MAX_COUNT_OVER) %>");             
            break;
    default:
        <%' エラー '%>
        asShowMessage("<% Response.Write MSG_ERR057 %>");
        break;
    }
}
function asMeisaiSearch_error  (responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>    
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If apblnConst_DebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    $("#divArrowBtnBack").show();
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asKickZaikoTankaBatch
'*  機能概要    : 在庫単価計算共通バッチ実行(ajax)
'*  引数        : vDataMap         : 送信データ
'*              : vExeKickDateTime : バッチ実行日時（null指定時、バッチを実行する）
'*              : vCallBack        : コールバック関数
'*  備考        : 無し
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asKickZaikoTankaBatch(vDataMap, vExeKickDateTime, vCallBack) {
    var xRecursiveCallMilliSeconds = 3000;
    
    var xDataMap = vDataMap ? Object.assign({}, vDataMap) : {}; // 送信データを複製
    xDataMap["blnIsKick"] = vExeKickDateTime ? 0 : 1;
    xDataMap["strExeKickDateTime"] = vExeKickDateTime;
    asDebugShowMap(xDataMap, "asKickZaikoTankaBatch");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asKickZaikoTankaBatch"
        ,url        : "../tgf200/ajax_kick_zaikoTankaBatch.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(xResult, textStatus, xhr) { // 正常系処理
            switch (xResult.intResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%' コールバック処理 '%>
                    vCallBack(xResult.strExeKickDateTime);
                    break;
                case <% cwStr(P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT) %>:
                    <%' 処理中の場合は再帰呼び出し '%>
                    setTimeout(function(){
                        asKickZaikoTankaBatch(vDataMap, xResult.strExeKickDateTime, vCallBack);
                    }, xRecursiveCallMilliSeconds);
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage(xResult.strResultMessage);
                    asToggleDivKensaku(false);
                    break;
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>    
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(xhr.responseText);
            $("#divMeisai").show();
            <%End If%>
        }
    });
}

<%
'************************************************************************
'*  JS関数名    : afValidateForUpdate
'*  機能概要    : 入力検索条件を検証する(更新処理用)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
%>
function afValidateForUpdate() {
    if (!afValidateInput_MeisaiSearch()) {
        return false;
    }
    var xWarningCount = $("#idWarningCount").text() - 0;
    var xErrorCount = $("#idErrorCount").text() - 0;
    var xMsg = "";
    if (xWarningCount > 0 || xErrorCount > 0) {
        if (xWarningCount > 0) {
            xMsg = xMsg + "「前回棚卸数または入庫数があり棚卸が未入力」が" + xWarningCount + "件"
        }
        if (xWarningCount > 0 && xErrorCount > 0) {
            xMsg = xMsg + "、"
        }
        if (xErrorCount > 0) {
            xMsg = xMsg + "「検品漏れまたは棚卸数量間違い」が" + xErrorCount + "件"
        }
        xMsg = xMsg + "残っていますが更新してもよろしいですか？";
    } else {
        xMsg = MSG_COMF003;
    }
    if (!confirm(xMsg)) {
        return false;
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : vRowNumber  : 行番号（省略時は全行）
'*              : vRowNumber2 : 食材別行番号（省略可）
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev.16.6.3   No.16_007 ホンダ開発  by 末永
'*              : Rev.23.9.13  V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 棚卸金額計算方法区分制御 by 山下
'*              : Rev.23.10.10 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function afValidateInput_MeisaiSearch(vRowNumber, vRowNumber2) {
    if (vRowNumber == undefined) {
        var xMinRowNumber = $("#hidMinRowNumber").val() - 0;
        var xMaxRowNumber = $("#hidMaxRowNumber").val() - 0;
        for (var xRowNumber = xMinRowNumber; xRowNumber <= xMaxRowNumber ; xRowNumber++) {
            if (!afValidateInput_MeisaiSearch(xRowNumber)) {
                return false;
            }
        }
        return true;
    } else {
        var $xKingaku = $("#idTanaKingaku_" + vRowNumber);
        var $xObj;
        var $xOldObj;
        <%'棚卸数量：数値チェック(7,3)・マイナスチェック・変換後の桁チェック'%>
        var xMaxRowNumber2 = $("#hidMaxRowNumber2_" + vRowNumber).val() - 0;
        var xKingakuValue = 0;
        for (var xRowNumber2 = 1; xRowNumber2 <= xMaxRowNumber2 ; xRowNumber2++) {
            $xObj = $("#txtTanaAmount_" + vRowNumber + "_" + xRowNumber2);
            $xOldObj = $("#hidTanaAmountOld_" + vRowNumber + "_" + xRowNumber2);
            if ($xOldObj.length > 0 && $xOldObj.val() != "") {
                var xText = $xObj.val()
                if ($xObj.val() == "") {
                    alert("棚卸数量を入力してください");
                    if (cfEqDeviceType(G_CON_DEVICE_PC)) {
                        csFocus($xObj);
                    } else {
                        $("#lblTanaAmount_" + vRowNumber + "_" + xRowNumber2).addClass("numberAreaCurrent");
                    }
                    $xKingaku.text(0);
                    return false;
                }
            }
            if (!cfValidateIsNumeric2_jQueryObj($xObj, 7, 3)) {
                $xKingaku.text(0);
                return false;
            }
            var xAmount = $xObj.val() - 0;
            if (xAmount < 0) {
                alert("正数を入力してください");
                if (cfEqDeviceType(G_CON_DEVICE_PC)) {
                    csFocus($xObj);
                }
                $xKingaku.text(0);
                return false;
            }
            if ((xAmount / aparrMeisaiData[vRowNumber][xRowNumber2].curConvertRate) >= 10000000) {
                alert("数量が規定の数値を超えています");
                if (cfEqDeviceType(G_CON_DEVICE_PC)) {
                    csFocus($xObj);
                }
                $xKingaku.text(0);
                return false;
            }
            <%'棚卸金額計算方法区分による制御 %>
            <% if apobjZaikoCtl.intTanaMoneyCalcKubun = 2 Then %>
                xKingakuValue += Math.round(aparrMeisaiData[vRowNumber][xRowNumber2].curTanaTanka * xAmount);
            <% else %>
                xKingakuValue += (aparrMeisaiData[vRowNumber][xRowNumber2].curTanaTanka * xAmount);
            <% End If %>

            if (!cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) {
                if ($("#blnBikoDispFlg").val() == "1") {
                    <%'納品日チェック'%>
                    if ($("#txtNohinbi_" + vRowNumber + "_" + xRowNumber2).val() != "") {
                        <%'不正文字チェック'%>
                        cfValidateSQL_jQueryObj($("#txtNohinbi_" + vRowNumber + "_" + xRowNumber2));
                        <%'文字数チェック'%>
                        if (!cfValidateZenkakuLength_ById("txtNohinbi_" + vRowNumber + "_" + xRowNumber2, 50)) {
                            return false;
                        }
                    }

                    <%'賞味期限チェック'%>
                    if ($("#txtShoumiKigen_" + vRowNumber + "_" + xRowNumber2).val() != "") {
                        <%'不正文字チェック'%>
                        cfValidateSQL_jQueryObj($("#txtShoumiKigen_" + vRowNumber + "_" + xRowNumber2));
                        <%'文字数チェック'%>
                        if (!cfValidateZenkakuLength_ById("txtShoumiKigen_" + vRowNumber + "_" + xRowNumber2, 50)) {
                            return false;
                        }
                    }
                }
            }

        }
        if (xKingakuValue > 99999999) {
            alert("金額が規定の数値を超えています");
            if (cfEqDeviceType(G_CON_DEVICE_PC)) {
                csFocus($("#txtTanaAmount_" + vRowNumber + "_" + (vRowNumber2 ? vRowNumber2 : 1)));
            }
            $xKingaku.text(0);
            return false;
        }
        return true;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOnClickTanaAmountButton
'*  機能概要    : 棚卸数量変更ボタン押下時処理
'*  引数        : vRowNumber  : 行番号
'*              : vRowNumber2 : 食材別行番号
'*              : vDiff       : 変更差分
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'************************************************************************
%>
function asOnClickTanaAmountButton(vRowNumber, vRowNumber2, vDiff) {
    var xValue = $("#txtTanaAmount_" + vRowNumber + "_" + vRowNumber2).val() - 0;
    xValue = (new Decimal(xValue)).add(vDiff).toNumber();
    $("#lblTanaAmount_" + vRowNumber + "_" + vRowNumber2).text(xValue).removeClass("numberAreaCurrent");
    $("#txtTanaAmount_" + vRowNumber + "_" + vRowNumber2).val(xValue);
    if (afValidateInput_MeisaiSearch(vRowNumber, vRowNumber2)) {
        asOnchangeTanaAmount(vRowNumber, vRowNumber2);
    } else {
        xValue = (new Decimal(xValue)).sub(vDiff).toNumber();
        $("#lblTanaAmount_" + vRowNumber + "_" + vRowNumber2).text(xValue);
        $("#txtTanaAmount_" + vRowNumber + "_" + vRowNumber2).val(xValue);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asOnchangeTanaAmount
'*  機能概要    : 棚卸数量変更時処理
'*  引数        : vRowNumber  : 行番号
'*              : vRowNumber2 : 食材別行番号
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev.23.9.13  V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 棚卸金額計算方法区分制御 by 山下
'************************************************************************
%>
function asOnchangeTanaAmount(vRowNumber, vRowNumber2) {
    apblnModified = true;
    if (afValidateInput_MeisaiSearch(vRowNumber, vRowNumber2)) {
        <%'内部保持の金額を更新'%>
        aparrMeisaiData[vRowNumber][vRowNumber2].curTanaKingaku = aparrMeisaiData[vRowNumber][vRowNumber2].curTanaTanka * ($("#txtTanaAmount_" + vRowNumber + "_" + vRowNumber2).val() - 0);
    } else {
        <%'内部保持の金額を０更新'%>
        aparrMeisaiData[vRowNumber][vRowNumber2].curTanaKingaku = 0;
    }
    <%'食材で金額を合計して更新'%>
    var xMaxRowNumber2 = $("#hidMaxRowNumber2_" + vRowNumber).val() - 0;
    var xAmountValue = 0;
    var xKingakuValue = 0;
    var xAllBlank = true;
    for (var xRowNumber2 = 1; xRowNumber2 <= xMaxRowNumber2 ; xRowNumber2++) {
        var xAmountText = $("#txtTanaAmount_" + vRowNumber + "_" + xRowNumber2).val();
        if (xAmountText != "") {
            xAllBlank = false;
        }
        var xAmount = xAmountText - 0;
        xAmountValue += (xAmount / aparrMeisaiData[vRowNumber][xRowNumber2].curConvertRate);
        <%'棚卸金額計算方法区分による制御 %>
        <% if apobjZaikoCtl.intTanaMoneyCalcKubun = 2 Then %>
            xKingakuValue += Math.round(aparrMeisaiData[vRowNumber][xRowNumber2].curTanaKingaku);
        <% else %>
            xKingakuValue += (aparrMeisaiData[vRowNumber][xRowNumber2].curTanaKingaku);
        <% End If %>
    }
    $("#idTanaKingaku_" + vRowNumber).text(cfNumericToCommaString(Math.round(xKingakuValue), 0));
    <%'今回棚卸金額を算出して更新'%>
    var xMinRowNumber = $("#hidMinRowNumber").val() - 0;
    var xMaxRowNumber = $("#hidMaxRowNumber").val() - 0;
    var xKonTanaKingaku = aparrMeisaiData.curKonTanaKingakuExceptCurrent;
    for (var xRowNumber = xMinRowNumber; xRowNumber <= xMaxRowNumber; xRowNumber++) {
        xKingakuValue = 0;
        xMaxRowNumber2 = $("#hidMaxRowNumber2_" + xRowNumber).val() - 0;
        for (var xRowNumber2 = 1; xRowNumber2 <= xMaxRowNumber2 ; xRowNumber2++) {
            <%'棚卸金額計算方法区分による制御 %>
            <% if apobjZaikoCtl.intTanaMoneyCalcKubun = 2 Then %>
                xKingakuValue += Math.round(aparrMeisaiData[xRowNumber][xRowNumber2].curTanaKingaku);
            <% else %>
                xKingakuValue += (aparrMeisaiData[xRowNumber][xRowNumber2].curTanaKingaku);
            <% End If %>
        }
        xKonTanaKingaku += Math.round(xKingakuValue);
    }
    $("#idTextKonTanaKingaku").text(cfNumericToCommaString(xKonTanaKingaku, 0));
    <%'警告の「W」の表示制御と件数更新'%>
    var xIsWarning = false;
    if ((aparrMeisaiData[vRowNumber].curZenTanaAmount > 0 || aparrMeisaiData[vRowNumber].curNyukoAmount > 0) && xAllBlank) {
        xIsWarning = true;
    }
    if (aparrMeisaiData[vRowNumber].blnIsWarning !== xIsWarning) {
        aparrMeisaiData[vRowNumber].blnIsWarning = xIsWarning;
        $("#idIsWarning_" + vRowNumber).toggle(xIsWarning);
        var xWarningCount = $("#idWarningCount").text() - 0;
        xWarningCount += (xIsWarning ? 1 : - 1);
        if (xWarningCount > 0) {
            $("#idWarningCount").text(xWarningCount);
        } else {
            $("#idWarningCount").text(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) ? " " : "　");
        }
    }
    <%'エラーの「E」の表示制御と件数更新'%>
    var xIsError = false;
    if (!xAllBlank && aparrMeisaiData[vRowNumber].curZenTanaAmount + aparrMeisaiData[vRowNumber].curNyukoAmount - aparrMeisaiData[vRowNumber].curShukkoAmount < xAmountValue) {
        xIsError = true;
    }
    if (aparrMeisaiData[vRowNumber].blnIsError !== xIsError) {
        aparrMeisaiData[vRowNumber].blnIsError = xIsError;
        $("#idIsError_" + vRowNumber).toggle(xIsError);
        var xErrorCount = $("#idErrorCount").text() - 0;
        xErrorCount += (xIsError ? 1 : - 1);
        if (xErrorCount > 0) {
            $("#idErrorCount").text(xErrorCount);
        } else {
            $("#idErrorCount").text(cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) ? " " : "　");
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応・取扱終了分表示対応 by 吉村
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
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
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
        case "imgFilterByWarning_MeisaiSearch": <%'警告'%>
            if ($("#idWarningCount").text() - 0 == 0) {
                alert("警告データはありません");
                return;
            }
            $("#hidCurrentPage").val(1);
            break;
        case "imgFilterByError_MeisaiSearch": <%'エラー'%>
            if ($("#idErrorCount").text() - 0 == 0) {
                alert("エラーデータはありません");
                return;
            }
            $("#hidCurrentPage").val(1);
            break;
        case "imgFilterByAll_MeisaiSearch": <%'全て'%>
            $("#hidCurrentPage").val(1);
            break;
        case "imgFilterByDiscon_MeisaiSearch": <%'取扱終了分のみ表示'%>
            $("#hidCurrentPage").val(1);
            break;
        case "imgPagePrev_Footer":          <%'前のデータ'%>
            $("#hidCurrentPage").val($("#hidCurrentPage").val() - 0 - 1);
            break;
        case "imgPageNext_Footer":          <%'次のデータ'%>
            $("#hidCurrentPage").val($("#hidCurrentPage").val() - 0 + 1);
            break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_success内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngKigyo"] = $("#hidKigyo").val();
    xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
    xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["intSortOrder"] = $("#hidSortOrder").val();
    xDataMap["blnShowOnlyZaikoPositive"] = $("#hidShowOnlyZaikoPositive").val();
    xDataMap["lngHacchuBunrui"] = $("#hidHacchuBunrui").val();
    if (cfEqDeviceType(G_CON_DEVICE_SMARTPHONE)) {
        xDataMap["blnShowTanaSummaryInfo"] = $("#hidShowTanaSummaryInfo").val();
        xDataMap["blnShowSupportButton"] = $("#hidShowSupportButton").val();
    }
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tgf200/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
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
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 15.9.15  No.15_050 エラー検知、操作ログ取得 新API対応 by 吉村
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
    xDataMap["lngKigyo"] = $("#hidKigyo").val();
    xDataMap["intTenpoCd"] = $("#hidTenpoCd").val();
    xDataMap["lngHacchuBunrui"] = $("#hidHacchuBunrui").val();
    xDataMap["intKessanDay"] = apintKessanDay;
    xDataMap["intGatsudoFlg"] = apintGatsudoFlg;
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asUpdate_Meisai"
        ,url        : "../tgf200/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            asShowMessage(json.strResultMessage);
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
           <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
            apblnModified = false;
        }
    });
}
<%'
'*************************************************************************
'*   JS関数名    : asShowDescription
'*   機能概要    : 項目説明の表示
'*   引数        : vObj   : 起動元の<span>オブジェクト
'*               : vKeyId : 項目説明識別用の文字列
'*   備考        : スマホ版対応用
'*   更新履歴    : Rev 19.11.19 No.19_035  ios12,android9対応(s-978) by 川浪
'* ***********************************************************************/
%>
function asShowDescription(vObj, vKeyId) {
    asShowDescriptionSub(vObj, vKeyId, false);
}
<%'
'************************************************************************
'*  JS関数名    : asShowDescriptionSub
'*  機能概要    : 項目説明の表示
'*  引数        : vObj      : 起動元の<span>オブジェクト
'*              : vKeyId    : 項目説明識別用の文字列
'*              : vIsSecond : 二段目のレイヤの場合true
'*  備考        : スマホ版対応用
'*  更新履歴    : Rev 19.11.19 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 20.3.10  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************/
%>
function asShowDescriptionSub(vObj, vKeyId, vIsSecond) {
    var xId = "divDescription_" + vKeyId + "_" + (vIsSecond ? 2 : 1);
    var $divDescription = $("#" + xId);
    if ($divDescription.length === 1) {
        asShowDescriptionSub_Show(vObj, xId, vIsSecond);
        return;
    } else if ($divDescription.length > 1) {
        $divDescription.remove();
    }
    var xOptions = {
        url       : "../../../food/common_t/vbs_html_description.asp"
        , cache   : false
        , data    : { strKeyId : vKeyId, strSecond : (vIsSecond ? "Second" : "") }
        , timeout : 10000
        , type    : "POST"
    };
    if ($.fn.jquery === "1.5.1") {
        $.ajax(xOptions)
        .success(function(text) {
            asShowDescriptionSub_Done(text, vObj, vKeyId, vIsSecond);
        })
        .error(function(text) {
            asShowDescriptionSub_Fail(text, vObj, vKeyId, vIsSecond);
        });
    } else {
        $.ajax(xOptions)
        .done(function(text) {
            asShowDescriptionSub_Done(text, vObj, vKeyId, vIsSecond);
        })
        .fail(function(text) {
            asShowDescriptionSub_Fail(text, vObj, vKeyId, vIsSecond);
        });
    }
}
//コールバック関数
function asShowDescriptionSub_Done(text, vObj, vKeyId, vIsSecond) {
    if (text === "") {
        return;
    }
    var xId = "divDescription_" + vKeyId + "_" + (vIsSecond ? 2 : 1);
    var xContent;
    if (vIsSecond) {
        xContent = "<div id='" + xId + "' class='PopupWrapperSecond divLayerBase'>" + text + "</div>";
    } else {
        xContent = "<div id='" + xId + "' class='PopupWrapper divLayerBase'>" + text + "</div>";
    }
    $("#idPopupBackgroundWrapper").after(xContent);
    asShowDescriptionSub_Show(vObj, xId, vIsSecond);
}
function asShowDescriptionSub_Fail(text, vObj, vKeyId, vIsSecond) {
    if (window.console) {
        window.console.log("KeyId=" + vKeyId);
        window.console.log(text);
    }
}
function asShowDescriptionSub_Show(vObj, vId, vIsSecond) {
    var jPosition = "body";
    if (cfEqBrowserType(G_CON_BROWSER_IE)) {
        jPosition = document;
    }
    var $divDescription = $("#" + vId);
    if ($divDescription.length !== 1) {
        return;
    }
    var xBounds = vObj.getBoundingClientRect();
    var xTop = (xBounds.top + $(jPosition).scrollTop() - 10);
    var xLeft = ($(window).scrollLeft() + 20);
    if ($divDescription.children(".LayerHeight").size() === 1) {
        xTop = xTop - $divDescription.children(".LayerHeight").val();
        if (cfEqDeviceType(G_CON_DEVICE_TABLET)) {
            xTop = xTop - 40;
        }
    }
    if (vIsSecond) {
        cfOpenPopupSecond(vId, xTop, xLeft);
        $divDescription.find("img.PopupCloserSecond").click(cfClosePopupSecond);
    } else {
        cfOpenPopup(vId, xTop, xLeft);
        $divDescription.find("img.PopupCloser").click(cfClosePopup);
    }
    var xWidth = $divDescription.width();
    var xHeight = $divDescription.height();
    if (isFinite(xWidth) && isFinite(xHeight)) {
        $divDescription.css("top", "160px");
        $divDescription.css("left", "0");
    } else {
        var xLeftMinLimit = ($(window).scrollLeft() + 20);
        var xLeftMaxLimit = ($(window).scrollLeft() + $(window).width() - 20 - $divDescription.attr("offsetWidth"));
        var xNewLeft = xBounds.left + 5;
        if (xNewLeft < xLeftMinLimit) { xNewLeft = xLeftMinLimit }
        if (xNewLeft > xLeftMaxLimit) { xNewLeft = xLeftMaxLimit }
        $divDescription.css("left", xNewLeft + "px");
    }
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_EditFlgOff
'*  機能概要    : 棚卸入力更新可否フラグのクリア
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'************************************************************************
%>
function asUpdate_EditFlgOff() {

    if ($("#strWorkCreateDate").val() != undefined) {        
        var xDataMap = {
            strWorkCreateDate      : $("#strWorkCreateDate").val()
        }; 
        asDebugShowMap(xDataMap, "asUpdate_EditFlgOff");                
        csAspitAjaxJSON({
            name       : "asUpdate_EditFlgOff"
            ,url        : "../tgf200/kensakuAjax_editflg_off.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : function(data, textStatus){
            asShowMessage(json.strResultMessage);
        }
        ,error      : function(xhr, textStatus, errorThrown){
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            }
        });
    }
}
<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearchWithEditFlgOff
'*  機能概要    : 棚卸入力更新可否フラグのクリアと検索
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'************************************************************************
%>
function asMeisaiSearchWithEditFlgOff() {

    if ($("#strWorkCreateDate").val() != undefined) {        
        var xDataMap = {
            strWorkCreateDate      : $("#strWorkCreateDate").val()
        }; 
        asDebugShowMap(xDataMap, "asMeisaiSearchWithEditFlgOff");                
        csAspitAjaxJSON({
            name       : "asMeisaiSearchWithEditFlgOff"
            ,url        : "../tgf200/kensakuAjax_editflg_off.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : function(data, textStatus){
                <%'検索実行 '%>
                asMeisaiSearch();
            }
            ,error      : function(xhr, textStatus, errorThrown){
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            }
        });
    }
}




// -->
</script>
<%
End Sub
%>
