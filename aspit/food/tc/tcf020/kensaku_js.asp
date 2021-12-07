<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（Enter遷移追加） by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21&23 by 吉村
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（Enter遷移追加） by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21&23 by 吉村
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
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
var apTargetDate;
var apModified;
var apCaluculateTable;
var apSyncStatusTable = {};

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
    <%'DateObj取得'%>
    apTargetDate = cfCreateDateObj("dateTargetDate", "対象日付");
    apTargetDate.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apTargetDate.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    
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
            if (apModified) {
                if (!confirm(MSG_COMF010)) {
                    break;
                }
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgCmdUpdate":    <%'『更新』（コマンド） '%>
            <%'入力値の検証と待ち合わせ…後、更新実行'%>
            asValidateAndWait_Meisai(true, asUpdate_Meisai);
            break;
        case "imgCmdDelete":    <%'『削除』（コマンド） '%>
            <%'削除実行 '%>
            asDelete_Meisai();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgTargetDate_Calender":  <%' 『対象日付』（カレンダー） '%>
            apTargetDate.showCalendar();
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
    $(document).on("focus blur", "#lngNebikiKingaku", function(){if (this.value != "") {apModified = true;}});
    
    <%'Enter遷移(持込み数)'%>
    $(document).on("keydown", "#tblMeisai_Meisai input.txtMochikomiAmount", function(e) {
        if (cfIsKeyPressEnter(e)) {asOnEnterAmountText(this, "#tblMeisai_Meisai input.txtMochikomiAmount");}
    });
    for (var xIdxTimeRange = 1; xIdxTimeRange <= 9; xIdxTimeRange++) {
        <%'Enter遷移(生産数)'%>
        $(document).on("keydown", "#tblMeisai_Meisai input.txtSeisanAmount" + xIdxTimeRange, (function(vIdxTimeRange) {
            return function(e) {
                if (cfIsKeyPressEnter(e)) {asOnEnterAmountText(this, "#tblMeisai_Meisai input.txtSeisanAmount" + vIdxTimeRange);}
            };
        })(xIdxTimeRange));
    }
    <%'Enter遷移(持出し数)'%>
    $(document).on("keydown", "#tblMeisai_Meisai input.txtMochidashiAmount", function(e) {
        if (cfIsKeyPressEnter(e)) {asOnEnterAmountText(this, "#tblMeisai_Meisai input.txtMochidashiAmount");}
    });
    
    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateTargetDate_Y, #dateTargetDate_M, #dateTargetDate_D", apTargetDate.setWeekName);
    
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
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
    apTargetDate.setWeekName();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        asToggleHeaderLock(false);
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
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput(){
    
    <%'対象日付：日付妥当性チェック・日付範囲チェック'%>
    var $xDateY = $("#dateTargetDate_Y");
    var $xDateM = $("#dateTargetDate_M");
    var $xDateD = $("#dateTargetDate_D");
    if ($xDateY.val() != "" && $xDateM.val() != "" && $xDateD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
            return false;
        }
        if (!afValidateDateRange_jQueryObj($xDateY, $xDateM, $xDateD, "<% cwStr(cfFormatDateYMD(DateAdd("yyyy", -1, Now))) %>", "")) {
            return false;
        }
        if (!cfValidateNotFutureDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
            return false;
        }
    }
    return true;
}
<%
'************************************************************************
'*  JS関数名    : afValidateDateRange_jQueryObj
'*  機能概要    : 日付範囲チェック
'*  引数        : $ObjYear  : 年のjQueryObject
'*              : $ObjMonth : 月のjQueryObject
'*              : $ObjDay   : 日のjQueryObject
'*              : xMinDate  : 許容最小日付
'*              : xMaxDate  : 許容最大日付
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function afValidateDateRange_jQueryObj($ObjYear, $ObjMonth, $ObjDay, xMinDate, xMaxDate) {
    var xDate = "";
    if ($ObjYear && $ObjMonth && $ObjDay) {
        xDate = $ObjYear.val() + "/" + $ObjMonth.val() + "/" + $ObjDay.val();
        if (xDate === "//" || xDate === "/99/99" || xDate === "9999/99/99") {
            xDate = "";
        }
    }
    if (xDate !== "") {
        if (xMinDate && xDate < xMinDate) {
            alert(xMinDate + "以降の日付を指定してください");
            csFocus($ObjYear);
            return false;
        }
        if (xMaxDate && xDate > xMaxDate) {
            alert(xMaxDate + "以前の日付を指定してください");
            csFocus($ObjYear);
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
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
'*  機能概要    : 生産実績入力画面用のヘッダ固定のON/OFF処理
'*  引数        : vFlg：true:ヘッダ固定を有効にする(生産実績入力画面)、false:ヘッダ固定を無効にする(その他画面)
'*  備考        : PCでのみ有効
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asToggleHeaderLock(vFlg) {
<%  If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    if (vFlg) {
        <%'固定する'%>
        $("div.divCommand").removeClass("divCommandLock");
        $("div.divHeader, #divWrapKensaku, #idCommonMessageBlock, #divMeisai_Head, #divMeisai_TableHeader").addClass("menuHeaderLock");
        asAdjustMeisaiLayout();
        <%'windowスクロールに合わせてテーブルヘッダも疑似スクロールさせる'%>
        $(window).scroll(function(){
            $("#divMeisai_TableHeader").css("left", -$(window).scrollLeft()+10);
        });
    } else {
        <%'解除する'%>
        $("div.divCommand").addClass("divCommandLock");
        $("div.divHeader, #divWrapKensaku, #idCommonMessageBlock, #divMeisai_Head, #divMeisai_TableHeader").removeClass("menuHeaderLock");
        $("#divWrapKensaku").css("width", "auto");
        $(window).scroll(function(){
        });
    }
<%  End If %>
}
<%'
'************************************************************************
'*  JS関数名    : asAdjustMeisaiLayout
'*  機能概要    : 生産実績入力画面のレイアウト調整処理
'*  引数        : 無し
'*  備考        : PCでのみ有効
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asAdjustMeisaiLayout() {
<%  If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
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
        if (xWidth < 1080 && $("#blnShowKeikakuWarn").val()) {
            $("#divWrapKensaku, #divMeisai_Head").css("width", "1080px");
        } else {
            $("#divWrapKensaku, #divMeisai_Head").css("width", xWidth + "px");
        }
        $("#divMeisai_TableHeader").css("width", (xWidth + 1) + "px");
    }
<%  End If %>
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asMeisaiSearch() {
    apModified = false;
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdDelete]").hide();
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
        ,url        : "../tcf020/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
function asMeisaiSearch_success(responseText, textStatus, jqXHR) {
    <%'明細Divを表示 '%>
    $("#divMeisai").show();
    switch ($("#hidMeisaiSearchResult").val() - 0) {
    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
        <%'再計算用管理テーブル初期化'%>
        try {
            apCaluculateTable = $.parseJSON($("#idJsonArea_Meisai").text());
        } catch (e) {
            <%' エラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            asToggleHeaderLock(false);
            break;
        }
        <%'同期状態管理テーブル初期化'%>
        apSyncStatusTable = {};
        <%'コマンドボタンを表示 '%>
        $("img[name=imgCmdUpdate]").show();
        if ($("#hidShowDeleteButton").val()) {
            $("img[name=imgCmdDelete]").show();
        }
        asToggleHeaderLock(true);
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write MSG_INF007 %>");
        asToggleHeaderLock(false);
        break;
    case <% cwStr(P_CON_RESULT_CODE_MENU_MASTER_NONE) %>:
        <%' メニューマスタが登録されていません。 '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_MENU_MASTER_NONE) %>");
        asToggleHeaderLock(false);
        break;
    case <% cwStr(P_CON_RESULT_CODE_MENU_NONE) %>:
        <%' 実績入力可能なデータがありません。 '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_MENU_NONE) %>");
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
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    asToggleHeaderLock(false);
    <%If agblnDebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(responseText);
    $("#divMeisai").show();
    <%End If%>
}
function asMeisaiSearch_complete(responseText, textStatus, jqXHR) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化・スクロール位置リセット '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
    $(window).scrollTop(0);
    $(window).scrollLeft(0);
}

<%'
'************************************************************************
'*  JS関数名    : asOnFocusAmountText
'*  機能概要    : 数量入力テキストフィールドのフォーカス取得時の処理
'*  引数        : vRow : 行INDEX
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asOnFocusAmountText(vRow) {
    $("#tblMeisai_Meisai input.txtAmount_" + vRow).removeClass("hasError");
}

<%'
'************************************************************************
'*  JS関数名    : asOnEnterAmountText
'*  機能概要    : 数量入力テキストフィールドのEnter押下時の処理
'*  引数        : vObj      : イベント起動元テキストフィールド
'*              : vSelector : classセレクタ
'*  備考        : 
'*  更新履歴    : Rev 16.5.24  追加対応（Enter遷移追加） by 吉村
'************************************************************************
%>
function asOnEnterAmountText(vObj, vSelector) {
    var $inputText = $(vSelector);
    var $obj = $(vObj);
    var xNextIdx = $inputText.index(vObj) + 1;
    if (xNextIdx < $inputText.length) {
        $obj.blur();
        $inputText.eq(xNextIdx).focus().select();
    } else {
        var xSelector = vSelector;
        while (xSelector != null) {
            if (xSelector == "#tblMeisai_Meisai input.txtMochikomiAmount") {
                xSelector = "#tblMeisai_Meisai input.txtSeisanAmount1";
            } else if (xSelector.indexOf("#tblMeisai_Meisai input.txtSeisanAmount") == 0) {
                var xIdxTimeRange = xSelector.substring("#tblMeisai_Meisai input.txtSeisanAmount".length) - 0;
                if (xIdxTimeRange < 9) {
                    xSelector = "#tblMeisai_Meisai input.txtSeisanAmount" + (1+xIdxTimeRange);
                } else {
                    xSelector = "#tblMeisai_Meisai input.txtMochidashiAmount";
                }
            } else {
                xSelector = null;
                break;
            }
            if ($(xSelector).length > 0) {
                break;
            }
        }
        if (xSelector) {
            <%'一番上までスクロール'%>
            scrollTo(document.body.scrollLeft,0);
        }
        $obj.blur();
        if (xSelector) {
            $(xSelector).eq(0).focus().select();
        } else {
            $obj.focus();
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeMochikomiAmount
'*  機能概要    : 持込み数変更時の処理（フォーカスロスト・Enter押下）
'*  引数        : vRow : 行INDEX
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No23 by 吉村
'************************************************************************
%>
function asOnChangeMochikomiAmount(vRow) {
    var xColId = "MochikomiAmount";
    <%'入力チェック（数値チェック(4,0)、マイナスチェック）'%>
    var $xObj = $("#txtMochikomiAmount_" + vRow);
    if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
        $xObj.val("");
        return;
    }
    if (!cfValidateMinus_jQueryObj($xObj)) {
        $xObj.val("");
        return;
    }
    if (apCaluculateTable.arrRecords[vRow][xColId] === 0 && $xObj.val() === "") {
        <%'変更なし'%>
        return;
    }
    var xAmount = $xObj.val() - 0;
    <%'再計算'%>
    asCaluculateAmount(vRow, xColId, xAmount);
    <%'DBとの同期'%>
    asSyncDatabase(vRow, xColId, xAmount, "");
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeSeisanAmount
'*  機能概要    : 時間帯生産数変更時の処理（フォーカスロスト・Enter押下）
'*  引数        : vIdxTimeRange : 時間帯INDEX
'*              : vRow          : 行INDEX
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No23 by 吉村
'************************************************************************
%>
function asOnChangeSeisanAmount(vIdxTimeRange, vRow) {
    var xColId = "SeisanAmount" + vIdxTimeRange;
    <%'入力チェック（数値チェック(4,0)、マイナスチェック）'%>
    var $xObj = $("#txtSeisanAmount" + vIdxTimeRange + "_" + vRow);
    if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
        $xObj.val("");
        return;
    }
    if (!cfValidateMinus_jQueryObj($xObj)) {
        $xObj.val("");
        return;
    }
    if (apCaluculateTable.arrRecords[vRow][xColId] === 0 && $xObj.val() === "") {
        if (apCaluculateTable.arrRecords[vRow]["TotalAmount"] < 0) {
            $("#tblMeisai_Meisai input.txtAmount_" + vRow).addClass("hasError");
        }
        <%'変更なし'%>
        return;
    }
    var xAmount = $xObj.val() - 0;
    <%'再計算'%>
    asCaluculateAmount(vRow, xColId, xAmount);
    <%'合計行がマイナスになったならエラー行扱い'%>
    if (apCaluculateTable.arrRecords[vRow]["TotalAmount"] < 0) {
        $("#tblMeisai_Meisai input.txtAmount_" + vRow).addClass("hasError");
    }
    <%'DBとの同期'%>
    asSyncDatabase(vRow, xColId, xAmount, "");
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeMochidashiAmount
'*  機能概要    : 持出し数変更時の処理（フォーカスロスト・Enter押下）
'*  引数        : vRow : 行INDEX
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No23 by 吉村
'************************************************************************
%>
function asOnChangeMochidashiAmount(vRow) {
    var xColId = "MochidashiAmount";
    <%'入力チェック（数値チェック(4,0)、マイナスチェック）'%>
    var $xObj = $("#txtMochidashiAmount_" + vRow);
    if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 0)) {
        $xObj.val("");
        return;
    }
    if (!cfValidateMinus_jQueryObj($xObj)) {
        $xObj.val("");
        return;
    }
    if (apCaluculateTable.arrRecords[vRow][xColId] === 0 && $xObj.val() === "") {
        if (apCaluculateTable.arrRecords[vRow]["TotalAmount"] < 0) {
            $("#tblMeisai_Meisai input.txtAmount_" + vRow).addClass("hasError");
        }
        <%'変更なし'%>
        return;
    }
    var xAmount = $xObj.val() - 0;
    <%'再計算'%>
    asCaluculateAmount(vRow, xColId, xAmount);
    <%'合計行がマイナスになったならエラー行扱い'%>
    if (apCaluculateTable.arrRecords[vRow]["TotalAmount"] < 0) {
        $("#tblMeisai_Meisai input.txtAmount_" + vRow).addClass("hasError");
    }
    <%'DBとの同期'%>
    asSyncDatabase(vRow, xColId, xAmount, "");
}

<%'
'************************************************************************
'*  JS関数名    : asCaluculateAmount
'*  機能概要    : 再計算処理
'*  引数        : vRow      : 行INDEX
'*              : vColId    : 列識別名
'*              : vAmount   : 値
'*  備考        : apCaluculateTableの構造について。
'*              : {"lngRecordCount"     :画面表示行数
'*              : ,"arrRecords"         :行データ配列（内容は後述）
'*              : ,"TotalHidden"        :合計数非表示分合計
'*              : ,"Goukei_TotalAmount" :合計数合計
'*              : }
'*              : "arrRecords"の配列中の行データについて。
'*              : {"MochikomiAmount"   :ﾒﾆｭｰ別持込み数（画面表示分）
'*              : ,"SeisanAmount1"     :ﾒﾆｭｰ別時間帯1生産数（画面表示分）
'*              :         :
'*              : ,"SeisanAmount9"     :ﾒﾆｭｰ別時間帯9生産数（画面表示分）
'*              : ,"MochidashiAmount"  :ﾒﾆｭｰ別持出し数（画面表示分）
'*              : ,"SeisanTotalAmount" :ﾒﾆｭｰ別店内生産数（画面表示分）
'*              : ,"TotalAmount"       :ﾒﾆｭｰ別合計数（画面表示分）
'*              : }
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asCaluculateAmount(vRow, vColId, vAmount) {
    <%'更新値の設定'%>
    apCaluculateTable.arrRecords[vRow][vColId] = vAmount;
    <%'店内生産数・合計数(横計)の再計算'%>
    var xRecord = apCaluculateTable.arrRecords[vRow];
    xRecord["SeisanTotalAmount"] = xRecord["SeisanAmount1"]
                                 + xRecord["SeisanAmount2"]
                                 + xRecord["SeisanAmount3"]
                                 + xRecord["SeisanAmount4"]
                                 + xRecord["SeisanAmount5"]
                                 + xRecord["SeisanAmount6"]
                                 + xRecord["SeisanAmount7"]
                                 + xRecord["SeisanAmount8"]
                                 + xRecord["SeisanAmount9"];
    xRecord["TotalAmount"] = xRecord["SeisanTotalAmount"] + xRecord["MochikomiAmount"] - xRecord["MochidashiAmount"];
    $("#idSeisanTotalAmount_" + vRow).text(xRecord["SeisanTotalAmount"]);
    $("#idTotalAmount_" + vRow).text(xRecord["TotalAmount"]);
    <%'総合計数の再計算'%>
    var xGoukei = apCaluculateTable["TotalHidden"];
    for (var xRowIdx = 0; xRowIdx < apCaluculateTable.lngRecordCount; xRowIdx++) {
        xGoukei += apCaluculateTable.arrRecords[xRowIdx]["TotalAmount"];
    }
    apCaluculateTable["Goukei_TotalAmount"] = xGoukei
    $("#idGoukei_TotalAmount").text(apCaluculateTable["Goukei_TotalAmount"]);
}

<%'
'************************************************************************
'*  JS関数名    : asSyncDatabase
'*  機能概要    : DBとの同期処理
'*  引数        : vRow      : 行INDEX
'*              : vColId    : 列識別名
'*              : vAmount   : 値
'*              : vRetryKey : リトライ時は識別用キー、そうでない場合は空文字
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asSyncDatabase(vRow, vColId, vAmount, vRetryKey) {
    apModified = true;
    var xMsec = (new Date()).getTime();
    var xSyncStatus = {
         isFinished         : false
        ,row                : vRow
        ,colId              : vColId
        ,msec               : xMsec
        ,retryKey           : vRetryKey
    };
    var xKey = vRow + "_" + vColId + "_" + xMsec;
    var xDataMap = {
         strLogName         : $("#strLogName").val()
        ,strWorkCreateDate  : $("#strWorkCreateDate").val()
        ,strMenuCd          : $("#hidMenuMeisai_MenuCd_" + vRow).val()
        ,strColId           : vColId
        ,lngAmount          : vAmount
        ,strKey             : xKey
    }
    asDebugShowMap(xDataMap, "asSyncDatabase");
    
    apSyncStatusTable[xKey] = xSyncStatus;
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asSyncDatabase"
        ,url        : "../tcf020/meisai_ajax_sync.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            var xRetryKey = apSyncStatusTable[json.strKey].retryKey;
            if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%'同期成功・同期管理TableからSyncStatusを削除'%>
                if (xRetryKey) {
                    delete apSyncStatusTable[xRetryKey];
                }
                delete apSyncStatusTable[json.strKey];
            } else {
                <%'同期失敗・未リトライならば１回リトライ'%>
                apSyncStatusTable[json.strKey].isFinished = true;
                if (xRetryKey) {
                    apSyncStatusTable[vType][xRetryKey].isFinished = true;
                } else {
                    asSyncDatabase(vRow, vColId, vAmount, json.strKey);
                }
            }
        }
        <%'固有のAjaxエラー処理・共通後処理は無し'%>
    });
}

<%
'************************************************************************
'*  JS関数名    : asValidateAndWait_Meisai
'*  機能概要    : 入力値の検証と同期待ち合わせ(ﾒﾆｭｰ別生産計画入力画面)
'*  引数        : vValidateFlg   : 入力値検証要否
'*              : vFunction      : 待ち合わせ後に実行する処理
'*              : vErrorFunction : 待ち合わせの異常終了時に実行する処理
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asValidateAndWait_Meisai(vValidateFlg, vFunction, vErrorFunction) {
    if (vValidateFlg) {
        <%'入力チェック・値引金額（数値チェック(8,0)、マイナスチェック）'%>
        var $xObj = $("#lngNebikiKingaku");
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
            return;
        }
        if (!cfValidateMinus_jQueryObj($xObj)) {
            return;
        }
        <%'入力値の検証・合計がマイナスとなる入力はＮＧ'%>
        for (var xRowIdx = 0; xRowIdx < apCaluculateTable.lngRecordCount; xRowIdx++) {
            if (apCaluculateTable.arrRecords[xRowIdx]["TotalAmount"] < 0) {
                alert("合計がマイナスになる行があります。");
                csFocus($("#txtMochidashiAmount_" + xRowIdx));
                return;
            }
        }
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'同期待ち合わせの開始'%>
    var xValidateLimit = (new Date()).getTime() + <% cwStr(P_CON_SYNC_TIMEOUT) %>;
    asWaitSync_Meisai(vFunction, vErrorFunction, xValidateLimit, false);
}
<%
'************************************************************************
'*  JS関数名    : asWaitSync_Meisai
'*  機能概要    : 同期待ち合わせの処理
'*  引数        : vFunction : 待ち合わせ後に実行する処理
'*              : vErrorFunction : 待ち合わせの異常終了時に実行する処理
'*              : vValidateLimit : 待ち合わせ限界Time値
'*              : vRetryDone     : リトライ発行済みの場合true
'*  備考        : apSyncStatusTableの構造について。
'*              : 初期状態は、空のオブジェクト。
'*              : 以下のオブジェクトが格納される。
'*              : キー：(行INDEX)_(列識別名)_(ミリ秒)
'*              : 値：以下のオブジェクト
'*              :     ・キー:isFinished、       値:(終了済みの場合true)
'*              :     ・キー:row、              値:(行INDEX)
'*              :     ・キー:colId、            値:(列識別名)
'*              :     ・キー:msec、             値:(ミリ秒)
'*              :     ・キー:retryKey、         値:(リトライの場合前回のキー)
'*              : 待ち合わせの異常終了時はafAjaxWaitHide()でajaxWait画面非表示化
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asWaitSync_Meisai(vFunction, vErrorFunction, vValidateLimit, vRetryDone) {
    var xRetryDone = vRetryDone;
    var xResult = true;
    var xMsec = (new Date()).getTime();
    if (vRetryDone) {
        for (var xKey in apSyncStatusTable) {
            xResult = false;
            var xSyncStatus = apSyncStatusTable[xKey];
            if (xSyncStatus && xSyncStatus.retryKey && xSyncStatus.isFinished) {
                <%'リトライエラー'%>
                asConsoleLog("リトライエラー");
                asConsoleLog(apSyncStatusTable);
                if (vErrorFunction) {
                    vErrorFunction();
                } else {
                    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                    asAdjustMeisaiLayout();
                }
                <%'ajaxWait画面非表示化'%>
                afAjaxWaitHide();
                return;
            }
        }
    } else {
        var xRetryTargetTable = {};
        var xRetryFlag = false;
        for (var xKey in apSyncStatusTable) {
            var xSyncStatus = apSyncStatusTable[xKey];
            if (xSyncStatus) {
                xResult = false;
                if (xMsec - xSyncStatus.msec > <% cwStr(P_CON_UPDATE_SYNC_INTERVAL) %>) {
                    <%'リトライ対象'%>
                    var xAmount = $("#txt" + xSyncStatus.colId + "_" + xSyncStatus.row).val();
                    xRetryTargetTable[xSyncStatus.row + "_" + xSyncStatus.colId] = {row:xSyncStatus.row,colId:xSyncStatus.colId,amount:xAmount};
                    xRetryFlag = true;
                } else {
                    xRetryFlag = false;
                    break;
                }
            }
        }
        if (xRetryFlag) {
            <%'同期状態管理テーブル初期化'%>
            apSyncStatusTable = {};
            for (var xKey in xRetryTargetTable) {
                <%'リトライの同期処理発行'%>
                asSyncDatabase(xRetryTargetTable[xKey].row, xRetryTargetTable[xKey].colId, xRetryTargetTable[xKey].amount, "");
            }
            xRetryDone = true;
        }
    }
    if (xResult) {
        <%'待ち合わせＯＫ'%>
        vFunction();
    } else {
        if (xMsec < vValidateLimit) {
            <%'完了待ち合わせ'%>
            setTimeout(function(){asWaitSync_Meisai(vFunction, vErrorFunction, vValidateLimit, xRetryDone);}, <% cwStr(P_CON_UPDATE_SYNC_INTERVAL) %>);
        } else {
            <%'タイムアウト'%>
            asConsoleLog("同期待ち合わせがタイムアウト");
            asConsoleLog(apSyncStatusTable);
            if (vErrorFunction) {
                vErrorFunction();
            } else {
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                asAdjustMeisaiLayout();
            }
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    asValidateAndWait_Meisai(true, function(){
        <%' 明細Div・コマンドボタンを非表示 '%>
        $("#divMeisai").hide();
        $("img[name=imgCmdUpdate]").hide();
        $("img[name=imgCmdDelete]").hide();
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow()
        var xstrSourceId;
        var xlngCurrentPage;
        if (vObj != undefined) {
            xstrSourceId = vObj.id;
            switch (vObj.id) {
            case "imgPagePrev2_MeisaiSearch": <%'先頭ページに戻る'%>
                xlngCurrentPage = 1;
                break;
            case "imgPagePrev_MeisaiSearch":  <%'前ページに戻る'%>
                xlngCurrentPage = $("#lngCurrentPage").val() - 1;
                break;
            case "lngCurrentPage":          <%'指定ページへ移動'%>
                xlngCurrentPage = $("#lngCurrentPage").val() - 0;
                break;
            case "imgPageNext_MeisaiSearch":  <%'次ページに進む'%>
                xlngCurrentPage = $("#lngCurrentPage").val() - 0 + 1;
                break;
            case "imgPageNext2_MeisaiSearch": <%'最終ページに進む'%>
                xlngCurrentPage = $("#hidMaxPage").val() - 0;
                break;
            case "lngMeisaiDisplayCount":   <%'表示件数変更'%>
                xlngCurrentPage = 1;
                break;
            }
        }
        <%'パラメータ取得 '%>
        var xDataMap = {
             strLogName         : $("#strLogName").val()
            ,lngTenpo           : $("#hidTenpo").val()
            ,lngTenpoCd         : $("#hidTenpoCd").val()
            ,dateTargetDate     : $("#hidTargetDate").val()
            ,lngDisplayCount    : $("#lngMeisaiDisplayCount").val()
            ,strWorkCreateDate  : $("#strWorkCreateDate").val()
            ,lngNebikiKingaku   : $("#lngNebikiKingaku").val()
            ,blnShowKeikakuWarn : $("#blnShowKeikakuWarn").val()
            ,lngCurrentPage     : xlngCurrentPage
            ,strSourceId        : xstrSourceId
        };
        asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
        <%' 明細の検索条件部以外をクリア '%>
        $("#divResult_MeisaiSearch").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
             selector   : "#divResult_MeisaiSearch"
            ,name       : "asReDisplay_MeisaiSearch"
            ,url        : "../tcf020/kensakuLoad_meisai.asp"
            ,data       : xDataMap
            ,procid     : PROCID
            ,success    : asMeisaiSearch_success
            ,error      : asMeisaiSearch_error
            ,complete   : asMeisaiSearch_complete
        });
    });
}

<%'
'************************************************************************
'*  JS関数名    : asUpdate_Meisai
'*  機能概要    : 更新実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asUpdate_Meisai() {
    if (!confirm(MSG_COMF003)) {
        afAjaxWaitHide();
        return;
    }
    
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdDelete]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = {
         strLogName         : $("#strLogName").val()
        ,lngTenpoCd         : $("#hidTenpoCd").val()
        ,dateTargetDate     : $("#hidTargetDate").val()
        ,strWorkCreateDate  : $("#strWorkCreateDate").val()
        ,lngNebikiKingaku   : $("#lngNebikiKingaku").val()
        ,strSourceId        : "Update"
    };
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asUpdate_Meisai"
        ,url        : "../tcf020/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            asShowMessage(json.strResultMessage);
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
            asToggleDivKensaku(false);
            asToggleHeaderLock(false);
            afAjaxWaitHide();
            apModified = false;
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asDelete_Meisai
'*  機能概要    : 削除実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asDelete_Meisai() {
    if (!confirm(MSG_COMF004)) {
        afAjaxWaitHide();
        return;
    }
    
    <%'一番上にスクロールさせる '%>
    $(window).scrollTop(0);
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    $("img[name=imgCmdDelete]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = {
         strLogName         : $("#strLogName").val()
        ,lngTenpoCd         : $("#hidTenpoCd").val()
        ,dateTargetDate     : $("#hidTargetDate").val()
        ,strWorkCreateDate  : $("#strWorkCreateDate").val()
        ,strSourceId        : "Delete"
    };
    asDebugShowMap(xDataMap, "asDelete_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asDelete_Meisai"
        ,url        : "../tcf020/kensakuAjax_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            asShowMessage(json.strResultMessage);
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
            asToggleDivKensaku(false);
            asToggleHeaderLock(false);
            afAjaxWaitHide();
            apModified = false;
        }
    });
}
// -->
</script>
<%
End Sub
%>
