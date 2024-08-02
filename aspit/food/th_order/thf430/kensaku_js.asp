<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'*              : Rev 17.10.4  No.17_060 ソフメリ連携利用時の発注入力画面の検索条件追加(s-749) by 吉村
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
'*              : Rev 17.10.4  No.17_060 ソフメリ連携利用時の発注入力画面の検索条件追加(s-749) by 吉村
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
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
    '発注分類セレクト(発注用)を使用
    Call csIncludeHacchuBunruiHacchuSelectHeader_Param("strHacchuBunrui", agblnDebugMode)
    '仕入先セレクト・検索レイヤを使用
    Call csIncludeShiiresaki_thf020_SelectHeader_Param("strShiiresakiHaisou", agblnDebugMode)
    Call csIncludeShiiresaki_thf020_SearchHeader_Param(True, agblnDebugMode)
    '食材大分類セレクトを使用
    Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("lngShokuzaiDaiBunrui", agblnDebugMode)
    '食材中分類セレクトを使用
    Call csIncludeShokuzaiChuBunruiSelectHeader_Param("lngShokuzaiChuBunrui", agblnDebugMode)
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
var apDetailParameter;
var apHacchuSouteibi;
var apModified;
var apExistsNotUpdatedOuter;
var apCaluculateTable;
var apRecordCntDetailLayer;
var apModifiedDetailLayer;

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
    apDetailParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apHacchuSouteibi = cfCreateDateObj("dateHacchuSouteibi", "発注想定日");
    apHacchuSouteibi.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apHacchuSouteibi.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    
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
        case "imgHacchuSouteibi_Calender":  <%' 『発注想定日/納品日』（カレンダー） '%>
            apHacchuSouteibi.showCalendar();
            break;
        case "imgDetailLayer_JisshiDate_Calender":  <%' 『実施日』（カレンダー） '%>
            asDetailLayer_ShowCalendar(this);
            break;
        case "imgDetailLayer_AddRow":  <%' 『行追加』（ボタン） '%>
            asDetailLayer_AddRow();
            break;
        case "imgDetailLayer_Insert":  <%' 『登録』（ボタン） '%>
            asDetailLayer_Insert();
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
    <%'メニューに戻るボタン・イベント割り当て直し'%>
    $("#imgBackToMenu").attr("onclick", false);
    $(document).on("click", "#imgBackToMenu", function() {
        var xMessage = apModified ? "<% Response.Write MSG_COMF007 %>" : "<% Response.Write Replace(MSG_COMF001, "{0}", P_CON_TITLE_BROWSER) %>";
        if (confirm(xMessage)) {
            frmMenu.submit();
        }
    });
    
    <%'現在時刻の定期更新'%>
    var xMomentServerDateTime = moment("<% cwStr(apstrServerDateTime) %>", "YYYY/MM/DD HH:mm:ss");
    var $xCurrentTimeMain = $("#idCurrentTimeMain");
    setInterval(function() {
        xMomentServerDateTime.add(1, "seconds");
        $xCurrentTimeMain.text(xMomentServerDateTime.format("HH:mm"));
    }, 1000);
    
    <%'日付指定'%>
    $(document).on("click", "#idDateType input.lngDateType", asChangeDateType);
    <%'仕入先セレクト'%>
    $(document).on("change", "#strShiiresakiHaisou", asChangeShiiresakiHaisou);
    <%'食材コード・指定方法'%>
    $(document).on("click", "#idShokuzaiCdShiteiMethod input[name=lngShokuzaiCdShiteiMethod]", asChangeShokuzaiCdShiteiMethod);
    <%'カレンダーの設定'%>
    $(document).on("change", "#dateHacchuSouteibi_Y, #dateHacchuSouteibi_M, #dateHacchuSouteibi_D", apHacchuSouteibi.setWeekName);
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
    <%'設定ボタン'%>
    $(document).on("click", "#tblMeisai_Meisai img.imgShowDetailLayer", asShowDetailLayer);
    <%'レイヤ明細編集'%>
    $(document).on("change", "#tbodyMeisai_detailLayer input, #tbodyMeisai_detailLayer select", function(){apModifiedDetailLayer = true});
    $(document).on("change", "#tbodyMeisai_detailLayer input.detailLayer_curHacchuAmount", function(){
        var xTotalAmount = 0;
        $("#tbodyMeisai_detailLayer input.detailLayer_curHacchuAmount").each(function() {
            var xHacchuAmount = $(this).val() - 0;
            if (xHacchuAmount) {
                xTotalAmount += xHacchuAmount;
            }
        });
        $("#detailLayer_lngTotalAmount").text(cfNumericToCommaString(xTotalAmount));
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.10.4  No.17_060 ソフメリ連携利用時の発注入力画面の検索条件追加(s-749) by 吉村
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
    asChangeDateType();
    asChangeShiiresakiHaisou();
    asChangeShokuzaiCdShiteiMethod();
    apHacchuSouteibi.setWeekName();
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput() {
    var $xObj, $xObj2;
    
    <%'発注想定日/納品日：日付妥当性チェック・過去日付チェック '%>
    var $xDateY = $("#dateHacchuSouteibi_Y");
    var $xDateM = $("#dateHacchuSouteibi_M");
    var $xDateD = $("#dateHacchuSouteibi_D");
    if ($xDateY.val() != "" && $xDateM.val() != "" && $xDateD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
            return false;
        }
    }
    if (cfGetDateByKey("dateHacchuSouteibi") < $("#idSelect_Common_KitenDay").val()) {
        alert("過去日付は入力できません。");
        $xDateY.focus();
        return false;
    }
    
    <%'食材コード：食材コードチェック・半角文字数チェック(13)・大小比較チェック '%>
    var xMethod = $("#idShokuzaiCdShiteiMethod input[name=lngShokuzaiCdShiteiMethod]:checked").val();
    switch(xMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        $xObj = $("#strShokuzaiCdFrom");
        $xObj2 = $("#strShokuzaiCdTo");
        cfConvertToHankaku_jQueryObj($xObj);
        if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj, "食材コード", true)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfConvertToHankaku_jQueryObj($xObj2);
            if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2, "食材コード", true)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
                return false;
            }
            if ($xObj.val() != "" && $xObj2.val() != "") {
                if ($xObj.val() > $xObj2.val()) {
                    alert("食材コードの範囲指定が誤っています");
                    $xObj.focus();
                    return false;
                }
            }
        } else {
            $xObj2.val("");
        }
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        $xObj = $("#strShokuzaiCd");
        $xObj2 = $("#strShokuzaiCdTemp");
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
                if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2, "食材コード", true)) {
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
    <%'食材名称：禁則チェック・全角文字数チェック(50)'%>
    $xObj = $("#strShokuzaiName");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    
    <%'絞込条件(発注分類・仕入先・食材大分類)選択チェック'%>
    if ($("#strHacchuBunrui").val() == 0 && $("#strShiiresakiHaisou").val() == 0 && $("#lngShokuzaiDaiBunrui").val() == 0){
        if (confirm("絞込条件が選択されておりません。\n検索結果の表示に時間がかかる可能性がありますが、\nよろしいでしょうか？") == false){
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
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
        if (xWidth < 2205 && $("#blnShowKeikakuWarn").val()) {
            $("#divWrapKensaku, #divMeisai_Head").css("width", "2205px");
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeShiiresakiHaisou() {
    var xValue = $("#strShiiresakiHaisou").val();
    if (xValue && xValue != 0) {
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
    } else {
        $("#lngShiiresaki").val(0);
        $("#lngHaisou").val(0);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeDateType
'*  機能概要    : 日付指定の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.10.4  No.17_060 ソフメリ連携利用時の発注入力画面の検索条件追加(s-749) by 吉村
'************************************************************************
%>
function asChangeDateType() {
    switch ($("#idDateType input.lngDateType:checked").val()) {
    case "<% cwStr(P_CON_DATE_TYPE_HACCHU_DATE) %>":
        $("#dateHacchuSouteibi_Label").text("発注想定日");
        apHacchuSouteibi.name = "発注想定日";
        break;
    case "<% cwStr(P_CON_DATE_TYPE_NOUHIN_DATE) %>":
        $("#dateHacchuSouteibi_Label").text("納品日");
        apHacchuSouteibi.name = "納品日";
        break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeShokuzaiCdShiteiMethod
'*  機能概要    : 食材コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
function asChangeShokuzaiCdShiteiMethod() {
    var xShokuzaiCdShiteiMethod = $("#idShokuzaiCdShiteiMethod input[name=lngShokuzaiCdShiteiMethod]:checked").val();
    switch (xShokuzaiCdShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strShokuzaiCdFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strShokuzaiCdTo").prop("disabled", true).addClass("txtDisabled");
        $("#strShokuzaiCd").prop("disabled", true).addClass("txtDisabled");
        $("#idShokuzaiCdTextArea").hide();
        $("#idShokuzaiCdText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strShokuzaiCdFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strShokuzaiCdTo").prop("disabled", true).addClass("txtDisabled");
        $("#strShokuzaiCd").prop("disabled", false).removeClass("txtDisabled");
        $("#idShokuzaiCdText").hide();
        $("#idShokuzaiCdTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strShokuzaiCdFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strShokuzaiCdTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strShokuzaiCd").prop("disabled", true).addClass("txtDisabled");
        $("#idShokuzaiCdTextArea").hide();
        $("#idShokuzaiCdText").show();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : vName : "imgCmdSearch":検索実行、"imgCmdOrderEnteredSearch":発注入力済検索
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.7.26  No.17_042  ソフメリ発注データ取込時のキー項目 by 力久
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
        ,url        : "../thf430/kensakuLoad_meisai.asp"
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
            asConsoleLog("再計算用管理テーブル初期化エラー", e);
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            asAdjustMeisaiLayout();
            break;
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
            apMeisaiParameter.addFormDefById("strNouhinDate_" + xIdx);
            apMeisaiParameter.addFormDefById("strShokuzaiCd_" + xIdx);
            apMeisaiParameter.addFormDefById("lngShiiresakiCd_" + xIdx);
            apMeisaiParameter.addFormDefById("strJisshiDate_" + xIdx);
            apMeisaiParameter.addFormDefById("strEatingKind_" + xIdx);
            apMeisaiParameter.addFormDefById("lngTeikyoTimeCd_" + xIdx);
            apMeisaiParameter.addFormDefById("strMenuName_" + xIdx);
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
    case <% cwStr(P_CON_RESULT_CODE_HACCHU_DATE_PAST) %>:
        <%' 発注想定日超過 '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_HACCHU_DATE_PAST) %>");
        asToggleHeaderLock(false);
        break;
    case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
        <%' データ無し '%>
        asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NO_DATA) %>");
        asToggleHeaderLock(false);
        break;
    case <% cwStr(P_CON_RESULT_CODE_LIMIT_EXCEEDED) %>:
        <%' 上限超過 '%>
        asShowMessage(cfReplaceMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_LIMIT_EXCEEDED) %>", $("#hidMaxHacchuCount").val()));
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
function asOnChangeHacchuAmount() {
    var xIdx = this.id.substring(16) - 0;
    var $curHacchuAmount = $(this);
    <%'未更新マーク表示判定'%>
    var xHacchuAmount = $curHacchuAmount.val() - 0;
    if (xHacchuAmount == apCaluculateTable.arrRecords[xIdx].DefaultAmount && apCaluculateTable.arrRecords[xIdx].TekiyouUpdate == 0) {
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
    $("#idKingaku_" + xIdx).text(cfNumericToCommaString(apCaluculateTable.arrRecords[xIdx].Kingaku));
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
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
            if (apCaluculateTable.arrRecords[xIdx].Kingaku > 9999999) {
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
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
    
    asReDisplay_MeisaiSearchSub(xlngMeisaiDisplayCount, xlngPageHoukou, xlngRcdNumber, vObj.id);
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearchSub
'*  機能概要    : 明細再表示処理詳細（明細表示部）
'*  引数        : vlngMeisaiDisplayCount : 明細表示件数
'*              : vlngPageHoukou         : ページ方向
'*              : vlngRcdNumber          : レコードNo
'*              : vstrSourceId           : 起動元ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
function asReDisplay_MeisaiSearchSub(vlngMeisaiDisplayCount, vlngPageHoukou, vlngRcdNumber, vstrSourceId) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngSortOrder"]     = $("#hidSortOrder").val();
    xDataMap["lngDisplayCount"] = vlngMeisaiDisplayCount;
    xDataMap["lngPageHoukou"] = vlngPageHoukou;
    xDataMap["lngRcdNumber"] = vlngRcdNumber;
    xDataMap["strSourceId"] = vstrSourceId;
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../thf430/kensakuLoad_meisai.asp"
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
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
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
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asUpdate_Meisai"
        ,url        : "../thf430/kensakuLoad_update.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            <%'明細Divを表示 '%>
            $("#divMeisai").show();
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(responseText);
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            asToggleHeaderLock(false);
            afAjaxWaitHide();
            apModified = false;
        }
    });
}

<%
'******
'*----- 詳細入力レイヤ関連の関数
'******
%>
var apdetailLayer_HacchuTanka = 0;
var apdetailLayer_LimitAmount = 0;
var apdetailLayer_DecimalHacchu = 0;
<%'
'************************************************************************
'*  JS関数名    : asShowDetailLayer
'*  機能概要    : 詳細入力レイヤ表示処理
'*  引数        : 無し
'*  備考        : thisは設定ボタン
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
%>
function asShowDetailLayer() {
    <%'入力値を検証する '%>
    if (!afValidateInput_MeisaiSearch()) {
        return;
    }
    var xIdx = this.id.substring(19) - 0;
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["strNouhinDate"] = xDataMap["strNouhinDate_" + xIdx];
    xDataMap["strShokuzaiCd"] = xDataMap["strShokuzaiCd_" + xIdx];
    xDataMap["lngShiiresakiCd"] = xDataMap["lngShiiresakiCd_" + xIdx];
    asDebugShowMap(xDataMap, "asShowDetailLayer")
    <%' レイヤメインDivをクリア '%>
    $("#divDetailLayerMain").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divDetailLayerMain"
        ,name       : "asShowDetailLayer"
        ,url        : "../thf430/kensakuLoad_detailLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            apRecordCntDetailLayer = $("#detailLayer_RecordCnt").val() - 0;
            <%'詳細入力レイヤParameterObjの初期化 '%>
            apDetailParameter.initialize();
            apDetailParameter.addFormDefById("strWorkCreateDate");
            for (var xIdx = 0; xIdx < apRecordCntDetailLayer ; xIdx++) {
                asDetailLayer_AddParameter(xIdx);
            }
            apdetailLayer_HacchuTanka = $("#detailLayer_HacchuTanka").val() - 0;
            apdetailLayer_LimitAmount = $("#detailLayer_LimitAmount").val() - 0;
            apdetailLayer_DecimalHacchu = $("#detailLayer_DecimalHacchu").val() - 0;
            <%' 詳細入力レイヤ表示 '%>
            asShowLayer("divDetailLayer");
            <%' レイヤ非表示確認処理の設定 '%>
            apModifiedDetailLayer = false;
            cfConfirmClosePopup = function() {
                if ($(".PopupBackgroundWrapperSecond").css("display") == "none") {
                    if (apModifiedDetailLayer) {
                        if (!confirm(MSG_COMF010)) {
                            return false;
                        }
                    }
                    cfConfirmClosePopup = function() {return true};
                }
                return true;
            }
        }
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asDetailLayer_AddParameter
'*  機能概要    : ParameterObjへのパラメタ追加（詳細入力レイヤ）
'*  引数        : vIdx : インデックス
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
function asDetailLayer_AddParameter(vIdx) {
    apDetailParameter.addFormDefById("detailLayer_curHacchuAmount_" + vIdx);
    apDetailParameter.addFormDefById("detailLayer_JisshiDate_" + vIdx + "_Y");
    apDetailParameter.addFormDefById("detailLayer_lngTeikyoTime_" + vIdx);
    apDetailParameter.addFormDefById("detailLayer_strEatingKind_" + vIdx);
    apDetailParameter.addFormDefById("detailLayer_strMenuName_" + vIdx);
    apDetailParameter.addFormDefById("detailLayer_strInstruction_" + vIdx);
}

<%'
'************************************************************************
'*  JS関数名    : asDetailLayer_ShowCalendar
'*  機能概要    : 実施日カレンダー表示処理（詳細入力レイヤ）
'*  引数        : vObj : カレンダーボタン
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
function asDetailLayer_ShowCalendar(vObj) {
    var xIdx = vObj.id.substring(35) - 0;
    csSetCalender("detailLayer_JisshiDate_" + xIdx + "_Y"
                , "detailLayer_JisshiDate_" + xIdx + "_M"
                , "detailLayer_JisshiDate_" + xIdx + "_D"
                , "実施日"
                , ""
                , function() {
                    var xMoment = moment(cfGetDateByKey("detailLayer_JisshiDate_" + xIdx), "YYYY/MM/DD");
                    $("#detailLayer_idJisshiDate_" + xIdx).text(xMoment.format("MM/DD"));
                    apModifiedDetailLayer = true;
                }
                , "<% cwStr(P_CON_MIN_YEAR) %>"
                , "<% cwStr(P_CON_MAX_YEAR) %>"
                , 100
                , 100);
}
<%'
'************************************************************************
'*  JS関数名    : asDetailLayer_AddRow
'*  機能概要    : 行追加処理（詳細入力レイヤ）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
function asDetailLayer_AddRow() {
    <% '現在の表示件数→追加行のINDEX' %>
    var xIdx = apRecordCntDetailLayer;
    
    <% 'コピー元からクローンオブジェクト作成' %>
    var $xClone = $("#tbodyBase_AddRow tr").clone();
    
    <% 'クローンオブジェクトへのID設定' %>
    $xClone.find("input.id_detailLayer_curHacchuAmount").attr("id", "detailLayer_curHacchuAmount_" + xIdx);
    $xClone.find("span.id_detailLayer_idJisshiDate").attr("id", "detailLayer_idJisshiDate_" + xIdx);
    $xClone.find("input.id_detailLayer_JisshiDate_Y").attr("id", "detailLayer_JisshiDate_" + xIdx + "_Y");
    $xClone.find("input.id_detailLayer_JisshiDate_M").attr("id", "detailLayer_JisshiDate_" + xIdx + "_M");
    $xClone.find("input.id_detailLayer_JisshiDate_D").attr("id", "detailLayer_JisshiDate_" + xIdx + "_D");
    $xClone.find("img.id_imgDetailLayer_JisshiDate_Calender").attr("id", "imgDetailLayer_JisshiDate_Calender_" + xIdx);
    $xClone.find("select.id_detailLayer_lngTeikyoTime").attr("id", "detailLayer_lngTeikyoTime_" + xIdx);
    $xClone.find("input.id_detailLayer_strEatingKind").attr("id", "detailLayer_strEatingKind_" + xIdx);
    $xClone.find("input.id_detailLayer_strMenuName").attr("id", "detailLayer_strMenuName_" + xIdx);
    $xClone.find("input.id_detailLayer_strInstruction").attr("id", "detailLayer_strInstruction_" + xIdx);
    
    <% '表示テーブルへクローン情報を差し込み' %>
    $xClone.appendTo("#tbodyMeisai_detailLayer");
    
    <% 'パラメタ追加' %>
    asDetailLayer_AddParameter(xIdx);
    
    <% '表示件数補正' %>
    apRecordCntDetailLayer++;
    
    <% '上限処理' %>
    if (($("#detailLayer_RecordCnt").val() - 0 + 10) <= apRecordCntDetailLayer) {
        $("#imgDetailLayer_AddRow").hide();
        $("#idDetailLayer_AddRowLimit").show();
    }
    
    apModifiedDetailLayer = true;
}
<%'
'************************************************************************
'*  JS関数名    : asDetailLayer_Insert
'*  機能概要    : 登録処理（詳細入力レイヤ）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'************************************************************************
%>
function asDetailLayer_Insert() {
    var $xObj;
    for (var xIdx = 0; xIdx < apRecordCntDetailLayer ; xIdx++) {
        <%'発注量：数値チェック(7,?)・マイナスチェック・発注量制限チェック '%>
        $xObj = $("#detailLayer_curHacchuAmount_" + xIdx);
        if ($xObj.val() != "") {
            if (!cfValidateIsNumeric2_jQueryObj($xObj, 7, apdetailLayer_DecimalHacchu)) {
                return;
            }
            if (!cfValidateMinus_jQueryObj($xObj)) {
                return;
            }
            if (apdetailLayer_LimitAmount > 0) {
                if ($xObj.val() > apdetailLayer_LimitAmount) {
                    alert(apdetailLayer_LimitAmount + "以内で入力してください。");
                    $xObj.focus();
                    return;
                }
            }
            <%'金額：7桁チェック '%>
            if (($xObj.val() * apdetailLayer_HacchuTanka) > 9999999) {
                alert("規定以上の数値を入力しています");
                $xObj.focus();
                return false;
            }
        }
        <%'食種：禁則チェック・カンマチェック・全角文字数チェック(30)'%>
        $xObj = $("#detailLayer_strEatingKind_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        cfValidateComma_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
            return false;
        }
        <%'料理名：禁則チェック・カンマチェック・全角文字数チェック(60)'%>
        $xObj = $("#detailLayer_strMenuName_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        cfValidateComma_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 60)) {
            return false;
        }
        <%'業者指示：禁則チェック・カンマチェック・全角文字数チェック(40)'%>
        $xObj = $("#detailLayer_strInstruction_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        cfValidateComma_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 40)) {
            return false;
        }
    }
    if (!confirm(MSG_COMF002)) {
        return false;
    }
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apDetailParameter.getDataMap();
    xDataMap["strShokuzaiCd"] = $("#detailLayer_ShokuzaiCd").val();
    xDataMap["strSourceId"] = "asDetailLayer_Insert";
    xDataMap["lngRecordCnt"] = apRecordCntDetailLayer;
    asDebugShowMap(xDataMap, "asDetailLayer_Insert");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divDetailLayerMain"
        ,name       : "asDetailLayer_Insert"
        ,url        : "../thf430/kensakuLoad_detailLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            switch ($("#detailLayer_Result").val() - 0) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                cfConfirmClosePopup = function() {return true};
                cfClosePopup();
                <%' 親画面再表示 '%>
                var xlngMeisaiDisplayCount = $("#lngMeisaiDisplayCount").val() - 0;
                var xlngRcdNumber = $("#lngRcdNumber").val() - xlngMeisaiDisplayCount;
                asReDisplay_MeisaiSearchSub(xlngMeisaiDisplayCount, 1, xlngRcdNumber, "asDetailLayer_Insert");
                break;
            case <% cwStr(G_CON_RESULT_CODE_DUPLICATE) %>:
                <%' 重複エラーによる再表示 '%>
                afAjaxWaitHide();
                alert("<% Response.Write afGetMessage(G_CON_RESULT_CODE_DUPLICATE) %>");
                break;
            default:
                <%' エラー画面表示 '%>
                afAjaxWaitHide();
                break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR){
            afAjaxWaitHide();
            cfClosePopup();
            asMeisaiSearch_error(responseText, textStatus, jqXHR);
        }
    });
}


// -->
</script>
<%
End Sub
%>
