<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If Not apblnIsTenpo Then
        '業態セレクトボックス・検索レイヤを使用
        Call csIncludeGyotaiSelectHeader_Param("arrMultiGyotai", agblnDebugMode)
        Call csIncludeGyotaiSearchHeader_Param(False, agblnDebugMode)
        Call csIncludeGyotaiSearchHeader_Param(True, agblnDebugMode)
    
        '店舗セレクトボックス・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("arrMultiTenpo", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(False, agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
    End If

    'メニューグループセレクトボックスを利用
    Call csIncludeMenuGroupSelectHeader_Param("strMenuGroup", agblnDebugMode)

    'メニュー部門セレクトボックスを利用
    Call csIncludeMenuBumonSelectHeader_Param("strMenuBumon", agblnDebugMode)

    'メニュー分類セレクトボックスを利用（1,2）
    Call csIncludeMenuBunruiSelectHeader_Param("strMenuBunrui1", 1, agblnDebugMode)
    Call csIncludeMenuBunruiSelectHeader_Param("strMenuBunrui2", 2, agblnDebugMode)

    '食材分類セレクトボックス・検索レイヤを使用
    Call csIncludeShokuzaiDaiChuBunruiSelectHeader_Param("arrMultiDaiChuBunrui",agblnDebugMode)
    Call csIncludeShokuzaiDaiChuBunruiSearchHeader_Param(False, agblnDebugMode)

    If Not apblnIsTenpo Then
        '食材検索レイヤを使用
        Call csIncludeKigyoShokuzaiSearchHeader_Param(False, agblnDebugMode)
    End If



%>

<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
<%'ParameterObj'%>
var apKensakuParameter;
var apMeisaiParameter;
<%'レシピ食材情報検索フラグ'%>
var apblnSearchRecipeShokuzaiCodeFlg;
var apblnSearchRecipeShokuzaiNameFlg;
<%'DateObj'%>
var apLatestUpdateDateFrom;
var apLatestUpdateDateTo;
var apKijunDate;
<%'タイマー'%>
var apResizeTimer;
var apScrollTimer;
<%'編集フラグ'%>
var apblnModified;
<%'ウィンドウオブジェクト'%>
var apWindowTCF090;
var apWindowTCF100;
var apWindowTCF110;
<%'レイヤ表示フラグフラグ'%>
var apblnDisplayWatchTCP130Layer;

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
    apKensakuParameter.addCookieDef("lngChouriKouteiKubun");
    apKensakuParameter.addCookieDef("blnIsDisplay_CreateStatus");
    apKensakuParameter.addCookieDef("blnIsDisplay_OpenTCF090Buttons");
    apKensakuParameter.addCookieDef("blnIsDisplay_KoukaiStatus");
    apKensakuParameter.addCookieDef("blnIsDisplay_KoukaiSetteiButtons");
    apKensakuParameter.addCookieDef("blnIsDisplay_OpenTCR120Button");
    apKensakuParameter.addCookieDef("blnIsDisplay_OpenTCF100Button");
    apKensakuParameter.addCookieDef("blnIsDisplay_UpdateDatetime");
    apKensakuParameter.addCookieDef("blnIsDisplay_LatestKoukaiDatetime");
    apKensakuParameter.addCookieDef("blnIsDisplay_MenuNewOldKubun");
    apKensakuParameter.addCookieDef("blnIsDisplay_StartDate");
    apKensakuParameter.addCookieDef("blnIsDisplay_SelectedLayout");
    apKensakuParameter.addCookieDef("lngMenuCodeShiteiMethod");
    apKensakuParameter.addCookieDef("lngHanseihinCodeShiteiMethod");
    apKensakuParameter.addCookieDef("lngShokuzaiCodeShiteiMethod");
    apKensakuParameter.addCookieDef("lngZeihyojiKubun");

    apMeisaiParameter = cfCreateParameterObj();

    <%'DateObj取得'%>
    apLatestUpdateDateFrom = cfCreateDateObj("dateLatestUpdateDateFrom", "<%cwStr(cfIIf(apblnIsTenpo, "最終公開日From", "最終更新日From"))%>");
    apLatestUpdateDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apLatestUpdateDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apLatestUpdateDateTo = cfCreateDateObj("dateLatestUpdateDateTo", "<%cwStr(cfIIf(apblnIsTenpo, "最終公開日To", "最終更新日To"))%>");
    apLatestUpdateDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apLatestUpdateDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apKijunDate = cfCreateDateObj("dateKijunDate", "基準日");
    apKijunDate.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apKijunDate.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    
    <%
    '---------------------------------------------------'
    ' ウィンドウリサイズイベントに処理をバインド        '
    '---------------------------------------------------'
    %>
    $(window).resize(function() {
        if (apResizeTimer !== false) {
            clearTimeout(apResizeTimer);
        }
        apResizeTimer = setTimeout(function() {
            <%'コマンド部の横幅調整 '%>
            csSetCommandWidth();
        }, 200);
    });
    
    <%
    '---------------------------------------------------'
    ' スクロールに処理をバインド（明細の列固定）        '
    '---------------------------------------------------'
    %>
    $(window).scroll(asOnScroll);
    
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
            if (apblnModified) {
                if (!confirm(MSG_COMF010)) {
                    break;
                }
            }
            apblnModified = false;
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgChangeLayoutAll":    <%'『レイアウト一括変更』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'レイヤ表示 '%>
            asOpen_ChangeLayoutAllLayer();
            break;
        case "imgCopyChoriKouteihyo":    <%'『調理工程表の複写』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'レイヤ表示 '%>
            asOpen_CopyChoriKouteihyoAllLayer();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgLatestUpdateDateFrom_Calender":  <%' 『最終更新日From』（カレンダー） '%>
            asPopupCalender(this, apLatestUpdateDateFrom);
            break;
        case "imgLatestUpdateDateTo_Calender":  <%' 『最終更新日To』（カレンダー） '%>
            asPopupCalender(this, apLatestUpdateDateTo);
            break;
        case "imgKijunDate_Calender":  <%' 『基準日』（カレンダー） '%>
            asPopupCalender(this, apKijunDate);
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
    
    <%
    '---------------------------------------------------'
    ' ページ移動時確認関数の上書き                      '
    '---------------------------------------------------'
    %>
    cfConfirmForPageClosing = function() {
        if (apblnModified) {
            if (!confirm(MSG_COMF010)) {
                return false;
            }
        }
        return true;
    };
    
    <%
    '---------------------------------------------------'
    ' レイヤを閉じる確認関数の上書き                    '
    '---------------------------------------------------'
    %>
    cfConfirmClosePopup = function() {
        <%'レイアウト一括変更画面用 '%>
        if (apblnChangeLayoutAllLayerModified) {
            if (!confirm("変更処理が行われていませんが、終了してよろしいですか？")) {
                return false;
            }
            apblnChangeLayoutAllLayerModified = false;
        } else if (apblnModified_CopyChoriKouteihyoAllLayer) {
            if (!confirm("調理工程表の複写画面を終了してよろしいですか？")) {
                return false;
            }
            apblnModified_CopyChoriKouteihyoAllLayer = false;
        } else if (apblnModified_CopyChoriKouteihyoLayer) {
            if (!confirm("複写先を選択していませんが、このまま終了してよろしいですか？")) {
                return false;
            }
            apblnModified_CopyChoriKouteihyoLayer = false;
        } else if (apblnDisplayWatchTCP130Layer) {
            <%'現在の表示中ページを再表示する・その後レイヤを閉じる'%>
            asReDisplay_ByWatchTCP130Layer();
            return false;
        }
        return true;
    };
    
    <%
    '---------------------------------------------------'
    ' 編集フラグの有効可                                '
    '---------------------------------------------------'
    %>
    $(document).on("change", "#divResult_MeisaiSearch input, #divResult_MeisaiSearch select", function(){
        apblnModified = true;
    });
    
    
    <%
    '---------------------------------------------------'
    ' その他画面固有                                    '
    '---------------------------------------------------'
    %>
    <%'調理工程表検索対象%>
    $(document).on("click", "input[name=lngKouteihyoSearchTarget]", asChangeKouteihyoSearchTarget);
    <%'検索対象（調理工程区分）%>
    $(document).on("click", "input[name=lngChouriKouteiKubun]", asChangeChouriKouteiKubun);
    <%'コード・指定方法 '%>
    $(document).on("click", "#idMenuCodeShiteiMethod input[name=lngMenuCodeShiteiMethod]", function(){asChangeKensakuJoukenCodeShiteiMethod("MenuCode")});
    $(document).on("click", "#idHanseihinCodeShiteiMethod input[name=lngHanseihinCodeShiteiMethod]", function(){asChangeKensakuJoukenCodeShiteiMethod("HanseihinCode")});
    $(document).on("click", "#idShokuzaiCodeShiteiMethod input[name=lngShokuzaiCodeShiteiMethod]", function(){asChangeKensakuJoukenCodeShiteiMethod("ShokuzaiCode")});

    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateLatestUpdateDateFrom_Y, #dateLatestUpdateDateFrom_M, #dateLatestUpdateDateFrom_D", apLatestUpdateDateFrom.setWeekName);
    $(document).on("change", "#dateLatestUpdateDateTo_Y, #dateLatestUpdateDateTo_M, #dateLatestUpdateDateTo_D", apLatestUpdateDateTo.setWeekName);
    $(document).on("change", "#dateKijunDate_Y, #dateKijunDate_M, #dateKijunDate_D", <%cwStr(cfIIf(apblnIsTenpo, "apKijunDate.setWeekName", "asOnChangeKijunDate"))%>);
    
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
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    <%If apblnIsTenpo Then  '※店舗ログイン時にクッキーの影響で業態メニューが選択されないようにする。（配送部門の場合は半製品固定のためクッキー値は読み込まない）'%>
        <%If Not apblnIsHaisouBumon Then%>
            if(csLoadCookie("lngChouriKouteiKubun", <% cwStr(aplngChouriKouteiKubun) %>) == <% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>){
                $("input[name='lngChouriKouteiKubun']").val([<% cwStr(aplngChouriKouteiKubun) %>]);
            }else{
                $("input[name='lngChouriKouteiKubun']").val([csLoadCookie("lngChouriKouteiKubun", <% cwStr(aplngChouriKouteiKubun) %>)]);
            }
        <%End If%>
    <%Else%>
        $("input[name='lngChouriKouteiKubun']").val([csLoadCookie("lngChouriKouteiKubun", <% cwStr(aplngChouriKouteiKubun) %>)]);
    <%End If%>
    $("#blnIsDisplay_CreateStatus").prop("checked", (csLoadCookie("blnIsDisplay_CreateStatus", "1") == "1"));
    $("#blnIsDisplay_OpenTCF090Buttons").prop("checked", (csLoadCookie("blnIsDisplay_OpenTCF090Buttons", "1") == "1"));
    $("#blnIsDisplay_KoukaiStatus").prop("checked", (csLoadCookie("blnIsDisplay_KoukaiStatus", "1") == "1"));
    $("#blnIsDisplay_KoukaiSetteiButtons").prop("checked", (csLoadCookie("blnIsDisplay_KoukaiSetteiButtons", "1") == "1"));
    $("#blnIsDisplay_OpenTCR120Button").prop("checked", (csLoadCookie("blnIsDisplay_OpenTCR120Button", "1") == "1"));
    $("#blnIsDisplay_OpenTCF100Button").prop("checked", (csLoadCookie("blnIsDisplay_OpenTCF100Button", "1") == "1"));
    $("#blnIsDisplay_UpdateDatetime").prop("checked", (csLoadCookie("blnIsDisplay_UpdateDatetime", "1") == "1"));
    $("#blnIsDisplay_LatestKoukaiDatetime").prop("checked", (csLoadCookie("blnIsDisplay_LatestKoukaiDatetime", "1") == "1"));
    $("#blnIsDisplay_MenuNewOldKubun").prop("checked", (csLoadCookie("blnIsDisplay_MenuNewOldKubun", "1") == "1"));
    $("#blnIsDisplay_StartDate").prop("checked", (csLoadCookie("blnIsDisplay_StartDate", "1") == "1"));
    $("#blnIsDisplay_SelectedLayout").prop("checked", (csLoadCookie("blnIsDisplay_SelectedLayout", "1") == "1"));
    $("input[name='lngMenuCodeShiteiMethod']").val([csLoadCookie("lngMenuCodeShiteiMethod", <% cwStr(aplngMenuCodeShiteiMethod) %>)]);
    $("input[name='lngHanseihinCodeShiteiMethod']").val([csLoadCookie("lngHanseihinCodeShiteiMethod", <% cwStr(aplngHanseihinCodeShiteiMethod) %>)]);
    $("input[name='lngShokuzaiCodeShiteiMethod']").val([csLoadCookie("lngShokuzaiCodeShiteiMethod", <% cwStr(aplngShokuzaiCodeShiteiMethod) %>)]);
    $("input[name='lngZeihyojiKubun']").val([csLoadCookie("lngZeihyojiKubun", <% cwStr(aplngZeihyojiKubun) %>)]);
    
    <%'表示制御 '%>
    asChangeKouteihyoSearchTarget();
    asChangeChouriKouteiKubun();
    asChangeKensakuJoukenCodeShiteiMethod("MenuCode");
    asChangeKensakuJoukenCodeShiteiMethod("HanseihinCode");
    asChangeKensakuJoukenCodeShiteiMethod("ShokuzaiCode");
    apLatestUpdateDateFrom.setWeekName();
    apLatestUpdateDateTo.setWeekName();
    apKijunDate.setWeekName();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        <%If Not apblnIsTenpo And cfEqDeviceType(G_CON_DEVICE_PC) Then  '本部ログインかつPC使用時のみ表示' %>
            $("img[name=imgChangeLayoutAll]").show();
            $("img[name=imgCopyChoriKouteihyo]").show();
        <%End If%>
        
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
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function afValidateInput(){
    var $xObj;
    var $xObj2;
    var xMethod;


    <%If Not apblnIsTenpo Then %>
    <%'■調理工程表検索対象（作成済みチェックボックス）：必須チェック'%>
        if($("input[name=lngKouteihyoSearchTarget]:checked").val() == "<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED) %>"){
            if($("#divKensaku input.chkCreatedStatus:checked").size() ==0){
                alert("作成済みの検索対象を1つ以上選択してください。");
                return false;
            }
        }
    <%End If%>
    <%'■最終更新日：日付妥当性チェック・大小比較チェック'%>
    var $xFromY = $("#dateLatestUpdateDateFrom_Y");
    var $xFromM = $("#dateLatestUpdateDateFrom_M");
    var $xFromD = $("#dateLatestUpdateDateFrom_D");
    var $xToY = $("#dateLatestUpdateDateTo_Y");
    var $xToM = $("#dateLatestUpdateDateTo_M");
    var $xToD = $("#dateLatestUpdateDateTo_D");
    if ($xFromY.val() != "" || $xFromM.val() != "" || $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
    }
    if ($xToY.val() != "" || $xToM.val() != "" || $xToD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
            return false;
        }
        if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
            if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
                return false;
            }
        }
    }

    <%If Not apblnIsTenpo Then %>
    <%'■明細部表示項目選択：必須チェック'%>
        if($("#divKensaku input.chkMeisaiDisplayColumn:checked").size() ==0){
            alert("明細部表示項目選択を1つ以上選択してください。");
            return false;
        }
    <%End If%>

    var xChouriKouteiKubun = $("input[name=lngChouriKouteiKubun]:checked").val();
    switch (xChouriKouteiKubun) {
    case "<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>":
        <%'検索対象：業態メニュー'%>
        <%If Not apblnIsTenpo Then %>
        <%'■業態セレクト：必須チェック'%>
            $xObj = $("#arrMultiGyotai");
            if ($xObj.val() == null) {
                alert("業態を選択してください。");
                csFocus($xObj);
                return false;
            }
        <%End If%>
        break;
    case "<% cwStr(P_CON_CHOURI_KBN_TENPO) %>":
        <%'検索対象：店舗メニュー'%>
        <%'■店舗セレクト：必須チェック'%>
        <%If Not apblnIsTenpo Then %>
            $xObj = $("#arrMultiTenpo");
            if ($xObj.val() == null) {
                alert("店舗を選択してください。");
                csFocus($xObj);
                return false;
            }
        <%End If%>
        break;
    case "<% cwStr(P_CON_CHOURI_KBN_HANSEIHIN) %>":
        <%'検索対象：半製品'%>
        $xObj = $("#arrMultiDaiChuBunrui");
        if ($xObj.val() == null) {
            alert("食材大分類【中分類】を選択してください。");
            csFocus($xObj);
            return false;
        }
        break;
    }
    switch (xChouriKouteiKubun) {
    case "<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>":
    case "<% cwStr(P_CON_CHOURI_KBN_TENPO) %>":
        <%'検索対象：業態メニュー、店舗メニュー'%>
        <%'■メニューグループセレクト：必須チェック'%>
        $xObj = $("#strMenuGroup");
        if ($xObj.val() == null) {
            alert("メニューグループを選択してください。");
            csFocus($xObj);
            return false;
        }
        <%'■メニュー部門セレクト：必須チェック'%>
        $xObj = $("#strMenuBumon");
        if ($xObj.val() == null) {
            alert("メニュー部門を選択してください。");
            csFocus($xObj);
            return false;
        }
        <%'■メニュー分類１：必須チェック'%>
        $xObj = $("#strMenuBunrui1");
        if ($xObj.val() == null) {
            alert("メニュー分類１を選択してください。");
            csFocus($xObj);
            return false;
        }
        <%'■メニュー分類２：必須チェック'%>
        $xObj = $("#strMenuBunrui2");
        if ($xObj.val() == null) {
            alert("メニュー分類２を選択してください。");
            csFocus($xObj);
            return false;
        }
        <%'■メニューコード：食材コードチェック・半角文字数チェック(14)・大小比較チェック '%>
        xMethod = $("#idMenuCodeShiteiMethod input[name=lngMenuCodeShiteiMethod]:checked").val();
        switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            $xObj = $("#strMenuCodeFrom");
            $xObj2 = $("#strMenuCodeTo");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj, 14)) {
                return false;
            }
            if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
                cfValidateSQL_jQueryObj($xObj2);
                if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 14)) {
                    return false;
                }
                if ($xObj.val() != "" && $xObj2.val() != "") {
                    if ($xObj.val() > $xObj2.val()) {
                        alert("コードの範囲指定が誤っています。");
                        $xObj.focus();
                        return false;
                    }
                }
            } else {
                $xObj2.val("");
            }
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            $xObj = $("#strMenuCode");
            $xObj2 = $("#strMenuCodeTemp");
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
                    if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
                        csFocus($xObj);
                        return false;
                    }
                    if (!cfValidateHankakuLength_jQueryObj($xObj2, 14)) {
                        $xObj.focus();
                        return false;
                    }
                } else {
                    xArray.splice(xIdx, 1);
                }
            }
            if (xArray.length > <% cwStr(P_CON_MAX_CODE_MULTIPLE) %>) {
                alert("<% cwStr(P_CON_MAX_CODE_MULTIPLE) %>件まで指定可能です。");
                $xObj.focus();
                return false;
            }
            $xObj.val(xArray.join("\n"));
            break;
        }
        <%'■ﾒﾆｭｰ名称：禁則チェック・全角文字数チェック(50) '%>
        $xObj = $("#strMenuName");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            return false;
        }
        
        break;
    case "<% cwStr(P_CON_CHOURI_KBN_HANSEIHIN) %>":
        <%'検索対象：半製品'%>
        <%'■半製品コード：食材コードチェック・半角文字数チェック(13)・大小比較チェック '%>
        xMethod = $("#idHanseihinCodeShiteiMethod input[name=lngHanseihinCodeShiteiMethod]:checked").val();
        switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            $xObj = $("#strHanseihinCodeFrom");
            $xObj2 = $("#strHanseihinCodeTo");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
                return false;
            }
            if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
                cfValidateSQL_jQueryObj($xObj2);
                if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
                    return false;
                }
                if ($xObj.val() != "" && $xObj2.val() != "") {
                    if ($xObj.val() > $xObj2.val()) {
                        alert("コードの範囲指定が誤っています。");
                        $xObj.focus();
                        return false;
                    }
                }
            } else {
                $xObj2.val("");
            }
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            $xObj = $("#strHanseihinCode");
            $xObj2 = $("#strHanseihinCodeTemp");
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
                    if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
                        csFocus($xObj);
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
                alert("<% cwStr(P_CON_MAX_CODE_MULTIPLE) %>件まで指定可能です。");
                $xObj.focus();
                return false;
            }
            $xObj.val(xArray.join("\n"));
            break;
        }
        <%'■半製品名称：禁則チェック・全角文字数チェック(50) '%>
        $xObj = $("#strHanseihinName");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            return false;
        }
        break;
    }
    <%'■基準日：日付妥当性チェック'%>
    var $xDateY = $("#dateKijunDate_Y");
    var $xDateM = $("#dateKijunDate_M");
    var $xDateD = $("#dateKijunDate_D");
    if ($xDateY.val() != "" || $xDateM.val() != "" || $xDateD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xDateY, $xDateM, $xDateD)) {
            return false;
        }
    }
    <%'■基準日時点の取扱：必須チェック'%>
    if($("#divKensaku input.chkUsingKijunDate:checked").size() ==0){
        alert("基準日時点の取扱いを1つ以上選択してください。");
        return false;
    }
    <%If Not apblnIsTenpo Then %>
        apblnSearchRecipeShokuzaiCodeFlg = false;
        apblnSearchRecipeShokuzaiNameFlg = false;
        
        <%'■食材指定検索：選択有無の確認'%>
        $xObj = $("#strKigyoShokuzaiCd");
        if ($xObj.val() != ""){
            apblnSearchRecipeShokuzaiCodeFlg = true;
        }

        <%'■食材コード：食材コードチェック・半角文字数チェック(13)・大小比較チェック・入力有無の確認 '%>
        xMethod = $("#idShokuzaiCodeShiteiMethod input[name=lngShokuzaiCodeShiteiMethod]:checked").val();
        switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            $xObj = $("#strShokuzaiCodeFrom");
            $xObj2 = $("#strShokuzaiCodeTo");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"",true)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
                return false;
            }
            if ($xObj.val() != ""){
                apblnSearchRecipeShokuzaiCodeFlg = true;
            }
            if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
                cfValidateSQL_jQueryObj($xObj2);
                if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
                    return false;
                }
                if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
                    return false;
                }
                if ($xObj.val() != "" && $xObj2.val() != "") {
                    if ($xObj.val() > $xObj2.val()) {
                        alert("コードの範囲指定が誤っています。");
                        $xObj.focus();
                        return false;
                    }
                }
                if ($xObj2.val() != ""){
                    apblnSearchRecipeShokuzaiCodeFlg = true;
                }
            } else {
                $xObj2.val("");
            }
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            $xObj = $("#strShokuzaiCode");
            $xObj2 = $("#strShokuzaiCodeTemp");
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
                    if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"",true)) {
                        csFocus($xObj);
                        return false;
                    }
                    if (!cfValidateHankakuLength_jQueryObj($xObj2, 13)) {
                        $xObj.focus();
                        return false;
                    }
                    apblnSearchRecipeShokuzaiCodeFlg = true;
                } else {
                    xArray.splice(xIdx, 1);
                }
            }
            if (xArray.length > <% cwStr(P_CON_MAX_CODE_MULTIPLE) %>) {
                alert("<% cwStr(P_CON_MAX_CODE_MULTIPLE) %>件まで指定可能です。");
                $xObj.focus();
                return false;
            }
            $xObj.val(xArray.join("\n"));
            break;
        }
        
        <%'■食材名称：禁則チェック・全角文字数チェック(50)・入力有無の確認 '%>
        $xObj = $("#strShokuzaiName");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            return false;
        }
        if ($xObj.val() != ""){
            apblnSearchRecipeShokuzaiNameFlg = true;
        }
    
        <%'■検索ワード：禁則チェック・全角文字数チェック(50)'%>
        $xObj = $("#strSearchKeyWord");
        $xObj2 = $("#strSearchKeyWordTemp");

        cfValidateSQL_jQueryObj($xObj);
        <%'空白削除・配列に分解'%>
        var xArray = $xObj.val().replace(/ |　/g, "\n").split(/\r\n|\r|\n/);
        xArray = _.filter(xArray, function(str) {return (str != "")});
        $xObj.val(xArray.join("\n"));
        for (var xIdx in xArray) {
            var xTempValue = xArray[xIdx].trim();
            if (xTempValue != "") {
                $xObj2.val(xTempValue);
                if (!cfValidateZenkakuLength_jQueryObj($xObj2, 50)) {
                    $xObj.focus();
                    return false;
                }
            } else {
                xArray.splice(xIdx, 1);
            }
        }
        <%'半角ｽﾍﾟｰｽ区切りで返す'%>
        $xObj.val(xArray.join(" "));
        
        if (apblnSearchRecipeShokuzaiCodeFlg ||apblnSearchRecipeShokuzaiNameFlg ){
            if(!confirm('メニュー/半製品ごとのレシピ情報を生成するため、時間を要す場合があります。\n検索実行してよろしいですか？')){
                return false;
            }
        }

    <%End If %>
    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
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
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchLayer").attr("title",(vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("alt",  (vFlg ? "検索条件を閉じる" : "検索条件を開く"))
                           .attr("src",  (vFlg ? P_CON_IMG_BTN_CLOSE_SEARCH_LAYER : P_CON_IMG_BTN_OPEN_SEARCH_LAYER));
    <%'明細固定列の位置調整'%>
    asAdjustMaskLeft();
}
<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuJoukenCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : vobj_Name：対象のオブジェクト判断用
'*  備考        : メニューコード、半製品コード、食材コードの入力部表示制御
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function asChangeKensakuJoukenCodeShiteiMethod(vobj_Name) {

    <%'対象となるObjectを指定%>
    var $xObj_CodeFrom = $("#str" + vobj_Name + "From");
    var $xObj_CodeTo = $("#str" + vobj_Name + "To");
    var $xObj_CodeArea = $("#str" + vobj_Name);
    var $xObj_divText = $("#id" + vobj_Name + "Text");
    var $xObj_divTextArea = $("#id" + vobj_Name + "TextArea");

    <%'選択値の取得%>
    var xCodeShiteiMethod = $("input[name=lng"+vobj_Name+"ShiteiMethod]:checked").val();


    switch (xCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $xObj_CodeFrom.prop("disabled", false).removeClass("txtDisabled");
        $xObj_CodeTo.prop("disabled", true).addClass("txtDisabled");
        $xObj_CodeArea.prop("disabled", true).addClass("txtDisabled");
        $xObj_divTextArea.hide();
        $xObj_divText.show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $xObj_CodeFrom.prop("disabled", true).addClass("txtDisabled");
        $xObj_CodeTo.prop("disabled", true).addClass("txtDisabled");
        $xObj_CodeArea.prop("disabled", false).removeClass("txtDisabled");
        $xObj_divText.hide();
        $xObj_divTextArea.show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $xObj_CodeFrom.prop("disabled", false).removeClass("txtDisabled");
        $xObj_CodeTo.prop("disabled", false).removeClass("txtDisabled");
        $xObj_CodeArea.prop("disabled", true).addClass("txtDisabled");
        $xObj_divTextArea.hide();
        $xObj_divText.show();
        break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asPopupCalender
'*  機能概要    : 座標を調整してのカレンダーの表示
'*  引数        : vObj：カレンダーイメージのオブジェクト
'*              : vDate：対象の日付オブジェクト
'*  備考        : 本部ログイン時・基準日カレンダの場合CallBack関数の変更も行う
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function asPopupCalender(vObj, vDate){
    var xPosition = $(vObj).offset();
    vDate.top  = xPosition.top - 100 ;
    vDate.left = xPosition.left - 200 ;
    <%If apblnIsTenpo Then%>
        vDate.showCalendar();
    <%Else%>
        if (vObj.name =="imgKijunDate_Calender"){
            csSetCalender(vDate.idYear, vDate.idMonth, vDate.idDay, vDate.name, vDate.defaultDate, asOnChangeKijunDate, vDate.minYear, vDate.maxYear, vDate.top, vDate.left);
        }else{
            vDate.showCalendar();
        }
    <%End If%>
}
<%'
'************************************************************************
'*  JS関数名    : asOnChangeKijunDate
'*  機能概要    : 基準日変更時の処理
'*  引数        : 無し
'*  備考        : 本部ログイン時のみ使用
'*              : 曜日の取得に加えて、企業食材検索レイヤーの基準日にセットする
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function asOnChangeKijunDate(){

    <%'曜日の取得'%>
    apKijunDate.setWeekName();
    <%'企業食材検索レイヤーの基準日にセットする'%>
    $(".KigyoShokuzaiSearchAreaOpener_Param").children(".BaseDate").val(cfGetDateByKey("dateKijunDate"));
    
}

<%'
'************************************************************************
'*  JS関数名    : asChangeKouteihyoSearchTarget
'*  機能概要    : 調理工程表検索対象変更時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function asChangeKouteihyoSearchTarget() {
    var xKouteihyoSearchTarget = $("input[name=lngKouteihyoSearchTarget]:checked").val();
    switch (xKouteihyoSearchTarget) {
    case "<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALL) %>":
        <%'調理工程表検索対象：全て⇒「未作成」「作成済み」配下の要素を非活性化%>
        $("input[name=lngNotCreated_TemporarySaveKubun]").prop("disabled", true);
        $(".chkCreatedStatus").prop("disabled", true);
        break;
    case "<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED) %>":
        <%'調理工程表検索対象：未作成⇒「未作成」配下の要素を活性化%>
        $("input[name=lngNotCreated_TemporarySaveKubun]").prop("disabled", false);
        $(".chkCreatedStatus").prop("disabled", true);
        break;
    case "<% cwStr(P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED) %>":
        <%'調理工程表検索対象：作成済み⇒「作成済み」配下の要素を活性化%>
        $("input[name=lngNotCreated_TemporarySaveKubun]").prop("disabled", true);
        $(".chkCreatedStatus").prop("disabled", false);
        break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeChouriKouteiKubun
'*  機能概要    : 検索対象（調理工程区分）変更時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function asChangeChouriKouteiKubun() {
    var xChouriKouteiKubun = $("input[name=lngChouriKouteiKubun]:checked").val();
    switch (xChouriKouteiKubun) {
        case "<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>":
            <%'検索対象：業態メニュー%>
            $(".cell_MenuSearchJouken_Gyotai").show();
            $(".cell_MenuSearchJouken_Tenpo").hide();
            $(".cell_MenuSearchJouken").show();
            $(".cell_HanseihinSearchJouken").hide();
            $("#idSearchCriteriaCategoryOfShokuzai").text("特定の食材を含むメニューを検索");
            break;
        case "<% cwStr(P_CON_CHOURI_KBN_TENPO) %>":
            <%'検索対象：店舗メニュー%>
            $(".cell_MenuSearchJouken_Gyotai").hide();
            $(".cell_MenuSearchJouken_Tenpo").show();
            $(".cell_MenuSearchJouken").show();
            $(".cell_HanseihinSearchJouken").hide();
            $("#idSearchCriteriaCategoryOfShokuzai").text("特定の食材を含むメニューを検索");
            break;
        case "<% cwStr(P_CON_CHOURI_KBN_HANSEIHIN) %>":
            <%'検索対象：半製品%>
            $(".cell_MenuSearchJouken_Gyotai").hide();
            $(".cell_MenuSearchJouken_Tenpo").hide();
            $(".cell_MenuSearchJouken").hide();
            $(".cell_HanseihinSearchJouken").show();
            $("#idSearchCriteriaCategoryOfShokuzai").text("特定の食材を含む半製品を検索");
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asClearShiteiShokuzai
'*  機能概要    : 食材指定の「クリア」ボタン押下処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function asClearShiteiShokuzai() {
    $("#strKigyoShokuzaiLabel").text("");
    $("#strKigyoShokuzaiCd").val("");
}

<%
'************************************************************************
'*  JS関数名    : asjGetMultipleValue
'*  機能概要    : ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽからの選択値取得
'*  引数        : $vObj : セレクトボックスオブジェクト
'*  備考        : 選択値に「全ての〇〇」（選択無し）を含む場合は「選択無し」として扱う
'*              : ※セレクトボックスの選択値自体は変更しない
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function asjGetMultipleValue($vObj){

    var jValueTxt = '';
    
    var jTemp = "," + $vObj.val();
    if ((jTemp.indexOf(",0,") >= 0)||(jTemp.indexOf("null") >= 0)) {
        jTemp = "0";
    } else {
        jTemp = jTemp.substring(1);
    }
    
    jValueTxt = jTemp;

    return jValueTxt;
	
}
<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
function asMeisaiSearch() {
    var xSelGyotai;
    var xSelTenpo;
    var xSelMenuGroup;
    var xSelMenuBumon;
    var xSelMenuBunrui1;
    var xSelMenuBunrui2;
    var xSelDaiChuBunrui;
    var xarrSeachKeyWord = [];
    
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' セレクトボックスの値を取得 '%>
    <%If Not apblnIstenpo Then%>
        var xChouriKouteiKubun = $("input[name=lngChouriKouteiKubun]:checked").val();
        <%'業態セレクト'%>
        if (xChouriKouteiKubun == "<% cwStr(P_CON_CHOURI_KBN_GYOTAI) %>"){
            xSelGyotai = asjGetMultipleValue($("#arrMultiGyotai"));
        }else{
            <%'調理工程区分:業態メニュー以外の場合は「選択無し」とみなす'%>
            xSelGyotai = "0";
        }

        <%'店舗セレクト'%>
        if (xChouriKouteiKubun == "<% cwStr(P_CON_CHOURI_KBN_TENPO) %>"){
            xSelTenpo = asjGetMultipleValue($("#arrMultiTenpo"));
            
        }else{
            <%'調理工程区分:店舗メニュー以外の場合は「選択無し」とみなす'%>
            xSelTenpo = "0";
        }
    <%End If %>
    <%'メニューグループセレクト'%>
    xSelMenuGroup = asjGetMultipleValue($("#strMenuGroup"));

    <%'メニュー部門セレクト'%>
    xSelMenuBumon = asjGetMultipleValue($("#strMenuBumon"));

    <%'メニュー分類1セレクト'%>
    xSelMenuBunrui1 = asjGetMultipleValue($("#strMenuBunrui1"));

    <%'メニュー分類2セレクト'%>
    xSelMenuBunrui2 = asjGetMultipleValue($("#strMenuBunrui2"));

    <%'食材大中分類セレクト'%>
    xSelDaiChuBunrui = asjGetMultipleValue($("#arrMultiDaiChuBunrui"));

    <%' 検索ワードの値を取得 '%>
    <%If Not apblnIsTenpo Then %>
        xarrSeachKeyWord = $("#strSearchKeyWord").val().split(" ");
    <%End If %>

    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["arrMultiGyotai"] = xSelGyotai;
    xDataMap["arrMultiTenpo"] = xSelTenpo;
    xDataMap["strMenuGroup"] = xSelMenuGroup;
    xDataMap["strMenuBumon"] = xSelMenuBumon;
    xDataMap["strMenuBunrui1"] = xSelMenuBunrui1;
    xDataMap["strMenuBunrui2"] = xSelMenuBunrui2;
    xDataMap["arrMultiDaiChuBunrui"] = xSelDaiChuBunrui;
    <%If Not apblnIsTenpo Then %>
        xDataMap["blnSearchRecipeShokuzaiCodeFlg"] = (apblnSearchRecipeShokuzaiCodeFlg)? 1:0;
        xDataMap["blnSearchRecipeShokuzaiNameFlg"] = (apblnSearchRecipeShokuzaiNameFlg)? 1:0;
        xDataMap["strSearchKeyWord"] = afAjaxSearch_EscapeSJIS(xarrSeachKeyWord.join(","));
    <%End If %>

    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,url        : "../tcf080/kensakuLoad_meisai.asp"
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
        
        <%'明細固定列の位置調整（※即実行するとなぜか位置ずれを起こすケースがあるので100ms～2000ms後実行）'%>
        setTimeout(asAdjustMaskLeft, 100);
        setTimeout(asAdjustMaskLeft, 300);
        setTimeout(asAdjustMaskLeft, 500);
        setTimeout(asAdjustMaskLeft, 750);
        setTimeout(asAdjustMaskLeft, 1000);
        setTimeout(asAdjustMaskLeft, 1250);
        setTimeout(asAdjustMaskLeft, 1500);
        setTimeout(asAdjustMaskLeft, 2000);
        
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
        apMeisaiParameter.addFormDefById("hidMeisaiChouriKouteiKubun");
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_CreateStatus");        
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_OpenTCF090Buttons");   
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_KoukaiStatus");        
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_KoukaiSetteiButtons"); 
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_OpenTCR120Button");    
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_OpenTCF100Button");    
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_UpdateDatetime");      
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_LatestKoukaiDatetime");
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_MenuNewOldKubun");     
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_StartDate");       
        apMeisaiParameter.addFormDefById("hidMeisaiIsDisplay_SelectedLayout");      
        apMeisaiParameter.addFormDefById("hidMeisaiZeihyojiKubun");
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
    case <% cwStr(P_CON_RESULT_CODE_MENU_DATA_NONE) %>:
        <%' 参照メニューなし '%>
        asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_CODE_MENU_DATA_NONE) %>");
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
<%
'************************************************************************
'*  JS関数名    : asAdjustMaskLeft()
'*  機能概要    : 明細固定列の位置調整
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asAdjustMaskLeft() {
    var $tblResult_MeisaiSearch = $("#tblResult_MeisaiSearch");
    var $divMaskLeft_MeisaiSearch = $("#divMaskLeft_MeisaiSearch");
    if ($tblResult_MeisaiSearch.length > 0 && $divMaskLeft_MeisaiSearch.css("display") === "block") {
        var xTop = $tblResult_MeisaiSearch.offset().top;
        var xLeft = $(window).scrollLeft();
        var xHeight = $tblResult_MeisaiSearch.height() + 1;
        $("#divMaskLeft_MeisaiSearch").css({"top": xTop, "left": xLeft, "height": xHeight});
    }
}
<%
'************************************************************************
'*  JS関数名    : asOnScroll()
'*  機能概要    : スクロール時の実行処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function asOnScroll() {
    <% If cfEqDeviceType(G_CON_DEVICE_PC) Then %>
    $("#divMaskLeft_MeisaiSearch").css("left", $(window).scrollLeft());
    <% ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
    <%'タブレットの場合は時間差で重ねる '%>
    if (apScrollTimer !== false) {
        clearTimeout(apScrollTimer);
    }
    apScrollTimer = setTimeout(function() {
        $("#divMaskLeft_MeisaiSearch").css("left", $(window).scrollLeft());
    }, 100);
    <% End If %>
}
<%
'************************************************************************
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : チェックされたレコードがあるか確認
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
    var xchkKoukaiSetteiFlg = ($("#divResult_MeisaiSearch input.chkKoukaiSettei:checked").size() !=0);
    var xchkPreviewFlg = ($("#divResult_MeisaiSearch input.chkPreviewKouteihyo:checked").size() !=0);
    if(xchkKoukaiSetteiFlg || xchkPreviewFlg ){
        if(!confirm("選択内容は破棄されますがよろしいですか？")){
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
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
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
    var xlngDisplayCount = $("#lngMeisaiDisplayCount").val() - 0;
    var xlngCurrentPage = $("#lngCurrentPage").val() - 0;
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.name) {
        case "imgPagePrev2":    <%'先頭ページに戻る'%>
            xlngCurrentPage = 1;
            break;
        case "imgPagePrev1":    <%'前ページに戻る'%>
            xlngCurrentPage--;
            break;
        case "lngCurrentPage":  <%'指定ページへ移動'%>
            xlngCurrentPage = vObj.value;
            break;
        case "imgPageNext1":    <%'次ページに進む'%>
            xlngCurrentPage++;
            break;
        case "imgPageNext2":   <%'最終ページに進む'%>
            xlngCurrentPage = $("#hidMaxPage").val();
            break;
        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
            xlngDisplayCount = vObj.value;
            xlngCurrentPage = 1;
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
    xDataMap["lngDisplayCount"] = xlngDisplayCount;
    xDataMap["lngCurrentPage"] = xlngCurrentPage;
    xDataMap["lngChouriKouteiKubun"] = xDataMap["hidMeisaiChouriKouteiKubun"];
    xDataMap["blnIsDisplay_CreateStatus"]           = xDataMap["hidMeisaiIsDisplay_CreateStatus"];
    xDataMap["blnIsDisplay_OpenTCF090Buttons"]      = xDataMap["hidMeisaiIsDisplay_OpenTCF090Buttons"];
    xDataMap["blnIsDisplay_KoukaiStatus"]           = xDataMap["hidMeisaiIsDisplay_KoukaiStatus"];
    xDataMap["blnIsDisplay_KoukaiSetteiButtons"]    = xDataMap["hidMeisaiIsDisplay_KoukaiSetteiButtons"];
    xDataMap["blnIsDisplay_OpenTCR120Button"]       = xDataMap["hidMeisaiIsDisplay_OpenTCR120Button"];
    xDataMap["blnIsDisplay_OpenTCF100Button"]       = xDataMap["hidMeisaiIsDisplay_OpenTCF100Button"];
    xDataMap["blnIsDisplay_UpdateDatetime"]         = xDataMap["hidMeisaiIsDisplay_UpdateDatetime"];
    xDataMap["blnIsDisplay_LatestKoukaiDatetime"]   = xDataMap["hidMeisaiIsDisplay_LatestKoukaiDatetime"];
    xDataMap["blnIsDisplay_MenuNewOldKubun"]        = xDataMap["hidMeisaiIsDisplay_MenuNewOldKubun"];
    xDataMap["blnIsDisplay_StartDate"]          	= xDataMap["hidMeisaiIsDisplay_StartDate"];
    xDataMap["blnIsDisplay_SelectedLayout"]         = xDataMap["hidMeisaiIsDisplay_SelectedLayout"];
    xDataMap["lngZeihyojiKubun"]                    = xDataMap["hidMeisaiZeihyojiKubun"];
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tcf080/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_ByWatchTCP130Layer
'*  機能概要    : バッチ監視レイヤによる明細同一ページ再表示処理（明細表示部）
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
function asReDisplay_ByWatchTCP130Layer() {
    <%' 明細Divを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["strSourceId"]             = "divWatchTCP130Layer";
    xDataMap["lngDisplayCount"]         = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"]          = $("#lngCurrentPage").val();
    xDataMap["lngChouriKouteiKubun"]    = xDataMap["hidMeisaiChouriKouteiKubun"];
    xDataMap["blnIsDisplay_CreateStatus"]           = xDataMap["hidMeisaiIsDisplay_CreateStatus"];
    xDataMap["blnIsDisplay_OpenTCF090Buttons"]      = xDataMap["hidMeisaiIsDisplay_OpenTCF090Buttons"];
    xDataMap["blnIsDisplay_KoukaiStatus"]           = xDataMap["hidMeisaiIsDisplay_KoukaiStatus"];
    xDataMap["blnIsDisplay_KoukaiSetteiButtons"]    = xDataMap["hidMeisaiIsDisplay_KoukaiSetteiButtons"];
    xDataMap["blnIsDisplay_OpenTCR120Button"]       = xDataMap["hidMeisaiIsDisplay_OpenTCR120Button"];
    xDataMap["blnIsDisplay_OpenTCF100Button"]       = xDataMap["hidMeisaiIsDisplay_OpenTCF100Button"];
    xDataMap["blnIsDisplay_UpdateDatetime"]         = xDataMap["hidMeisaiIsDisplay_UpdateDatetime"];
    xDataMap["blnIsDisplay_LatestKoukaiDatetime"]   = xDataMap["hidMeisaiIsDisplay_LatestKoukaiDatetime"];
    xDataMap["blnIsDisplay_MenuNewOldKubun"]        = xDataMap["hidMeisaiIsDisplay_MenuNewOldKubun"];
    xDataMap["blnIsDisplay_StartDate"]              = xDataMap["hidMeisaiIsDisplay_StartDate"];
    xDataMap["blnIsDisplay_SelectedLayout"]         = xDataMap["hidMeisaiIsDisplay_SelectedLayout"];
    asDebugShowMap(xDataMap, "asReDisplay_SamePage");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_SamePage"
        ,url        : "../tcf080/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,complete   : function() {
            <%' ajaxWait画面非表示化・レイヤを閉じる '%>
            afAjaxWaitHide();
            apblnDisplayWatchTCP130Layer = false;
            cfClosePopup();
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : afOpenPopup_TCF090
'*  機能概要    : 調理工程表作成（tcf090）起動処理
'*  引数        : vObj_Name : 起動元ボタン
'*              : vIdx : 明細インデックス
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
function afOpenPopup_TCF090(vObj_Name, vIdx) {

    var xChouriKouteiKubun = $("#hidMeisaiChouriKouteiKubun").val()-0;
    var xGyotaiCd = $("#lngGyotaiCode_"+vIdx).val();
    var xTenpoCd = $("#lngTenpoCode_"+vIdx).val();
    var xLayoutCd = $("#lngLayoutCode_"+vIdx).val();
    var xKouteihyoId = $("#strKouteihyoId_"+vIdx).val();
    var xMenuKubun = $("#lngMenuKubun_"+vIdx).val();
    var xMenuCode = $("#strMenuCode_"+vIdx).val();
    var xNewOldKubun = $("#lngMenuNewOldKubun_"+vIdx).val();
    var xTenpoGyotaiCode;
    var xZeihyojiKubun = $("#hidMeisaiZeihyojiKubun").val()-0;

    switch (vObj_Name){
    case "imgOpenTCF090_New":   <%'新規作成'%>
    case "imgChangeLayoutAndEdit":   <%'レイアウトを変更して編集'%>

        <%'店舗業態CDのセット%>
        switch(xChouriKouteiKubun){
        case <%cwStr(P_CON_CHOURI_KBN_HANSEIHIN)%>:
            <%'半製品%>
            xTenpoGyotaiCode = 0;
            break;
        case <%cwStr(P_CON_CHOURI_KBN_GYOTAI)%>:
            <%'業態ﾒﾆｭｰ%>
            xTenpoGyotaiCode = xGyotaiCd;
            break;
        case <%cwStr(P_CON_CHOURI_KBN_TENPO)%>:
            <%'店舗ﾒﾆｭｰ%>
            xTenpoGyotaiCode = xTenpoCd;
            break;
        }

        <%'レイアウト設定レイヤーを呼び出し%>
        asOpen_ChoiceLayoutLayer({
            strChouriKouteihyoId    : xKouteihyoId
           ,lngChouriKouteiKubun    : xChouriKouteiKubun
           ,lngTenpoGyotaiCd        : xTenpoGyotaiCode
           ,strTenpoGyotaiName      : $("#strGyotaiTenpoName_"+vIdx).val()
           ,lngNewOldKubun          : xNewOldKubun
           ,strMenuCd               : xMenuCode
           ,lngZeihyojiKubun        : xZeihyojiKubun
        });
        
        break;
    case "imgOpenTCF090_Edit":  <%'編集'%>
        <%'調理工程表作成画面を呼び出し%>

        <%'TCF090用のウィンドウOpen'%>
        if (!afWindowPopupTCF090()) {
            return;
        }

        <%'値のセット%>
        <%'業態CDの変換(業態メニュー以外の場合は業態CD：0)'%>
        if (xChouriKouteiKubun != <%cwStr(P_CON_CHOURI_KBN_GYOTAI)%>){
            xGyotaiCd = 0;
        }

        frmOpenTCF090.hidStartMode.value = 2;
        frmOpenTCF090.gyotaicode.value = xGyotaiCd;
        frmOpenTCF090.tenpocode.value = xTenpoCd;
        frmOpenTCF090.layoutcode.value = xLayoutCd;
        frmOpenTCF090.kouteihyoid.value = xKouteihyoId;
        frmOpenTCF090.menukubun.value = xMenuKubun;
        frmOpenTCF090.menucode.value = xMenuCode;
        frmOpenTCF090.newoldkubun.value = xNewOldKubun;
        frmOpenTCF090.zeihyojiKubun.value = xZeihyojiKubun;
    
        frmOpenTCF090.submit();

        break;
    case "imgCopyKouteihyo":  <%'複写'%>
        
        <%'店舗業態CDのセット%>
        switch(xChouriKouteiKubun){
            case <%cwStr(P_CON_CHOURI_KBN_HANSEIHIN)%>:
                <%'半製品%>
                xTenpoGyotaiCode = 0;
                break;
            case <%cwStr(P_CON_CHOURI_KBN_GYOTAI)%>:
                <%'業態ﾒﾆｭｰ%>
                xTenpoGyotaiCode = xGyotaiCd;
                break;
            case <%cwStr(P_CON_CHOURI_KBN_TENPO)%>:
                <%'店舗ﾒﾆｭｰ%>
                xTenpoGyotaiCode = xTenpoCd;
                break;
        }
        
        <%'調理工程表複写レイヤーを呼び出し%>
        asOpen_CopyChoriKouteihyoLayer({
            strChouriKouteihyoId    : xKouteihyoId
           ,lngChouriKouteiKubun    : xChouriKouteiKubun
           ,lngTenpoGyotaiCd        : xTenpoGyotaiCode
           ,strTenpoGyotaiName      : $("#strGyotaiTenpoName_"+vIdx).val()
           ,lngNewOldKubun          : xNewOldKubun
           ,strMenuCd               : xMenuCode
           ,strMenuName             : $("#strMenuName_"+vIdx).val()
           ,lngLayoutCd             : xLayoutCd
           ,strLayoutName           : $("#strLayoutName_"+vIdx).val()
           ,lngZeihyojiKubun        : xZeihyojiKubun
        });
        break;
    }
    
}
<%'
'************************************************************************
'*  JS関数名    : afWindowPopupTCF090
'*  機能概要    : 調理工程表作成（tcf090）用のウィンドウOpen処理
'*  引数        : 無し
'*  戻り値      : ウィンドウOpenせず、取り消した場合false
'*  備考        : 一覧とレイヤで共通的に使用する
'*  更新履歴    : Rev 17.3.14  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
%>
function afWindowPopupTCF090() {
    if (apWindowTCF090 != null && !apWindowTCF090.closed) {
        alert("調理工程表作成画面はすでに開かれています。\n作成中画面を閉じてから当ボタンを押してください。")
        return false;
    }
    <%'調理工程表作成画面の画面サイズを設定'%>
    var xWidth = screen.availWidth - 50;
    var xHeight = screen.availHeight - 50;
    if (xWidth >= 1600) {
        xWidth = 1600;
    }
    if (xHeight >= 900) {
        xHeight = 900;
    }
    var xOption = "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes,width=" + xWidth + ",height=" + xHeight;
    apWindowTCF090
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "TCF090"
                    , xOption);
    return true;
}
<%'
'************************************************************************
'*  JS関数名    : afOpenPopup_TCF110
'*  機能概要    : 調理工程表公開先設定（tcf110）起動処理
'*  引数        : vIdx : 明細インデックス
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function afOpenPopup_TCF110(vIdx) {

    if (apWindowTCF110 != null && !apWindowTCF110.closed) {
        apWindowTCF110.close();
    }
    apWindowTCF110
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTCF110"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");

    <%'値のセット%>
    frmOpenTCF110.hidStartMode.value = 2;
    frmOpenTCF110.kouteihyoid.value = $("#strKouteihyoId_"+vIdx).val();
    frmOpenTCF110.lngChouriKouteiKubun.value = $("#hidMeisaiChouriKouteiKubun").val();
    frmOpenTCF110.gyotaicode.value = $("#lngGyotaiCode_"+vIdx).val();
    frmOpenTCF110.gyotainame.value = $("#strGyotaiTenpoName_"+vIdx).val();
    frmOpenTCF110.newoldkubun.value = $("#lngMenuNewOldKubun_"+vIdx).val();
    frmOpenTCF110.menucode.value = $("#strMenuCode_"+vIdx).val();
    
    frmOpenTCF110.submit();
}
<%'
'************************************************************************
'*  JS関数名    : asExecute_TCP130
'*  機能概要    : 調理工程表スナップショット作成バッチ（tcp130）起動処理
'*  引数        : vButtonKubun : 起動元ボタン区分
'*              : vIdx : 明細インデックス
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function asExecute_TCP130(vButtonKubun, vIdx) {
    var xarrTargetId = [];
    var xCount = 0;
    var xButtonName;

    <%'押下ボタン名を取得 '%>
    switch(vButtonKubun){
    case <% cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_START) %>:
        xButtonName = "公開開始";
        break;
    case <% cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_LATEST_DATA) %>:
        xButtonName = "最新データ公開";
        break;
    case <% cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_RESUME) %>:
        xButtonName = "公開再開";
        break;
    case <% cwStr(P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_STOP) %>:
        xButtonName = "公開停止";
        break;
    }

    if(vIdx !=9999){
        <%'単独データ処理時 '%>
        xarrTargetId.push($("#strKouteihyoId_"+vIdx).val());
    }else{
        <%'複数データ処理時'%>
        xMultiTargetFlg  = 1
        $("#divResult_MeisaiSearch input.chkKoukaiBtnKubun_"+ vButtonKubun + ":checked").each(function(){                
            xarrTargetId.push($("#strKouteihyoId_" + $(this).val()).val());
            xCount++;
        })
        <%'処理対象必須チェック'%>
        if(xCount==0){
            alert(xButtonName + "対象を一つ以上選択してください。");
            return false;
        }
    }
    <%'確認メッセージを表示'%>
    if(!confirm(xButtonName + "処理を行います。よろしいですか？")){
        return false;
    }

    
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' パラメータ取得 '%>
    var xDataMap = {
        strLogName              : $("#strLogName").val()
        ,strWorkCreateDate      : $("#strWorkCreateDate").val()
        ,lngKoukaiButtonKubun   : vButtonKubun
        ,arrKouteihyoIdList     : xarrTargetId.join(",")
        ,lngKouteihyoIdCount    : xarrTargetId.length
    };    
    asDebugShowMap(xDataMap, "asExecute_TCP130");

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asExecute_TCP130"
        ,url        : "../tcf080/kensakuAjax_ExecuteTCP130.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch(json.lngResultCode){
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%'バッチ監視レイヤを起動'%>
                    $("#divWatchTCP130Layer_Message").html("");
                    $("#TCP130WaitMessageLabel").html(json.strTCP130_ShoriMessage);
                    $("#divWatchTCP130Layer_Main").show();
                    asShowLayer("divWatchTCP130Layer");
                    apblnDisplayWatchTCP130Layer = true;
                    asWatch_TCP130(json.lngKoukaiButtonKubun, json.strTCP130_ShoriId);
                    break;
                case <% cwStr(P_CON_RESULT_CODE_OTHER_EXECUTE) %>:
                    <%'他ユーザ処理中'%>
                    alert("他ユーザにより処理中のデータが存在します。\n時間をおいて、再度検索実行から行ってください。");
                    break;
                case <% cwStr(P_CON_RESULT_CODE_TARGET_DATA_UPDATED) %>:
                    <%'更新or削除済みデータ有'%>
                    alert("処理対象の調理工程表が変更または削除されています。\n再度検索実行から行ってください。");
                    break;
                case <% cwStr(P_CON_RESULT_CODE_TARGET_DATA_KOUKAI_STOPPED) %>:
                    <%'公開停止済みデータ有'%>
                    alert("処理対象の調理工程表が既に公開停止されています。\n再度検索実行から行ってください。");
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage(json.strResultMessage);
                    break;
            }

        }
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
<%'
'************************************************************************
'*  JS関数名    : asWatch_TCP130
'*  機能概要    : 調理工程表スナップショット作成バッチ（tcp130）監視処理
'*  引数        : vButtonKubun : 起動元ボタン区分
'*              : vShoriId     : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'************************************************************************
%>
function asWatch_TCP130(vButtonKubun, vShoriId) {
    
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName              : $("#strLogName").val()
        ,lngKoukaiButtonKubun   : vButtonKubun
        ,strShoriId             : vShoriId
    };
    asDebugShowMap(xDataMap, "asWatch_TCP130");


    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asWatch_TCP130"
        ,url        : "../tcf080/kensakuAjax_WatchTCP130.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                if ($("#divWatchTCP130Layer").is(":visible")){
                    if (json.lngShoriStatus < 100){
                        <%' ステータスが100未満の場合は、処理未完了のため、5秒後にリロード '%>
                        asConsoleLog("バッチ監視処理を続行（5秒後にリロード）");
                        setTimeout(function(){asWatch_TCP130(json.lngKoukaiButtonKubun, json.strTCP130_ShoriId)}, 5000);
                    }else{
                        asConsoleLog("バッチ処理完了：ステータス："+json.lngShoriStatus);
                        $("#divWatchTCP130Layer_Main").hide();
                        $("#divWatchTCP130Layer_Message").html(json.strResultMessage);
                        $("#divWatchTCP130Layer_MessageBlock").show();
                    }
                }else{
                    asConsoleLog("バッチ監視レイヤー非表示⇒監視処理を停止");
                }
                break;
            default:
                <%' エラー '%>
                $("#divWatchTCP130Layer_Main").hide();
                $("#divWatchTCP130Layer_Message").html(json.strResultMessage);
                $("#divWatchTCP130Layer_MessageBlock").show();
                break;
            }
        }
        ,error      : function(json, textStatus, jqXHR) { // 異常系処理
            if ($("#divWatchTCP130Layer").is(":visible")){
                cfClosePopup();
            }
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
        }
        ,complete   : asMeisaiSearch_complete
    }); 
}

<%'
'************************************************************************
'*  JS関数名    : asDataCheck_TCR120
'*  機能概要    : 調理工程表出力（tcr120）起動前のデータチェック
'*  引数        : vObj_Name : 起動元ボタン
'*              : vIdx : 明細インデックス
'*  備考        : チェックOKの場合、帳票出力処理を呼び出し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
function asDataCheck_TCR120(vObj_Name, vIdx) {
    var xarrTargetKouteihyoId = [];
    var xarrTargetRirekiId = [];
    var xClass;
    var xMessage;
    
    <%If apblnIsTenpo Then%>
    <%'店舗ログイン時(公開中データの出力のみ)※データチェックは[調理工程表ID]で行う'%>
        if (vIdx !=9999){
            <%'単独データ処理時 '%>
            xarrTargetRirekiId.push($("#strLatestKouteihyoRirekiId_"+vIdx).val());
            xarrTargetKouteihyoId.push($("#strKouteihyoId_"+vIdx).val());
        }else{
            <%'複数データ処理時 '%>
            $("#divResult_MeisaiSearch input.chkPreviewKouteihyo_Koukai:checked").each(function(){                
                xarrTargetRirekiId.push($("#strLatestKouteihyoRirekiId_" + $(this).val()).val());
                xarrTargetKouteihyoId.push($("#strKouteihyoId_" + $(this).val()).val());
            })

            <%'出力対象必須チェック'%>
            if(xarrTargetRirekiId.length==0){
                alert("出力対象の公開中データを一つ以上選択してください。");
                return false;
            }


        }

    <%Else%>
    <%'本部ログイン時'%>
        if (vIdx !=9999){
            <%'単独データ処理時 '%>
            xarrTargetKouteihyoId.push($("#strKouteihyoId_"+vIdx).val());
        }else{
            <%'複数データ処理時'%>
            if(vObj_Name == "imgPreview_KoukaiData"){
                xClass = "input.chkPreviewKouteihyo_Koukai";
                xMessage = "公開中";
            }else{
                xClass = "input.chkPreviewKouteihyo_Created";
                xMessage = "作成完了";
            }
            $("#divResult_MeisaiSearch " + xClass + ":checked").each(function(){                
                xarrTargetKouteihyoId.push($("#strKouteihyoId_" + $(this).val()).val());
            })
            <%'出力対象必須チェック'%>
            if(xarrTargetKouteihyoId.length==0){
                alert("出力対象の" + xMessage + "データを一つ以上選択してください。");
                return false;
            }

        }
    <%End If%>

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' パラメータ取得 '%>
    var xDataMap = {
        strLogName                  : $("#strLogName").val()
        ,strWorkCreateDate          : $("#strWorkCreateDate").val()
        ,strPreviewButtonName       : vObj_Name
        ,arrKouteihyoIdList         : xarrTargetKouteihyoId.join(",")
        ,lngKouteihyoIdCount        : xarrTargetKouteihyoId.length
        ,arrRirekiIdList            : xarrTargetRirekiId.join(",")
    };    
    asDebugShowMap(xDataMap, "asDataCheck_TCR120");


    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asDataCheck_TCR120"
        ,url        : "../tcf080/kensakuAjax_DataCheckTCR120.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch(json.lngResultCode){
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    <%'調理工程表出力処理を呼び出し%>
                    var xArray = json.strTargetIdList.split(",");
                    console.log();
                    <%If apblnIsTenpo Then%>
                        asTCR120_Preview({
                            procid    : PROCID
                           ,arrKouteiHistId   : xArray
                           ,lngZeiHyojiKbn    : $("#hidMeisaiZeihyojiKubun").val()
                        });
                    <%Else%>
                        asTCR120_Preview({
                            procid    : PROCID
                           ,arrKouteihyoId    : xArray
                           ,blnLatestSnapshot : (json.strPreviewButtonName == "imgPreview_KoukaiData")
                           ,lngZeiHyojiKbn    : $("#hidMeisaiZeihyojiKubun").val()
                        });
                    <%End If%>
                    break;
                case <% cwStr(P_CON_RESULT_CODE_PREVIEW_CHECK_NG) %>:
                    <%'データチェックNG'%>
                    alert(json.strResultMessage);
                    afAjaxWaitHide();
                    break;
                default:
                    <%' エラー '%>
                    asShowMessage(json.strResultMessage);
                    break;
            }

        }
        ,error      : asMeisaiSearch_error
        ,complete   : function(json, textStatus, jqXHR) {
            <%' 検索条件入力部非表示化(処理成功時は続けて帳票出力を行うためAjaxWait画像は表示したままとする)'%>
            asToggleDivKensaku(false);
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : afOpenPopup_TCF100
'*  機能概要    : 調理工程表変更履歴（tcf100）起動処理
'*  引数        : vIdx : 明細インデックス
'*  備考        : 無し
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
function afOpenPopup_TCF100(vIdx) {
    var xExistTenpoMenuFlg;

    <%'店舗ﾒﾆｭｰ存在ﾌﾗｸﾞの判断（店舗ログイン時に使用）%>
    if ($("#hidMeisaiReferGyotaiMenuFlg").val()-0 == 0){
        xExistTenpoMenuFlg = 1;
    }else{
        xExistTenpoMenuFlg = 0;
    }

    if (apWindowTCF100 != null && !apWindowTCF100.closed) {
        apWindowTCF100.close();
    }
    apWindowTCF100
		= window.open("../../../food/common_t/vbs_null.asp"
					, "WindowTCF100"
					, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");

    <%'値のセット%>
    frmOpenTCF100.hidStartMode.value = 2;
    frmOpenTCF100.hidKouteihyoId.value = $("#strKouteihyoId_"+vIdx).val();
    frmOpenTCF100.hidChouriKouteiKubun.value = $("#hidMeisaiChouriKouteiKubun").val();
    frmOpenTCF100.hidIsExistTenpoMenu.value = xExistTenpoMenuFlg;
    frmOpenTCF100.submit();
    
}
// -->
</script>

<%
'******
'*----- 工程表出力関連のJavascript関数
'******
%>
<!--#INCLUDE FILE="../tcr120/pdf_js.asp"-->

<%
'******
'*----- レイアウト一括変更レイヤの関連Javascript関数
'******
%>
<!--#INCLUDE FILE="../tcf080/kensakuLoad_ChangeLayoutAllLayer_js.asp"-->


<%
'******
'*----- レイアウト選択レイヤの関連Javascript関数
'******
%>
<!--#INCLUDE FILE="../tcf080/kensakuLoad_ChoiceLayoutLayer_js.asp"-->


<%
'******
'*----- 調理工程表一括複写レイヤの関連Javascript関数
'******
%>
<!--#INCLUDE FILE="../tcf080/kensakuLoad_CopyChoriKouteihyoAllLayer_js.asp"-->


<%
'******
'*----- 調理工程表の複写レイヤの関連Javascript関数
'******
%>
<!--#INCLUDE FILE="../tcf080/kensakuLoad_CopyChoriKouteihyoLayer_js.asp"-->

<%
End Sub
%>
