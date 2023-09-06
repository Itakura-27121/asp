<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 各画面共通のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 16.12.26 ロス率マイナス表示対応 by 鈴木
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 各画面共通のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    
    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用
        Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
        '企業検索レイヤーを利用
        Call csIncludeKigyoSearchHeader_Param(False, apblnConst_DebugMode)
    End If
    '地区セレクトボックスを利用
    Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnConst_DebugMode)
    '業態セレクトボックスを利用
    Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnConst_DebugMode)
    '店舗セレクトボックスを利用
    Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
    '部門セレクトボックスを利用
    Call csIncludeBumonSelectHeader_Param("idBumonSelector", apblnConst_DebugMode)
    '食材分類セレクトボックスを利用
    Call csIncludeShokuzaiDaiChuBunruiSelectHeader_Param("idDaiChuBunruiSelector", apblnConst_DebugMode)
    '食材分類検索レイヤーを利用
    Call csIncludeDaiChuBunruiSearchHeader_Param(False, apblnConst_DebugMode)
    '地区検索レイヤーを利用
    Call csIncludeChikuSearchHeader_Param(False, apblnConst_DebugMode)
    '業態検索レイヤーを利用
    Call csIncludeGyotaiSearchHeader_Param(False, apblnConst_DebugMode)
    '店舗検索レイヤーを利用
    Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
    '部門検索レイヤーを利用
    Call csIncludeBumonSearchHeader_Param(False, apblnConst_DebugMode)
    '表示対象店舗部門検索レイヤーを利用
    Call asIncludeTenpoBumonSearchHeader_Param(False, apblnConst_DebugMode)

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

var apKijunDate;
var apTargetDateFrom;
var apTargetDateTo;

var apPopupWindow;
<%
'******
'*----- 画面ロード時の初期処理
'******
%>
$(function(){
    <%'ParameterObj取得 '%>
    apKensakuParameter = cfCreateParameterObj("frmKensaku");
    apKensakuParameter.addCookieDef("intDisplayCount");
    apKensakuParameter.addCookieDef("chkKetaFlg");
    
    if ($("#hidShoriMode").val() != "<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>") {
        apKensakuParameter.addCookieDef("rdoMeisaiGyoKbn");
        apKensakuParameter.addCookieDef("rdoMeisaiValueKbn");
    }
    if ($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_LOSSRATE %>") {
        apKensakuParameter.addCookieDef("chkMinusLossRateFlg");
    }
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得 '%>
    
    <% If apstrComType = CON_ASPIT Then %>
    apKijunDate = cfCreateDateObj("dateKijun", "基準日","","","",100,100);
    apTargetDateFrom = cfCreateDateObj("dateTargetDateFrom", "対象期間(From)","","","",100,100);
    apTargetDateTo = cfCreateDateObj("dateTargetDateTo", "対象期間(To)","","","",100,100);
    <% Else %>
    apKijunDate = cfCreateDateObj("dateKijun", "基準日","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);
    apTargetDateFrom = cfCreateDateObj("dateTargetDateFrom", "対象期間(From)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);
    apTargetDateTo = cfCreateDateObj("dateTargetDateTo", "対象期間(To)","",<%=P_CON_MIN_YEAR%>,<%=P_CON_MAX_YEAR%>,100,100);
    <% End If %>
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
        case "imgCmdZaikoKaiten": <%' 『在庫回転期間』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_ZAIKOKAITEN%>";
            frmReload.submit()
            break;
        case "imgCmdLossRate": <%' 『ロス率』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_LOSSRATE%>";
            frmReload.submit()
            break;
        case "imgCmdNyuShukko": <%' 『入出庫一覧』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            frmReload.hidShoriMode.value = "<%= P_CON_SHORI_MODE_NYUSHUKKO%>";
            frmReload.submit()
            break;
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
        case "imgCmdPreview": <%' 『プレビュー』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'プレビュー '%>
            if ($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_LOSSRATE %>") {
                asMeisaiPreview_LossRate();
            } else if($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_NYUSHUKKO %>") {
                asMeisaiPreview_Nyushukko();
            }
            break;
        case "imgCmdDownload": <%' 『ダウンロード』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            <%'ダウンロード '%>
            if ($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>") {
                asMeisaiDownload_ZaikoKaiten();
            } else if ($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_LOSSRATE %>") {
                asMeisaiDownload_LossRate();
            } else if($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_NYUSHUKKO %>") {
                asMeisaiDownload_Nyushukko();
            }
            break;
        case "imgKijunDate_Calender":  <%' 『基準日』（カレンダー） '%>
            apKijunDate.showCalendar();
            break;
        case "imgTargetDateFrom_Calender":  <%' 『更新日付(From)』（カレンダー） '%>
            apTargetDateFrom.showCalendar();
            break;
        case "imgTargetDateTo_Calender":    <%' 『更新日付(To)』（カレンダー） '%>
            apTargetDateTo.showCalendar();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        case "imgBackToPreUrl": <%' 『戻る』（ボタン） '%>
            asBackToPreURL();
            break;
        }
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    <% If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>

    <% End If %>
    <%'対象日変更処理'%>
    $(document).on("click","input[name=rdoDateMode]", asChangeTargetDateMethod);  
    if ($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>") {
        <%'基準店舗変更処理'%>
        $(document).on("change","#idBumonSelector", asChangeKijunTenpoBumon);
        <%'基準部門変更処理'%>
        $(document).on("change","#idBumonSelector", asGetTargetTenpoBumonSelect);
        
    }
    <%'明細行区分変更処理' %>
    $(document).on("change","input[name=rdoMeisaiGyoKbn]", function() {
        asChangeMeisaiGyoKbn();
    });
    <%'ロス抽出区分変更処理' %>
    $(document).on("change","#selLossRateKbn", function() {
        asChangeLossKbn();
    });
    <%'コード・指定方法 '%>
    $("input[name=intShokuzaiCodeShiteiMethod]").click(asChangeShokuzaiCodeShiteiMethod);
    <%'カレンダーの設定 '%>
    $("#dateKijun_Y, #dateKijun_M, #dateKijun_D").change(apKijunDate.setWeekName);
    $("#dateTargetDateFrom_Y, #dateTargetDateFrom_M, #dateTargetDateFrom_D").change(apTargetDateFrom.setWeekName);
    $("#dateTargetDateTo_Y, #dateTargetDateTo_M, #dateTargetDateTo_D").change(apTargetDateTo.setWeekName);
    
    <%'表示初期化処理 '%>
    asInitialize(false);
    <%'他画面からの遷移時'%>
    if ($("#hidSenniFlg").val() == 1) {
        <%'関数afAjaxSearch_EscapeSJISが読み込まれるまで検索実行を行わない'%>
        var xWaitSearch = (function() {
            return function() {
                if (afAjaxSearch_EscapeSJIS) {
                    asMeisaiSearch();
                } else {
                    setTimeout(xWaitSearch,100);
                }
            };
        })();
        setTimeout(xWaitSearch,100);
    }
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
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }

    <%'表示制御 '%>
    asChangeTargetDateMethod();
    asChangeShokuzaiCodeShiteiMethod();
    apKijunDate.setWeekName();
    apTargetDateFrom.setWeekName();
    apTargetDateTo.setWeekName();
    asToggleDivKensaku(true);
    asChangeLossKbn();
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdZaikoKaiten]").show();
        $("img[name=imgCmdLossRate]").show();
        $("img[name=imgCmdNyuShukko]").show();
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdInsert]").show();
        $("img[name=imgPdfBase]").show();
        $("img[name=imgCmdDownload]").show();
        if ($("#hidShoriMode").val() != "<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>" ) {
            $("img[name=imgCmdPreview]").show();
            if ($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_NYUSHUKKO %>" && $("#hidSenniFlg").val() == 1) { 
                $("img[name=imgBackToPreUrl]").show();
            }
        }
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
    <%'クッキー値の適用 '%>
    $("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% = apintDisplayCount %>));
    if (csLoadCookie("chkKetaFlg", 0) == 0) {
        $("#chkKetaFlg").attr("checked",null);
    } else {
        $("#chkKetaFlg").attr("checked",1);
    }
    if ($("#hidShoriMode").val() != "<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>") {
        $("#rdoMeisaiGyoKbn_" + csLoadCookie("rdoMeisaiGyoKbn", <% = P_CON_KBN_MEISAI_GYO_TENPOBUMON %>)).attr("checked",true);
        $("#rdoMeisaiValueKbn_" + csLoadCookie("rdoMeisaiValueKbn", <% = P_CON_KBN_MEISAI_VALUE_MONEY %>)).attr("checked",true);
    }
    if ($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_LOSSRATE %>") {
        if (csLoadCookie("chkMinusLossRateFlg", 1) == 1) {
            $("#chkMinusLossRateFlg").attr("checked",1);
        } else {
            $("#chkMinusLossRateFlg").attr("checked",null);
        }
    }
    asChangeMeisaiGyoKbn();
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function afValidateInput(){
    if ($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>") {
        <%'基準部門：選択チェック %>
        if($("#idBumonSelector").val() == "") {
            alert(cfReplaceMessage(MSG_ERR001,"部門"));
            return false;
        }
        
        <%'基準日：日付チェック' %>
        var $xYear  = $("#dateKijun_Y");
        var $xMonth = $("#dateKijun_M");
        var $xDay   = $("#dateKijun_D");
        
        if ($xYear.val() == "" || $xMonth.val() == "" || $xDay.val() == "") {
            alert(cfReplaceMessage(MSG_ERR001,"基準日"));
            csFocus($xYear);
            return false;
        }
        if (!cfValidateIsDate_jQueryObj($xYear, $xMonth, $xDay)) {
            return false;
        }
        var xKijunbi = $xYear.val() + "/" + $xMonth.val() + "/" + $xDay.val();
        <%'基準日：在庫管理期間チェック' %>
        if (xKijunbi > $("#hidZaikoKanriKikanTo").val()) {
            alert("基準日が在庫管理期間よりも未来日です。");
            csFocus($xYear);
            return false;
        }
    
        $("#hidKijunDate").val(xKijunbi);
        <% If apstrWkComType <> CON_TENPO Then %>
        $("#hidSelTenpoName").val($("#idTenpoSelector option:selected").text());
        <% Else %>
        $("#hidSelTenpoName").val($("#lblTenpoName").text());
        <% End If %>
        $("#hidSelBumonName").val($("#idBumonSelector option:selected").text());
        
        <%'基準店舗・部門：選択チェック' %>
        if($("#idTenpoSelector").val() != 0 && $("#idBumonSelector").val() == 0 && $("#idBumonSelector").text() != "　") {
            alert("基準店舗を選択の場合、基準部門を指定してください。");
            csFocus($("#idBumonSelector"));
            return false;
        }
        <%'表示対象店舗部門チェック' %>
        if ($("#idTenpoSelector").val() == 0 && $("#idTenpoBumonSelector").children().length == 0) {
            alert("基準店舗を選択するか、表示対象店舗部門を１件以上指定してください。");
            csFocus($("#idTenpoSelector"));
            return false;
        }

    } else if ($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_LOSSRATE %>") {
        
        <%'ロス抽出数値チェック'%>
        switch ($("#selLossRateKbn").val()) {
            case "<% = P_CON_KBN_LOSS_RATE_KBN_RATE %>":
                if (!cfValidateIsNumeric2_jQueryObj($("#txtLossRate"), 3, 0)) {
                    return false;
                }
                if(!$("#chkMinusLossRateFlg").prop('checked')) {
                    <%'マイナス入力不可（マイナス表示不可時のみ）'%>
                    if(!cfValidateMinus_jQueryObj($("#txtLossRate"))) {
                        return false;
                    }
                }
                break;
            case "<% = P_CON_KBN_LOSS_RATE_KBN_MONEY %>":
                if (!cfValidateIsNumeric2_jQueryObj($("#txtLossRate"), 9, 0)) {
                    return false;
                }
                break;
        }

    }        
    <%'対象日付：日付妥当性チェック・大小比較チェック・跨ぎチェック・未来日チェック '%>
    var $xFromY = $("#dateTargetDateFrom_Y");
    var $xFromM = $("#dateTargetDateFrom_M");
    var $xFromD = $("#dateTargetDateFrom_D");
    var xDateFrom;
    if ($("input[name=rdoDateMode]:checked").val() == "<% = P_CON_KIKAN_SINGLE_DATE%>") {
        var $xToY = $xFromY;
        var $xToM = $xFromM;
        var $xToD = $xFromD;    
    } else {
        var $xToY = $("#dateTargetDateTo_Y");
        var $xToM = $("#dateTargetDateTo_M");
        var $xToD = $("#dateTargetDateTo_D");
    }
    var xDateTo;
    <%if apstrComType = CON_ASPIT Then %>
        <%'From年・数値チェック %>
        if (!cfValidateIsNumeric_jQueryObj($xFromY)) {
            return false;
        }
        <%'From年・範囲チェック %>
        if (!cfValidateYearRange_jQueryObj($xFromY)) {
            return false;
        }
        <%'To年・数値チェック %>
        if (!cfValidateIsNumeric_jQueryObj($xToY)) {
            return false;
        }
        <%'To年・範囲チェック %>
        if (!cfValidateYearRange_jQueryObj($xToY)) {
            return false;
        }
    <%End If %>
    <%'対象期間From：日付チェック'%>
    if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
        return false;
    }
    var xStartDay = moment($("#hidZaikoKanriKikanFrom").val()).date(); 
    var xEndDay = moment($("#hidZaikoKanriKikanTo").val()).date();

    if ($("input[name=rdoDateMode]:checked").val() == "<% = P_CON_KIKAN_SINGLE_MONTH%>") {
        
        xDateFrom = $xFromY.val() + "/" + $xFromM.val() + "/" + xStartDay;
        if (xStartDay >= xEndDay) {
            xDateFrom = moment(xDateFrom).add("months", -1).format("YYYY/MM/DD");
        }
        if ($("#hidKessanDay").val() == "99") {
            xEndDay = moment(xDateFrom, "YYYY/MM/DD").daysInMonth();
        }
        xDateTo = $xFromY.val() + "/" + $xFromM.val() + "/" + xEndDay;
    } else {
        if ($("input[name=rdoDateMode]:checked").val() == "<% = P_CON_KIKAN_RANGE %>"){
            <%'対象期間To：日付チェック'%>
            if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
                return false;
            }
            <%'対象期間：大小チェック'%>
            if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
                return false;
            }
        }
        xDateFrom = $xFromY.val() + "/" + $xFromM.val() + "/" + $xFromD.val();
        xDateTo = $xToY.val() + "/" + $xToM.val() + "/" + $xToD.val();
    }
    $("#hidTargetDateFrom").val(xDateFrom);
    $("#hidTargetDateTo").val(xDateTo);
        
    <%'対象期間：跨ぎチェック'%>
    if ($("input[name=rdoDateMode]:checked").val() == "<% = P_CON_KIKAN_RANGE%>") {
        if ($xFromD.val() < xStartDay && $xToD.val() > xEndDay) {
            alert("対象期間が月度を跨いでいます。");
            csFocus($xFromY);
            return false;
        } else if ($xFromM.val() != $xToM.val() && $xFromD.val() >= xStartDay && $xToD.val() > xEndDay){
            alert("対象期間が月度を跨いでいます。");
            csFocus($xFromY);
            return false;
        } else {
            xDateTo = moment(xDateTo).add("months", -1).format("YYYY/MM/DD");
            if (xEndDay > 28) {
                xEndDay = moment(xDateTo, "YYYY/MM/DD").daysInMonth();
            }
            xDateTo = xDateTo.substring(0, 8) + xEndDay
            if (xDateFrom <= xDateTo) {
                alert("対象期間が月度を跨いでいます。");
                csFocus($xFromY);
                return false;
            }
        }
    }
    <%'対象期間：未来日チェック'%>
    if (xDateFrom > $("#hidZaikoKanriKikanTo").val()) {
        alert("対象日付が在庫管理期間よりも未来日です。");
        csFocus($xFromY);
        return false;
    }
    if (xDateTo > $("#hidZaikoKanriKikanTo").val()) {
        alert("対象日付が在庫管理期間よりも未来日です。");
        csFocus($xToY);
        return false;
    }
    <%'食材コードチェック'%>
    var $xShokuzaiCdFrom = $("#strShokuzaiCodeFrom");
    var $xShokuzaiCdTo = $("#strShokuzaiCodeTo");
    var $xShokuzaiCd = $("#strShokuzaiCode");
    if (!cfValidateIsSyokuzaiCd_jQueryObj($xShokuzaiCdFrom,$xShokuzaiCdFrom.text,true)) {
        return false;
    }
    if (!cfValidateIsSyokuzaiCd_jQueryObj($xShokuzaiCdTo,$xShokuzaiCdTo.text,true)) {
        return false;
    }
    if ($xShokuzaiCd.val() != "") {
        cfValidateSQL_jQueryObj($xShokuzaiCd);
    }
    if (!cfValidateIsHankaku_jQueryObj($xShokuzaiCd)) {
        return false;
    }
    var xShokuzaiCode_text = $xShokuzaiCd.val();
    var xShokuzaiCodeList = xShokuzaiCode_text.split(/\r\n|\r|\n/);
    xShokuzaiCodeList.sort();
    xShokuzaiCodeList = jQuery.unique(xShokuzaiCodeList);
    for (var i = 0; i < xShokuzaiCodeList.length; i++) {
        if (xShokuzaiCodeList[i].length > 13) {
            alert("食材コードは半角13文字で入力してください。");
            csFocus($xShokuzaiCd);
            return false;
        }
    }
    $("#strShokuzaiCode").val(xShokuzaiCodeList.join("\n"));
    var xShokuzaiCode = $("#strShokuzaiCode").val();
    $("#strShokuzaiCode").text(xShokuzaiCode.replace(/,/g,"\n"));
    <%'食材コード大小チェック'%>
    if ($xShokuzaiCdTo.val() != "") {
        if ($xShokuzaiCdFrom.val() > $xShokuzaiCdTo.val()) {
            alert("<%= MSG_ERR003%>");
            csFocus($xShokuzaiCdFrom);
            return false;
        }
    }
    <%'食材名称SQLチェック'%>
    var $xShokuzaiName = $("#strShokuzaiName");
    if ($xShokuzaiName.val() != "") {
        cfValidateSQL_jQueryObj($xShokuzaiName);
    }
    <%'食材名称文字数チェック'%>
    if (!cfValidateZenkakuLength_jQueryObj($xShokuzaiName,50)) {
        return false;
    }
    if ($("#hidShoriMode").val() == "<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>") {
        if($("#idTenpoSelector").val() == 0 ) {
            if (!confirm("基準店舗の指定がないため基準店舗部門は表示されません。\nよろしいですか？")) {
                return false;
            }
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
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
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
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asToggleDivKensaku(vFlg) {
    $("#divKensaku").toggle(vFlg);
    <%'画像を変更 '%>
    if (vFlg) {
        $("#idSearchLayer").attr("title","出力条件指定")
                           .attr("alt","出力条件指定")
                           .attr("src","<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG%>");
                           
    } else {
        $("#idSearchLayer").attr("title","出力条件変更")
                           .attr("alt","出力条件変更")
                           .attr("src","<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TG%>");
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeTargetDateMethod
'*  機能概要    : 対象期間のラジオボタン変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asChangeTargetDateMethod() {
    var xTargetDateMethod = $("input[name=rdoDateMode]:checked").val();
    
    switch (xTargetDateMethod) {

    //【単月指定】
    case "1":
        $("#dateTargetDateFrom_Y").val("<% =cfYear(apstrGatsudo_PreviousDay) %>");
        $("#dateTargetDateFrom_M").val("<% =cfMonth(apstrGatsudo_PreviousDay) %>");
        $("#dateTargetDateFrom_D").val("01");
        $("#divDateFrom").hide();
        $("#divDateTo").hide();
        $("#lblDateMode").text("月度");
        break;
        
    //【単日指定】
    case "2":
        $("#dateTargetDateFrom_Y").val("<% =cfYear(apdateTargetDateTo) %>");
        $("#dateTargetDateFrom_M").val("<% =cfMonth(apdateTargetDateTo) %>");
        $("#dateTargetDateFrom_D").val("<% =cfDay(apdateTargetDateTo) %>");
        $("#divDateFrom").show();
        $("#divDateTo").hide();
        $("#lblDateMode").text("月");
        break;
        
    //【範囲指定】
    case "3": 
        $("#dateTargetDateFrom_Y").val("<% =cfYear(apdateTargetDateFrom) %>");
        $("#dateTargetDateFrom_M").val("<% =cfMonth(apdateTargetDateFrom) %>");
        $("#dateTargetDateFrom_D").val("<% =cfDay(apdateTargetDateFrom) %>");
        $("#dateTargetDateTo_Y").val("<% =cfYear(apdateTargetDateTo) %>");
        $("#dateTargetDateTo_M").val("<% =cfMonth(apdateTargetDateTo) %>");
        $("#dateTargetDateTo_D").val("<% =cfDay(apdateTargetDateTo) %>");
        $("#divDateFrom").show();
        $("#divDateTo").show();
        $("#lblDateMode").text("月");
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeShokuzaiCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asChangeShokuzaiCodeShiteiMethod() {
    var xShokuzaiCodeShiteiMethod = $("input[name=intShokuzaiCodeShiteiMethod]:checked").val();
    switch (xShokuzaiCodeShiteiMethod) {
    case "<%=G_CON_SHITEI_METHOD_VALUE%>":
    case "<%=G_CON_SHITEI_METHOD_PREFIX_SEARCH%>":
        //値指定 or 前方一致
        $("#strShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
        $("#idShokuzaiCodeTextArea").hide();
        $("#idShokuzaiCodeText").show();
        $("#strShokuzaiCodeTo").val("");
        $("#strShokuzaiCode").val("");
        break;
    case "<%=G_CON_SHITEI_METHOD_MULTIPLE%>":
        //複数指定
        $("#strShokuzaiCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
        $("#idShokuzaiCodeText").hide();
        $("#idShokuzaiCodeTextArea").show();
        $("#strShokuzaiCodeFrom").val("");
        $("#strShokuzaiCodeTo").val("");
        break;
    case "<%=G_CON_SHITEI_METHOD_RANGE%>":
        //範囲指定
        $("#strShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strShokuzaiCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
        $("#idShokuzaiCodeTextArea").hide();
        $("#idShokuzaiCodeText").show();
        $("#strShokuzaiCode").val("");
        break;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asChangeZaikoControl
'*  機能概要    : 企業セレクタ変更時の処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asChangeZaikoControl(vObj) {
    var xCurrentKigyoCd = vObj.value;
    
    if ($("#hidTanaoroshiJisshiKbn_" + xCurrentKigyoCd).val() == 1 ) {
        $("#idBumonSelector_EnableNoConfig").val(0);
    } else {
        $("#idBumonSelector_EnableNoConfig").val(1);
    }
    $("#hidZaikoShimeNengetsu").val($("#hidZaikoShime_" + xCurrentKigyoCd).val());
    $("#hidKessanDay").val($("#hidKessanDay_" + xCurrentKigyoCd).val());
    $("#hidZaikoKanriKikanFrom").val($("#hidZaikoKaitenKikanFrom_" + xCurrentKigyoCd).val());
    $("#hidZaikoKanriKikanTo").val($("#hidZaikoKaitenKikanTo_" + xCurrentKigyoCd).val());
    cfInitialze_Select_idBumonSelector();
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKijunTenpoBumon
'*  機能概要    : 基準店舗変更時の部門連動処理(基準店舗が選択無しの場合に基準部門を空白にする)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asChangeKijunTenpoBumon() {
    if ($("#idTenpoSelector").val() == "0") {
        $("#idBumonSelector").val("");
        $("#idBumonSelector").children().remove();
        $("#idBumonSelector").append($('<option>').html("").val("0"));
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgBackToPreUrl]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    
    switch ($("#hidShoriMode").val()) {
    case "<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>":
        
        <%'パラメータ取得 '%>
        var xDataMap = apKensakuParameter.getDataMap();
        var xTenpoBumonList = [];
        $("#idTenpoBumonSelector").children().each(function(){
            xTenpoBumonList.push($(this).val());
        });
        xDataMap["strTenpoBumonList"] = xTenpoBumonList.join(",");
        xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("*[name=selKigyo] [value= '"+ $("#idKigyoSelector").val() +"']").text());
        xDataMap["intFcMode"] = "<% = apintFcMode %>";

        <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に明細を表示する '%>
        var xCallback = function (vExeKickDateTime) {
            <%'パラメータ取得 '%>
            xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
            asDebugShowMap(xDataMap, "asMeisaiSearch")
        
            <%' 明細Divをクリア '%>
            $("#divMeisai").html("");
            <%' Ajax実行 '%>
            csAspitLoad({
                selector   : "#divMeisai"
                ,name       : "asMeisaiSearch"
                ,procid     : "<%=SESSION("PROCID")%>"
                ,url        : "../tgf480/kensaku_zaiko_kaitenLoad_meisai.asp"
                ,data       : xDataMap
                ,success    : asMeisaiSearch_success
                ,error      : asMeisaiSearch_error
                ,complete   : asMeisaiSearch_complete
            });
        };

        <%' 在庫単価計算共通バッチ実行 '%>
        asKickZaikoTankaBatch("<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>", xDataMap, null, xCallback);
        break;
    case "<% = P_CON_SHORI_MODE_LOSSRATE %>":

        <%'パラメータ取得 '%>
        var xDataMap = apKensakuParameter.getDataMap();
        xDataMap["intMeisaiGyoKbn"] = $("input[name=rdoMeisaiGyoKbn]:checked").val();
        xDataMap["intMeisaiValueKbn"] = $("input[name=rdoMeisaiValueKbn]:checked").val();
        xDataMap["intHyojijun"] = $("#selHyojijun").val();
        xDataMap["intSortMode"] = $("#selSortMode").val();
        xDataMap["lngLossRate"] = $("#txtLossRate").val();
        xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("*[name=selKigyo] [value= '"+ $("#idKigyoSelector").val() +"']").text());
        xDataMap["intFcMode"] = "<% = apintFcMode %>";
        xDataMap["idBumonSelector"] = afAjaxSearch_EscapeSJIS($("#idBumonSelector").val().join());

        <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に明細を表示する '%>
        var xCallback = function (vExeKickDateTime) {
            <%'パラメータ取得 '%>
            xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
            asDebugShowMap(xDataMap, "asMeisaiSearch");
            <%' 明細Divをクリア '%>
            $("#divMeisai").html("");
            <%' Ajax実行 '%>
            csAspitLoad({
                selector   : "#divMeisai"
                ,name       : "asMeisaiSearch"
                ,procid     : "<%=SESSION("PROCID")%>"
                ,url        : "../tgf480/kensaku_loss_rateLoad_meisai.asp"
                ,data       : xDataMap
                ,success    : asMeisaiSearch_success
                ,error      : asMeisaiSearch_error
                ,complete   : asMeisaiSearch_complete
            });
        };
    
        <%' 在庫単価計算共通バッチ実行 '%>
        asKickZaikoTankaBatch("<% = P_CON_SHORI_MODE_LOSSRATE %>", xDataMap, null, xCallback);
        break;
    case "<% = P_CON_SHORI_MODE_NYUSHUKKO %>":

        <%'パラメータ取得 '%>
        if ($("#hidSenniFlg").val() == 1) {
            var xDataMap = {};
            xDataMap["intPreShoriMode"] = $("#hidPreShoriMode").val();
            xDataMap["intSenniFlg"] = 1;
            xDataMap["intShukeiFlg"] = 0;
            xDataMap["intMeisaiGyoKbn"] = $("#hidMeisaiGyoKbn").val();
            xDataMap["intMeisaiValueKbn"] = $("#hidMeisaiValueKbn").val();  
            xDataMap["intTenpoCd"] = $("#hidTenpoCd").val(); 
            xDataMap["intBumonCd"] = $("#hidBumonCd").val();
            xDataMap["strShokuzaiCd"] = $("#hidShokuzaiCd").val();
            xDataMap["strKijunDate"] = $("#hidKijunDate").val();
            xDataMap["intKijunTenpo"] = $("#hidKijunTenpo").val();
            xDataMap["intKijunBumon"] = $("#hidKijunBumon").val();
            xDataMap["strKijunTenpoName"] = afAjaxSearch_EscapeSJIS($("#hidKijunTenpoName").val());
            xDataMap["strKijunBumonName"] = afAjaxSearch_EscapeSJIS($("#hidKijunBumonName").val());
            xDataMap["rdoDateMode"] = $("#hidTargetDateKbn").val();
            xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val();
            xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
        } else {
            $("img[name=imgBackToPreUrl]").hide();
            var xDataMap = apKensakuParameter.getDataMap();
            xDataMap["intMeisaiGyoKbn"] = $("input[name=rdoMeisaiGyoKbn]:checked").val();
            xDataMap["intMeisaiValueKbn"] = $("input[name=rdoMeisaiValueKbn]:checked").val();
            xDataMap["idBumonSelector"] = afAjaxSearch_EscapeSJIS($("#idBumonSelector").val().join());
        }
        xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("*[name=selKigyo] [value= '"+ $("#idKigyoSelector").val() +"']").text());
        xDataMap["intFcMode"] = "<% = apintFcMode %>";

        <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に明細を表示する '%>
        var xCallback = function (vExeKickDateTime) {
            <%'パラメータ取得 '%>
            xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
            asDebugShowMap(xDataMap, "asMeisaiSearch")
            <%' 明細Divをクリア '%>
            $("#divMeisai").html("");
            <%' Ajax実行 '%>
            csAspitLoad({
                selector   : "#divMeisai"
                ,name       : "asMeisaiSearch"
                ,procid     : "<%=SESSION("PROCID")%>"
                ,url        : "../tgf480/kensaku_nyushukkoLoad_meisai.asp"
                ,data       : xDataMap
                ,success    : asMeisaiSearch_success
                ,error      : asMeisaiSearch_error
                ,complete   : asMeisaiSearch_complete
            });
        };

        <%' 在庫単価計算共通バッチ実行 '%>
        asKickZaikoTankaBatch("<% = P_CON_SHORI_MODE_NYUSHUKKO %>", xDataMap, null, xCallback);
        break;
    }
}

function asMeisaiSearch_success(text, status) { 
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("intCurrentPage");
            apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidCurrentPage");
            apMeisaiParameter.addFormDefById("hidMaxPage");
            apMeisaiParameter.addFormDefById("strSourceId");
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% = G_CON_RESULT_CODE_NO_DATA %>:
            <%' データ無し '%>
            afShowMessage("<%= MSG_INF007 %>");
            break;
        case <% = P_CON_RESULT_CODE_SURYO_SHUKEI_ERROR %>:
            afShowMessage("<% = P_CON_RESULT_MSG_NOT_OUTPUT %>");
            break;
        case <% = P_CON_RESULT_CODE_LOSSKBN_SHUKEI_ERROR %>:
            afShowMessage("検索結果が複数の食材の集計値となるため、ロス抽出に\"ロス数\"を指定することができません。");
            break;
        case <% = G_CON_RESULT_CODE_NG %>:
            afShowMessage("<% = MSG_ERR057 %>");
            break;            
        default:
            <%' エラー '%>
            afShowMessage("<%= MSG_ERR001 %>");
            break;
    }
}
function asMeisaiSearch_error(text, status) {
    <%' ajaxエラー '%>
    afShowMessage("<%= MSG_ERR057%>");
    <%If apblnConst_DebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(text);
    $("#divMeisai").show();
    <%End If%>
    <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
    asConsoleLog(text, "asMeisaiSearch");
    if (text.length > 1024) {
        asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
    }
}
function asMeisaiSearch_complete(text, status) {
    $("#hidSenniFlg").val(0);
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch_ZaikoKaiten
'*  機能概要    : 明細再表示処理（在庫回転期間・明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asReDisplay_MeisaiSearch_ZaikoKaiten(vObj) {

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
        }
    }

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdUpdate]").hide();
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["intFcMode"] =  $("#intFcMode").val();
    xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
    xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("#selKigyoName").val());
    xDataMap["hidKijunDate"] = $("#hidKijunDate").val();
    xDataMap["idTenpoSelector"] = $("#intKijunTenpo").val();
    xDataMap["idBumonSelector"] = $("#intKijunBumon").val();
    xDataMap["hidSelTenpoName"] = afAjaxSearch_EscapeSJIS($("#hidSelTenpoName").val());
    xDataMap["hidSelBumonName"] = afAjaxSearch_EscapeSJIS($("#hidSelBumonName").val());
    xDataMap["rdoDateMode"] = $("#intTargetDateKbn").val();
    xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val();
    xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
    xDataMap["hidKijunFrom"] = $("#hidKijunFrom").val();
    xDataMap["strTenpoBumonList"] = $("#strTargetTenpoBumonList").val();
    xDataMap["intExistsKijunDataFlg"] = $("#intExistsKijunDataFlg").val();
    xDataMap["intPreBackFlg"] = $("#intPreBackFlg").val();
    xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
    xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["intPreCurrentPage"] = $("#intPreCurrentPage").val();
    xDataMap["strSourceId"] = $("#strSourceId").val();
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細Divをクリア '%>
    asConsoleLog("明細Divをクリア");
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    asConsoleLog("Ajax実行");
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asReDisplay_MeisaiSearch_ZaikoKaiten"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf480/kensaku_zaiko_kaitenLoad_meisai.asp"
        ,data       : xDataMap
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });

}


<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch_LossRate
'*  機能概要    : 明細再表示処理（ロス率・明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asReDisplay_MeisaiSearch_LossRate(vObj) {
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
        case "imgBtnReDisplay":             <%'再表示'%>

            break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["intFcMode"] =  $("#intFcMode").val();
    xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
    xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("#selKigyoName").val());
    xDataMap["intMeisaiGyoKbn"] = $("#intMeisaiGyoKbn").val();
    xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
    xDataMap["chkKetaFlg"] = 0;
    xDataMap["intShukeiFlg"] = $("#intShukeiFlg").val();
    xDataMap["intTenpoCd"] = $("#intTenpoCd").val(); 
    xDataMap["intBumonCd"] = $("#intBumonCd").val();
    xDataMap["intHyojijun"] = $("#intHyojijun").val();
    xDataMap["intSortMode"] = $("#intSortMode").val();
    xDataMap["strKigyoShokuzaiCd"] = $("#strKigyoShokuzaiCd").val();
    xDataMap["rdoDateMode"] = $("#intTargetDateKbn").val();
    xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val();
    xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
    xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
    xDataMap["strShokuzaiCodeFrom"] = $("#strShokuzaiCodeFrom").val();
    xDataMap["strShokuzaiCodeTo"] = $("#strShokuzaiCodeTo").val();
    xDataMap["strShokuzaiCode"] = $("#strShokuzaiCode").val();
    xDataMap["intShokuzaiCodeShiteiMethod"] = $("#intShokuzaiCodeShiteiMethod").val();
    xDataMap["strShokuzaiName"] = $("#strShokuzaiName").val();
    xDataMap["selLossRateKbn"]  = $("#intLossRateKbn").val();
    xDataMap["lngLossRate"]     = $("#lngLossRate").val();
    xDataMap["selLossRateBorderKbn"] = $("#intLossRateBorderKbn").val();
    xDataMap["rdoLossKubun"] = $("#intLossKubun").val();
    xDataMap["chkMinusLossRateFlg"] = $("#intMinusLossRateFlg").val();
    xDataMap["rdoHanSeihinKubun"] = $("#intHanseihinKbn").val();
    xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
    xDataMap["intBackFlg"] = $("#intBackFlg").val();
    xDataMap["intPreBackFlg"] = $("#intPreBackFlg").val();
    xDataMap["intCurrentPage"] =  xDataMap["hidCurrentPage"];
    xDataMap["intPreCurrentPage"] = $("#intPreCurrentPage").val();
    xDataMap["intPrePreCurrentPage"] = $("#intPrePreCurrentPage").val();
    xDataMap["strSourceId"] = $("#strSourceId").val();
    if (vObj.id == "imgBtnReDisplay") {
        xDataMap["intMeisaiGyoKbn"] = $("#selMeisaiGyoKbn").val();
        xDataMap["intMeisaiValueKbn"] = $("#selMeisaiValueKbn").val();    
        xDataMap["intHyojijun"] = $("#selHyojijun_Search").val();
        xDataMap["intSortMode"] = $("#selSortMode_Search").val();
        xDataMap["intCurrentPage"] = 1;
    }
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細Divをクリア '%>
    asConsoleLog("明細Divをクリア");
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    asConsoleLog("Ajax実行");
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asMeisaiSearch"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf480/kensaku_loss_rateLoad_meisai.asp"
        ,data       : xDataMap
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });

}

<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MeisaiSearch_Nyushukko
'*  機能概要    : 明細再表示処理（入出庫一覧・明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asReDisplay_MeisaiSearch_Nyushukko(vObj) {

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
        case "imgBtnReDisplay":             <%'再表示'%>
            break;            
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    asConsoleLog("パラメータ取得");
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["intFcMode"] =  $("#intFcMode").val();
    xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
    xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("#selKigyoName").val());
    xDataMap["intMeisaiGyoKbn"] = $("#intMeisaiGyoKbn").val();
    xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
    xDataMap["chkKetaFlg"] = 0;
    xDataMap["intShukeiFlg"] = $("#intShukeiFlg").val();
    xDataMap["intTenpoCd"] = $("#intTenpoCd").val(); 
    xDataMap["intBumonCd"] = $("#intBumonCd").val();
    xDataMap["strKigyoShokuzaiCd"] = $("#strKigyoShokuzaiCd").val();
    xDataMap["intKijunTenpo"] = $("#intKijunTenpo").val();
    xDataMap["intKijunBumon"] = $("#intKijunBumon").val();
    xDataMap["strKijunTenpoName"] = afAjaxSearch_EscapeSJIS($("#strKijunTenpoName").val());
    xDataMap["strKijunBumonName"] = afAjaxSearch_EscapeSJIS($("#strKijunBumonName").val());
    xDataMap["hidKijunFrom"]    = $("#strKijunFrom").val();
    xDataMap["hidKijunDate"] = $("#strKijunDate").val();
    xDataMap["rdoPreDateMode"] = $("#intPreTargetDateKbn").val();
    xDataMap["rdoDateMode"] = $("#intTargetDateKbn").val();
    xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val(); 
    xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
    xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
    xDataMap["strShokuzaiCodeFrom"] = $("#strShokuzaiCodeFrom").val();
    xDataMap["strShokuzaiCodeTo"] = $("#strShokuzaiCodeTo").val();
    xDataMap["strShokuzaiCode"] = $("#strShokuzaiCode").val();
    xDataMap["intShokuzaiCodeShiteiMethod"] = $("#intShokuzaiCodeShiteiMethod").val();
    xDataMap["strShokuzaiName"] = $("#strShokuzaiName").val();
    xDataMap["selLossRateKbn"] = $("#intLossRateKbn").val();
    xDataMap["lngLossRate"] = $("#lngLossRate").val();
    xDataMap["selLossRateBorderKbn"] = $("#intLossRateBorderKbn").val();
    xDataMap["rdoLossKubun"] = $("#intLossKubun").val();
    xDataMap["chkMinusLossRateFlg"] = $("#intMinusLossRateFlg").val();
    xDataMap["rdoHanSeihinKubun"] = $("#intHanseihinKbn").val();
    xDataMap["intExistsKijunDataFlg"] = $("#intExistsKijunDataFlg").val();
    xDataMap["intPreShoriMode"] = $("#intPreShoriMode").val();
    xDataMap["intDisplayCount"] = xDataMap["intMeisaiDisplayCount"];
    xDataMap["intBackFlg"] = $("#intBackFlg").val();
    xDataMap["intPreBackFlg"] = $("#intPreBackFlg").val();
    xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["intPreCurrentPage"] = $("#intPreCurrentPage").val();
    xDataMap["intPrePreCurrentPage"] = $("#intPrePreCurrentPage").val();
    xDataMap["strSourceId"] = $("#strSourceId").val();
    if (vObj.id == "imgBtnReDisplay") {
        xDataMap["intMeisaiGyoKbn"] = $("#selMeisaiGyoKbn").val();
        xDataMap["intMeisaiValueKbn"] = $("#selMeisaiValueKbn").val();    
        xDataMap["intCurrentPage"] = 1;
    }
    asConsoleLog("パラメータ取得完了");
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細Divをクリア '%>
    asConsoleLog("明細Divをクリア");
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    asConsoleLog("Ajax実行");
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asReDisplay_MeisaiSearch_Nyushukko"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf480/kensaku_nyushukkoLoad_meisai.asp"
        ,data       : xDataMap
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });

}


<%'
'************************************************************************
'*  JS関数名    : asMoveMeisai_LossRate
'*  機能概要    : 明細画面（ロス率・集計なし）に遷移
'*  引数        : vIdx : 選択Index
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMoveMeisai_LossRate(vIdx) {
    
    <%'集計なし画面からリンクを押す場合'%>
    if ($("#intShukeiFlg").val() == 0) {
        if ($("#selMeisaiGyoKbn").val() == "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>") {
            asMoveFromLossRateToNyuShukko($("#intTenpoCd").val(), $("#intBumonCd").val(), $("#strShokuzaiCode_" + vIdx).val());
        } else {
            asMoveFromLossRateToNyuShukko($("#intTenpoCode_" + vIdx).val(), $("#intBumonCode_" + vIdx).val(), $("#strKigyoShokuzaiCd").val());
        }
    } else {
        <%' 明細Div・コマンドボタンを非表示 '%>
        $("#divMeisai").hide();
        $("img[name=imgBackToPreUrl]").show();
        
        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow();

        <%'パラメータ取得 '%>
        var xDataMap = {};
        xDataMap["strLogName"] = $("#strLogName").val();
        xDataMap["intFcMode"] =  $("#intFcMode").val();
        xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
        xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("#selKigyoName").val());
        xDataMap["strWorkCreateDate"] = $("#strWorkCreateDate").val();
        xDataMap["intShukeiFlg"] = 0;
        xDataMap["intBackFlg"] = 1;
        xDataMap["intPreBackFlg"] = 1;
        xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
        xDataMap["rdoDateMode"] = $("#intTargetDateKbn").val();
        xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val(); 
        xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
        xDataMap["intHyojijun"] = $("#intHyojijun").val();
        xDataMap["intSortMode"] = $("#intSortMode").val();
        xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
        xDataMap["strShokuzaiCodeFrom"] = $("#strShokuzaiCodeFrom").val();
        xDataMap["strShokuzaiCodeTo"] = $("#strShokuzaiCodeTo").val();
        xDataMap["strShokuzaiCode"] = $("#strShokuzaiCode").val();
        xDataMap["intShokuzaiCodeShiteiMethod"] = $("#intShokuzaiCodeShiteiMethod").val();
        xDataMap["strShokuzaiName"] = $("#strShokuzaiName").val();
        xDataMap["selLossRateKbn"]  = $("#intLossRateKbn").val();
        xDataMap["lngLossRate"]     = $("#lngLossRate").val();
        xDataMap["selLossRateBorderKbn"] = $("#intLossRateBorderKbn").val();
        xDataMap["rdoLossKubun"] = $("#intLossKubun").val();
        xDataMap["chkMinusLossRateFlg"] = $("#intMinusLossRateFlg").val();
        xDataMap["rdoHanSeihinKubun"] = $("#intHanseihinKbn").val();
        xDataMap["intPreShoriMode"] = $("#intPreShoriMode").val();
        xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
        xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
        xDataMap["intPrePreCurrentPage"] = $("#intCurrentPage").val();
        xDataMap["strSourceId"] = "Link";
        if ($("#selMeisaiGyoKbn").val() == "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>") {
            xDataMap["intMeisaiGyoKbn"] = "<% = P_CON_KBN_MEISAI_GYO_TENPOBUMON %>";
            xDataMap["strKigyoShokuzaiCd"] = $("#strShokuzaiCode_" + vIdx).val();
        } else {
            xDataMap["intMeisaiGyoKbn"] = "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>";
            xDataMap["intTenpoCd"] = $("#intTenpoCode_" + vIdx).val();
            xDataMap["intBumonCd"] = $("#intBumonCode_" + vIdx).val();
        }
        asDebugShowMap(xDataMap, "asMeisaiSearch")
        <%' 明細Divをクリア '%>
        $("#divMeisai").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#divMeisai"
            ,name       : "asMoveMeisai_LossRate"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgf480/kensaku_loss_rateLoad_meisai.asp"
            ,data       : xDataMap
            ,success    : function(text, status) {
                switch ($("#hidMeisaiSearchResult").val() - 0) {
                    case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
                        <%'明細Div・コマンドボタンを表示 '%>
                        $("#divMeisai").show();
                        <%'明細ParameterObjの初期化 '%>
                        asConsoleLog("明細ParameterObjの初期化");
                        apMeisaiParameter.initialize();
                        apMeisaiParameter.addFormDefById("intCurrentPage");
                        apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
                        apMeisaiParameter.addFormDefById("strWorkCreateDate");
                        apMeisaiParameter.addFormDefById("lngRecordCnt");
                        apMeisaiParameter.addFormDefById("hidCurrentPage");
                        apMeisaiParameter.addFormDefById("hidMaxPage");
                        apMeisaiParameter.addFormDefById("strSourceId");
                        asConsoleLog("明細ParameterObjの初期化完了");
                        break;
                    case <% = G_CON_RESULT_CODE_NO_DATA %>:
                        <%' データ無し '%>
                        afShowMessage("<%= MSG_INF007 %>");
                        break;
                    case <% = G_CON_RESULT_CODE_NG %>:
                        afShowMessage("<% = MSG_ERR057 %>");
                        break;            
                    default:
                        <%' エラー '%>
                        afShowMessage("<%= MSG_ERR001 %>");
                        break;
                }
            }
            ,error      : function(text, status) {
                <%' ajaxエラー '%>
                afShowMessage("<%= MSG_ERR057%>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(text);
                $("#divMeisai").show();
                <%End If%>
                <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
                asConsoleLog(text, "asMeisaiSearch");
                if (text.length > 1024) {
                    asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
                }
            }
            ,complete   : function(text, status) {
                <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
                asToggleDivKensaku(false);
                afAjaxWaitHide();
            }
        });
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMoveMeisai
'*  機能概要    : 明細画面（入出庫一覧・集計なし）に遷移
'*  引数        : vIdx : 選択値Index
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMoveMeisai(vIdx) {
    
    <%'集計なし画面からリンクを押す場合'%>
    if ($("#intShukeiFlg").val() == 0 || $("#intShukeiFlg").val() == undefined) {
        <%'帳票を表示%>
        asMeisaiPreview_ShukeiNone(vIdx)
        return false;
    }
    
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgBackToPreUrl]").show();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    
    <%'パラメータ取得 '%>
    var xDataMap = {};
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["intFcMode"] =  $("#intFcMode").val();
    xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
    xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("#selKigyoName").val());
    xDataMap["strWorkCreateDate"] = $("#strWorkCreateDate").val();
    xDataMap["intShukeiFlg"] = 0;
    xDataMap["intBackFlg"] = 1;
    xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
    xDataMap["rdoDateMode"] = $("#intTargetDateKbn").val();
    xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val(); 
    xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
    xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
    xDataMap["rdoLossKubun"] = $("#intLossKubun").val();
    xDataMap["rdoHanSeihinKubun"] = $("#intHanseihinKbn").val();
    xDataMap["intPreShoriMode"] = $("#intPreShoriMode").val();
    xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
    xDataMap["intCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["intPreCurrentPage"] = $("#intCurrentPage").val();
    xDataMap["strSourceId"] = "Link";
    if ($("#selMeisaiGyoKbn").val() == "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>") {
        xDataMap["intMeisaiGyoKbn"] = "<% = P_CON_KBN_MEISAI_GYO_TENPOBUMON %>";
        xDataMap["strKigyoShokuzaiCd"] = $("#strShokuzaiCode_" + vIdx).val();
    } else {
        xDataMap["intMeisaiGyoKbn"] = "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>";
        xDataMap["intTenpoCd"] = $("#intTenpoCode_" + vIdx).val();
        xDataMap["intBumonCd"] = $("#intBumonCode_" + vIdx).val();
    }
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asMoveMeisai"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf480/kensaku_nyushukkoLoad_meisai.asp"
        ,data       : xDataMap
        ,success    : function(text, status) {
            switch ($("#hidMeisaiSearchResult").val() - 0) {
                case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
                    <%'明細Div・コマンドボタンを表示 '%>
                    $("#divMeisai").show();
                    <%'明細ParameterObjの初期化 '%>
                    asConsoleLog("明細ParameterObjの初期化");
                    apMeisaiParameter.initialize();
                    apMeisaiParameter.addFormDefById("intCurrentPage");
                    apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
                    apMeisaiParameter.addFormDefById("strWorkCreateDate");
                    apMeisaiParameter.addFormDefById("lngRecordCnt");
                    apMeisaiParameter.addFormDefById("hidCurrentPage");
                    apMeisaiParameter.addFormDefById("hidMaxPage");
                    apMeisaiParameter.addFormDefById("strSourceId");

                    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;

                    asConsoleLog("明細ParameterObjの初期化完了");
                    break;
                case <% = G_CON_RESULT_CODE_NO_DATA %>:
                    <%' データ無し '%>
                    afShowMessage("<%= MSG_INF007 %>");
                    break;
                case <% = G_CON_RESULT_CODE_NG %>:
                    afShowMessage("<% = MSG_ERR057 %>");
                    break;            
                default:
                    <%' エラー '%>
                    afShowMessage("<%= MSG_ERR001 %>");
                    break;
            }
        }
        ,error      : function(text, status) {
            <%' ajaxエラー '%>
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(text);
            $("#divMeisai").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(text, "asMeisaiSearch");
            if (text.length > 1024) {
                asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
            }
        }
        ,complete   : function(text, status) {
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asShowFurikaeDenpyo
'*  機能概要    : 振替伝票画面を表示する(在庫回転期間→振替伝票)
'*  引数        : vKigyoCd          : 企業CD
'*              : vKijunTenpo       : 基準店舗CD
'*              : vKijunBumon       : 基準部門CD
'*              : vShiteiTenpo      : 指定店舗CD
'*              : vShiteiBumon      : 指定部門CD
'*              : vFurikaebi        : 振替日
'*              : vShokuzaiCdList   : 企業食材CDリスト
'*              : vShokuzaiNmList   : 企業食材名称リスト
'*              : vShokuzaiTaniList : 企業食材単位リスト
'*              : vShokuzaiTankaList: 企業食材単価リスト
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asShowFurikaeDenpyo(vKigyoCd, vKijunTenpo, vKijunBumon, vShiteiTenpo, vShiteiBumon ,vFurikaebi, vShokuzaiCdList, vShokuzaiNmList, vShokuzaiTaniList, vShokuzaiTankaList) {

    var xShokuzaiTbl = vShokuzaiCdList.split(",");
    if (xShokuzaiTbl.length >= 100) {
        alert("振替伝票登録が可能な食材数をオーバーしています。\n食材数が100未満となるよう絞込を行って下さい。");
        return false;
    }
    
    if (apPopupWindow != null && !apPopupWindow.closed) {
        apPopupWindow.close();
    }
    apPopupWindow
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTGF430"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");

    $("#TransitFlag_TGF430").val(1);    
    $("#MotoTenpo_TGF430").val(vKijunTenpo);
    $("#MotoBumon_TGF430").val(vKijunBumon);
    $("#SakiTenpo_TGF430").val(vShiteiTenpo);
    $("#SakiBumon_TGF430").val(vShiteiBumon);
    $("#Furikaebi_TGF430").val(vFurikaebi);

    $("#ShokuzaiCdList_TGF430").val(vShokuzaiCdList);
    $("#ShokuzaiNmList_TGF430").val(vShokuzaiNmList);
    $("#ShokuzaiTaniList_TGF430").val(vShokuzaiTaniList);
    $("#ShokuzaiTankaList_TGF430").val(vShokuzaiTankaList);

    $("#hidPhase_TGF430").val(1);
    $("#hidStartMode_TGF430").val(2); 
    formSubmitTGF430.submit();
}

 
<%'
'************************************************************************
'*  JS関数名    : asMoveNyuShukko
'*  機能概要    : 入出庫一覧画面に遷移する(在庫回転期間→入出庫一覧)
'*  引数        : vTenpoCd : 店舗CD
'*              : vBumonCd : 部門CD
'*              : vShokuzaiCd : 企業食材CD
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMoveNyuShukko(vTenpoCd, vBumonCd, vShokuzaiCd) {

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%'パラメータ取得 '%>
    var xDataMap = {};
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["intFcMode"] =  $("#intFcMode").val();
    xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
    xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("#selKigyoName").val());
    xDataMap["strWorkCreateDate"] = $("#strWorkCreateDate").val();
    xDataMap["intKijunTenpo"] = $("#intKijunTenpo").val();
    xDataMap["intKijunBumon"] = $("#intKijunBumon").val();
    xDataMap["strKijunTenpoName"] = afAjaxSearch_EscapeSJIS($("#strKijunTenpoName").val());
    xDataMap["strKijunBumonName"] = afAjaxSearch_EscapeSJIS($("#strKijunBumonName").val());
    xDataMap["intShukeiFlg"] = 0;
    xDataMap["intBackFlg"] = 1;
    xDataMap["intPreBackFlg"] = 1;
    xDataMap["strKigyoShokuzaiCd"] = vShokuzaiCd;
    xDataMap["intTenpoCd"] = vTenpoCd;
    xDataMap["intBumonCd"] = vBumonCd;
    xDataMap["intMeisaiGyoKbn"] = $("#intMeisaiGyoKbn").val();
    xDataMap["intMeisaiValueKbn"] = "<% = P_CON_KBN_MEISAI_VALUE_AMOUNT %>";
    xDataMap["rdoPreDateMode"] = $("#intTargetDateKbn").val();
    xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val();
    xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
    xDataMap["hidKijunFrom"]    = $("#hidKijunFrom").val();
    xDataMap["hidKijunDate"] = $("#hidKijunDate").val();
    xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
    xDataMap["strShokuzaiCodeFrom"] = $("#strShokuzaiCodeFrom").val();
    xDataMap["strShokuzaiCodeTo"] = $("#strShokuzaiCodeTo").val();
    xDataMap["strShokuzaiCode"] = $("#strShokuzaiCode").val();
    xDataMap["intShokuzaiCodeShiteiMethod"] = $("#intShokuzaiCodeShiteiMethod").val();
    xDataMap["strShokuzaiName"] = $("#strShokuzaiName").val();
    xDataMap["strTargetTenpoBumonList"] = $("#strTargetTenpoBumonList").val();
    xDataMap["intHyojijun"] = $("#intHyojijun").val();
    xDataMap["intSortMode"] = $("#intSortMode").val();
    xDataMap["intExistsKijunDataFlg"] = $("#intExistsKijunDataFlg").val();
    xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
    xDataMap["intPreCurrentPage"] = $("#intCurrentPage").val();
    xDataMap["intPreShoriMode"] = "<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>";
    xDataMap["strSourceId"] = "Link";
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asMoveNyuShukko"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgf480/kensaku_nyushukkoLoad_meisai.asp"
        ,data       : xDataMap
        ,success    : function(text, status) {
            switch ($("#hidMeisaiSearchResult").val() - 0) {
                case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
                    <%'明細Div・コマンドボタンを表示 '%>
                    $("#divMeisai").show();
                    <%'明細ParameterObjの初期化 '%>
                    asConsoleLog("明細ParameterObjの初期化");
                    apMeisaiParameter.initialize();
                    apMeisaiParameter.addFormDefById("intCurrentPage");
                    apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
                    apMeisaiParameter.addFormDefById("strWorkCreateDate");
                    apMeisaiParameter.addFormDefById("lngRecordCnt");
                    apMeisaiParameter.addFormDefById("hidCurrentPage");
                    apMeisaiParameter.addFormDefById("hidMaxPage");
                    apMeisaiParameter.addFormDefById("strSourceId");
                    var xlngResultCnt = $("#lngShokuzaiCnt").val() - 0;
                    for (var xIdx = 0; xIdx < xlngResultCnt ; xIdx++) {
                        apMeisaiParameter.addFormDefById("strShokuzaiCode_" + xIdx);
                        apMeisaiParameter.addFormDefById("strShokuzaiName_" + xIdx);
                    }
                    asConsoleLog("明細ParameterObjの初期化完了");
                    break;
                case <% = G_CON_RESULT_CODE_NO_DATA %>:
                    <%' データ無し '%>
                    afShowMessage("<%= MSG_INF007 %>");
                    break;
                case <% = G_CON_RESULT_CODE_NG %>:
                    afShowMessage("<% = MSG_ERR057 %>");
                    break;            
                default:
                    <%' エラー '%>
                    afShowMessage("<%= MSG_ERR001 %>");
                    break;
            }
        }
        ,error      : function(text, status) {
            <%' ajaxエラー '%>
            afShowMessage("<%= MSG_ERR057%>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(text);
            $("#divMeisai").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(text, "asMeisaiSearch");
            if (text.length > 1024) {
                asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
            }
        }
        ,complete   : function(text, status) {
            $("img[name=imgBackToPreUrl]").show();
            $("#hidSenniFlg").val(0);
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asMoveFromLossRateToNyuShukko
'*  機能概要    : 入出庫一覧画面に遷移する(ロス率→入出庫一覧)
'*  引数        : vTenpoCd    : 店舗CD
'*  引数        : vBumonCd    : 部門CD
'*  引数        : vShokuzaiCd : 食材CD
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asMoveFromLossRateToNyuShukko(vTenpoCd, vBumonCd, vShokuzaiCd) {

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%'パラメータ取得 '%>
    var xDataMap = {};
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["intFcMode"] =  $("#intFcMode").val();
    xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
    xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("#selKigyoName").val());
    xDataMap["strWorkCreateDate"] = $("#strWorkCreateDate").val();
    xDataMap["hidSenniFlg"] = 1;
    xDataMap["intBackFlg"] = 1;
    xDataMap["intShukeiFlg"] = 0;
    xDataMap["strKigyoShokuzaiCd"] = vShokuzaiCd;
    xDataMap["intTenpoCd"] = vTenpoCd;
    xDataMap["intBumonCd"] = vBumonCd;
    if($("#intMeisaiGyoKbn").val() == "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>") {
        xDataMap["intMeisaiGyoKbn"] = "<% = P_CON_KBN_MEISAI_GYO_TENPOBUMON %>"
    } else {
        xDataMap["intMeisaiGyoKbn"] = "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>"
    }
    xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
    xDataMap["rdoDateMode"] = $("#intTargetDateKbn").val();
    xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val();
    xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
    xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
    xDataMap["strShokuzaiCodeFrom"] = $("#strShokuzaiCodeFrom").val();
    xDataMap["strShokuzaiCodeTo"] = $("#strShokuzaiCodeTo").val();
    xDataMap["strShokuzaiCode"] = $("#strShokuzaiCode").val();
    xDataMap["intShokuzaiCodeShiteiMethod"] = $("#intShokuzaiCodeShiteiMethod").val();
    xDataMap["strShokuzaiName"] = $("#strShokuzaiName").val();
    xDataMap["selLossRateKbn"]  = $("#intLossRateKbn").val();
    xDataMap["lngLossRate"]     = $("#lngLossRate").val();
    xDataMap["selLossRateBorderKbn"] = $("#intLossRateBorderKbn").val();
    xDataMap["chkMinusLossRateFlg"] = $("#intMinusLossRateFlg").val();
    xDataMap["intHyojijun"] = $("#intHyojijun").val();
    xDataMap["intSortMode"] = $("#intSortMode").val();
    xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
    xDataMap["lngPreRecordCnt"] = $("#lngPreRecordCnt").val();
    xDataMap["intPreCurrentPage"] = $("#intCurrentPage").val();
    xDataMap["intPrePreCurrentPage"] = $("#intPrePreCurrentPage").val();
    xDataMap["intPreBackFlg"] = $("#intPreBackFlg").val();
    xDataMap["strSourceId"] = "Link";
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#divMeisai"
            ,name       : "asMoveFromLossRateToNyuShukko"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgf480/kensaku_nyushukkoLoad_meisai.asp"
            ,data       : xDataMap
            ,success    : function(text, status) {
                switch ($("#hidMeisaiSearchResult").val() - 0) {
                    case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
                        <%'明細Div・コマンドボタンを表示 '%>
                        $("#divMeisai").show();
                        <%'明細ParameterObjの初期化 '%>
                        asConsoleLog("明細ParameterObjの初期化");
                        apMeisaiParameter.initialize();
                        apMeisaiParameter.addFormDefById("intCurrentPage");
                        apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
                        apMeisaiParameter.addFormDefById("strWorkCreateDate");
                        apMeisaiParameter.addFormDefById("lngRecordCnt");
                        apMeisaiParameter.addFormDefById("hidCurrentPage");
                        apMeisaiParameter.addFormDefById("hidMaxPage");
                        apMeisaiParameter.addFormDefById("strSourceId");

                        asConsoleLog("明細ParameterObjの初期化完了");
                        break;
                    case <% = G_CON_RESULT_CODE_NO_DATA %>:
                        <%' データ無し '%>
                        afShowMessage("<%= MSG_INF007 %>");
                        break;
                    case <% = G_CON_RESULT_CODE_NG %>:
                        afShowMessage("<% = MSG_ERR057 %>");
                        break;            
                    default:
                        <%' エラー '%>
                        afShowMessage("<%= MSG_ERR001 %>");
                        break;
                }
            }
            ,error      : function(text, status) {
                <%' ajaxエラー '%>
                afShowMessage("<%= MSG_ERR057%>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(text);
                $("#divMeisai").show();
                <%End If%>
                <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
                asConsoleLog(text, "asMeisaiSearch");
                if (text.length > 1024) {
                    asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
                }
            }
            ,complete   : function(text, status) {
                $("#hidSenniFlg").val(0);
                <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
                $("img[name=imgBackToPreUrl]").show();
                asToggleDivKensaku(false);
                afAjaxWaitHide();
            }
        });
}

<%'
'************************************************************************
'*  JS関数名    : asGetTargetTenpoBumonSelect
'*  機能概要    : 対象店舗部門の初期表示取得処理
'*  引数        :
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asGetTargetTenpoBumonSelect() {
    <%' ajaxWait画像を表示 '%>
    asConsoleLog("ajaxWait画像を表示");
    afAjaxWaitShow();
    var xDataMap = {};
    xDataMap["lngSelKigyoCd"] = $("#idKigyoSelector").val();
    xDataMap["intSelTenpoCd"] = $("#idTenpoSelector").val();
    xDataMap["intSelBumonCd"] = $("#idBumonSelector").val();
    <%' 明細Divをクリア '%>
    asConsoleLog("明細Divをクリア");
    $("#idTenpoBumonSelector").html("");
 
    if ( $("#idBumonSelector").val() != 0 || $("#idBumonSelector").children().length == 1 ) {
        asConsoleLog("Ajax実行");
        csAspitLoad({
            selector   : "#idTenpoBumonSelector"
            ,name       : "asGetTargetTenpoBumonSelect"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgf480/tenpobumon/TenpoBumonInit_ajax.asp"
            ,data       : xDataMap
            ,success    : function(text, status) {
                switch (text) {
                    case "<% = G_CON_RESULT_CODE_NG %>":
                        $("#idSearchLayer").hide();
                        $("#frmKensaku").hide();
                        afShowMessage("<% = MSG_ERR057 %>");
                        break;            
                    case "<% = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE %>":
                        $("#idSearchLayer").hide();
                        $("#frmKensaku").hide();
                        afShowMessage("<% = MSG_ERR001 %>");
                        break;
                    default:
                }
            }
            ,error      : function(text, status) {
                <%' ajaxエラー '%>
                afShowMessage("<%= MSG_ERR057%>");
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(text);
                $("#divMeisai").show();
                <%End If%>
                <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
                asConsoleLog(text, "asUpdate_Meisai");
                if (text.length > 1024) {
                    asConsoleLog(text.substr(text.length - 1024), "asUpdate_Meisai");
                }
            }
            ,complete   : function(text, status) {
                <%'ajaxWait画面非表示化'%>
                afAjaxWaitHide();
            }
        });

    } else {
        asConsoleLog("ajaxWait画像を非表示");
        afAjaxWaitHide();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDeleteTenpo
'*  機能概要    : 表示対象店舗部門削除処理
'*  引数        : 
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asDeleteTenpo () {
    $('#idTenpoBumonSelector > option:selected').remove();
}



<%'
'************************************************************************
'*  JS関数名    : asShowMeisai_FurikaeDenpyo
'*  機能概要    : 振替伝票に遷移
'*  引数        : jTransitFlag      : 遷移フラグ
'*              : jFurikaebiFrom    : 振替日From
'*              : jFurikaebiTo      : 振替日To
'*              : jShokuzaiCd       : 食材CD
'*              : jMotoTempo        : 振替元店舗CD
'*              : jMotoBumon        : 振替元部門CD
'*              : jSakiTempo        : 振替先店舗CD
'*              : jSakiBumon        : 振替先部門CD

'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asShowMeisai_FurikaeDenpyo(jTransitFlag,jFurikaebiFrom,jFurikaebiTo,jShokuzaiCd,jMotoTenpo,jSakiTenpo,jMotoBumon,jSakiBumon){
    
    if (apPopupWindow != null && !apPopupWindow.closed) {
        apPopupWindow.close();
    }
    apPopupWindow
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTGF430"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");

    $("#TransitFlag_TGF430").val(jTransitFlag);
    $("#FurikaebiFrom_TGF430").val(jFurikaebiFrom);
    $("#FurikaebiTo_TGF430").val(jFurikaebiTo);
    $("#MotoTenpo_TGF430").val(jMotoTenpo);
    $("#MotoBumon_TGF430").val(jMotoBumon);
    $("#SakiTenpo_TGF430").val(jSakiTenpo);
    $("#SakiBumon_TGF430").val(jSakiBumon);
    
    $("#ShokuzaiCd_TGF430").val(jShokuzaiCd);
    $("#hidPhase_TGF430").val(0);
    $("#hidStartMode_TGF430").val(2);
    document.formSubmitTGF430.submit();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMeisai_HanseihinSeisan
'*  機能概要    : 半製品生産に遷移
'*  引数        : jTransitFlag  : 遷移フラグ
'*  引数        : jSeisanbi     : 生産日
'*  引数        : jTempo        : 店舗CD
'*  引数        : jBumon        : 部門CD
'*  引数        : jShokuzaiCd   : 食材CD
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asShowMeisai_HanseihinSeisan(jTransitFlag,jHaikibi,jTempo,jBumon,jShokuzaiCd){
    
    if (apPopupWindow != null && !apPopupWindow.closed) {
        apPopupWindow.close();
    }
    apPopupWindow
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTGF410"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");

    $("#TransitFlag_TGF410").val(jTransitFlag);
    $("#Seisanbi_TGF410").val(jHaikibi);
    $("#Tenpo_TGF410").val(jTempo);
    $("#Bumon_TGF410").val(jBumon);
    $("#ShokuzaiCd_TGF410").val(jShokuzaiCd);
    $("#hidStartMode_TGF410").val(2);
    document.formSubmitTGF410.submit();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMeisai_HaikiIchiran
'*  機能概要    : 廃棄一覧に遷移
'*  引数        : jHaikibiFrom  : 廃棄日From
'*  引数        : jHaikibiTo    : 廃棄日To
'*  引数        : jTempo        : 店舗CD
'*  引数        : jBumon        : 部門CD
'*  引数        : jShokuzaiCd   : 食材CD
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asShowMeisai_HaikiIchiran(jHaikibiFrom,jHaikibiTo,jTempo,jBumon,jShokuzaiCd){
    
    if (apPopupWindow != null && !apPopupWindow.closed) {
        apPopupWindow.close();
    }
    apPopupWindow
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTGF440"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");

    $("#TransitFlag_TGF440").val(2);
    $("#HaikibiFrom_TGF440").val(jHaikibiFrom);
    $("#HaikibiTo_TGF440").val(jHaikibiTo);
    $("#Tenpo_TGF440").val(jTempo);
    $("#Bumon_TGF440").val(jBumon);
    $("#ShokuzaiCd_TGF440").val(jShokuzaiCd);
    $("#hidStartMode_TGF440").val(2);
    document.formSubmitTGF440.submit();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMeisai_TanaoroshiNyuryoku
'*  機能概要    : 棚卸入力に遷移
'*  引数        : vTanaoroshiDate   : 棚卸実施日
'*              : vKigyoCd          : 企業CD
'*              : vTenpoIdx         : 店舗INDEX
'*              : vBumonCd          : 部門CD
'*              : vShokuzaiCd       : 企業食材CD
'*              : vShokuzaiCdMethod : 企業食材CD(指定条件)
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asShowMeisai_TanaoroshiNyuryoku(vTanaoroshiDate, vKigyoCd, vTenpoIdx, vBumonCd, vShokuzaiCd, vShokuzaiMethod){

    if (apPopupWindow != null && !apPopupWindow.closed) {
        apPopupWindow.close();
    }
    apPopupWindow
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowTGF200"
                    , "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    
    $("#hidPageMove_TGF200").val(1);
    $("#dateTanaoroshiDate_TGF200").val(vTanaoroshiDate);
    $("#lngKigyo_TGF200").val(vKigyoCd);
    $("#intTenpo_TGF200").val(vTenpoIdx);
    $("#intBumon_TGF200").val(vBumonCd);
    $("#strKigyoShokuzaiCodeFrom_TGF200").val(vShokuzaiCd);
    $("#intKigyoShokuzaiCodeMethod_TGF200").val(vShokuzaiMethod);
    document.formSubmitTGF200.submit();

}

<%'
'************************************************************************
'*  JS関数名    : asBackToPreURL
'*  機能概要    : 戻るボタン押下時の処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asBackToPreURL() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgBackToPreUrl]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    switch($("#hidShoriMode").val()) {
    case "<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>":
        <%'パラメータ取得 '%>
        var xDataMap = {};
        xDataMap["strLogName"] = $("#strLogName").val();
        xDataMap["intFcMode"] =  $("#intFcMode").val();
        xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
        xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("#selKigyoName").val());
        xDataMap["strWorkCreateDate"] = $("#strWorkCreateDate").val();
        xDataMap["intBackFlg"] = 0;
        xDataMap["idTenpoSelector"] = $("#intKijunTenpo").val();
        xDataMap["idBumonSelector"] = $("#intKijunBumon").val();
        xDataMap["hidSelTenpoName"] = afAjaxSearch_EscapeSJIS($("#strKijunTenpoName").val());
        xDataMap["hidSelBumonName"] = afAjaxSearch_EscapeSJIS($("#strKijunBumonName").val());
        
        xDataMap["hidKijunFrom"] = $("#strKijunFrom").val();
        xDataMap["hidKijunDate"] = $("#strKijunDate").val();
        xDataMap["rdoDateMode"] = $("#intPreTargetDateKbn").val();
        xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val();
        xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
        xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
        xDataMap["strShokuzaiCodeFrom"] = $("#strShokuzaiCodeFrom").val();
        xDataMap["strShokuzaiCodeTo"] = $("#strShokuzaiCodeTo").val();
        xDataMap["strShokuzaiCode"] = $("#strShokuzaiCode").val();
        xDataMap["intShokuzaiCodeShiteiMethod"] = $("#intShokuzaiCodeShiteiMethod").val();
        xDataMap["strShokuzaiName"] = $("#strShokuzaiName").val();
        xDataMap["strTenpoBumonList"] = $("#strTargetTenpoBumonList").val();
        xDataMap["rdoHanSeihinKubun"] = $("#intHanseihinKbn").val();
        xDataMap["intExistsKijunDataFlg"] = $("#intExistsKijunDataFlg").val();
        xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
        xDataMap["intCurrentPage"] = $("#intPreCurrentPage").val();
        xDataMap["strSourceId"] = "imgBackToPreUrl";
        asDebugShowMap(xDataMap, "asMeisaiSearch")
        <%' 明細Divをクリア '%>
        $("#divMeisai").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#divMeisai"
            ,name       : "asBackToPreURL"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgf480/kensaku_zaiko_kaitenLoad_meisai.asp"
            ,data       : xDataMap
            ,success    : asBackToPreURL_success
            ,error      : asBackToPreURL_error
            ,complete   : asBackToPreURL_complete
        });
        break;
    case "<% = P_CON_SHORI_MODE_LOSSRATE %>":
        <%'パラメータ取得 '%>
        var xDataMap = {};
        xDataMap["strLogName"] = $("#strLogName").val();
        xDataMap["intFcMode"] =  $("#intFcMode").val();
        xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
        xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("#selKigyoName").val());
        xDataMap["strWorkCreateDate"] = $("#strWorkCreateDate").val();
        xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val(); 
        xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
        xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
        xDataMap["rdoDateMode"] = $("#intTargetDateKbn").val();
        xDataMap["intHyojijun"] = $("#intHyojijun").val();
        xDataMap["intSortMode"] = $("#intSortMode").val();
        xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
        xDataMap["selLossRateKbn"] = $("#intLossRateKbn").val();
        xDataMap["lngLossRate"]    = $("#lngLossRate").val();
        xDataMap["selLossRateBorderKbn"] = $("#intLossRateBorderKbn").val();
        xDataMap["rdoLossKubun"] = $("#intLossKubun").val();
        xDataMap["chkMinusLossRateFlg"] = $("#intMinusLossRateFlg").val();
        xDataMap["rdoHanSeihinKubun"] = $("#intHanseihinKbn").val();
        xDataMap["strShokuzaiCodeFrom"] = $("#strShokuzaiCodeFrom").val();
        xDataMap["strShokuzaiCodeTo"] = $("#strShokuzaiCodeTo").val();
        xDataMap["strShokuzaiCode"] = $("#strShokuzaiCode").val();
        xDataMap["intShokuzaiCodeShiteiMethod"] = $("#intShokuzaiCodeShiteiMethod").val();
        xDataMap["strShokuzaiName"] = $("#strShokuzaiName").val();
        xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
        if ($("#intMeisaiGyoKbn").val() == "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>") {
            xDataMap["intMeisaiGyoKbn"] = "<% = P_CON_KBN_MEISAI_GYO_TENPOBUMON %>";
            xDataMap["strKigyoShokuzaiCd"] = $("#strKigyoShokuzaiCd").val();
        } else {
            xDataMap["intMeisaiGyoKbn"] = "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>";
            xDataMap["intTenpoCd"] = $("#intTenpoCd").val();
            xDataMap["intBumonCd"] = $("#intBumonCd").val();
        }
        
        if ($("#intShoriMode").val() == "<% = P_CON_SHORI_MODE_LOSSRATE %>") {
            xDataMap["intBackFlg"] = 0;
            xDataMap["intShukeiFlg"] = 1;
            xDataMap["intPrePreShoriMode"] = $("#intPrePreShoriMode").val();
            xDataMap["intCurrentPage"] = $("#intPrePreCurrentPage").val();
        } else if ($("#intShoriMode").val() == "<% = P_CON_SHORI_MODE_NYUSHUKKO %>") {
            xDataMap["intBackFlg"] = 1;
            xDataMap["intShukeiFlg"] = 0;
            xDataMap["intPreBackFlg"] = $("#intPreBackFlg").val();
            xDataMap["intPreShoriMode"] = $("#intPreShoriMode").val();
            xDataMap["intCurrentPage"] = $("#intPreCurrentPage").val();
            xDataMap["intPreCurrentPage"] = $("#intPreCurrentPage").val();
            xDataMap["intPrePreCurrentPage"] = $("#intPrePreCurrentPage").val();
            if ($("#intPreBackFlg").val() == 1) {
                $("img[name=imgBackToPreUrl]").show();
            }
        }
        xDataMap["strSourceId"] = "imgBackToPreUrl";
        asDebugShowMap(xDataMap, "asMeisaiSearch")
        <%' 明細Divをクリア '%>
        $("#divMeisai").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#divMeisai"
            ,name       : "asBackToPreURL"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgf480/kensaku_loss_rateLoad_meisai.asp"
            ,data       : xDataMap
            ,success    : asBackToPreURL_success
            ,error      : asBackToPreURL_error
            ,complete   : asBackToPreURL_complete
        });
        break;
    case "<% = P_CON_SHORI_MODE_NYUSHUKKO %>":
        <%'パラメータ取得 '%>
        var xDataMap = {};
        xDataMap["strLogName"] = $("#strLogName").val();
        xDataMap["intFcMode"] =  $("#intFcMode").val();
        xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
        xDataMap["selKigyoName"] = afAjaxSearch_EscapeSJIS($("#selKigyoName").val());
        xDataMap["strWorkCreateDate"] = $("#strWorkCreateDate").val();
        xDataMap["intShukeiFlg"] = 1;
        xDataMap["intBackFlg"] = 0;
        xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
        xDataMap["rdoDateMode"] = $("#intTargetDateKbn").val();
        xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val(); 
        xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
        xDataMap["intHyojijun"] = $("#intHyojijun").val();
        xDataMap["intSortMode"] = $("#intSortMode").val();
        xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
        xDataMap["strShokuzaiCodeFrom"] = $("#strShokuzaiCodeFrom").val();
        xDataMap["strShokuzaiCodeTo"] = $("#strShokuzaiCodeTo").val();
        xDataMap["strShokuzaiCode"] = $("#strShokuzaiCode").val();
        xDataMap["intShokuzaiCodeShiteiMethod"] = $("#intShokuzaiCodeShiteiMethod").val();
        xDataMap["strShokuzaiName"] = $("#strShokuzaiName").val();
        xDataMap["rdoLossKubun"] = $("#intLossKubun").val();
        xDataMap["rdoHanSeihinKubun"] = $("#intHanseihinKbn").val();
        xDataMap["intPreShoriMode"] = $("#intPreShoriMode").val();
        xDataMap["intDisplayCount"] = $("#intMeisaiDisplayCount").val();
        if ($("#intMeisaiGyoKbn").val() == "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>") {
            xDataMap["intMeisaiGyoKbn"] = "<% = P_CON_KBN_MEISAI_GYO_TENPOBUMON %>";
            xDataMap["strKigyoShokuzaiCd"] = $("#strKigyoShokuzaiCd").val();
        } else {
            xDataMap["intMeisaiGyoKbn"] = "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>";
            xDataMap["intTenpoCd"] = $("#intTenpoCd").val();
            xDataMap["intBumonCd"] = $("#intBumonCd").val();
        }
        xDataMap["intCurrentPage"] = $("#intPreCurrentPage").val();
    
        xDataMap["strSourceId"] = "imgBackToPreUrl";
        asDebugShowMap(xDataMap, "asMeisaiSearch")
        <%' 明細Divをクリア '%>
        $("#divMeisai").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#divMeisai"
            ,name       : "asBackToPreURL"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgf480/kensaku_nyushukkoLoad_meisai.asp"
            ,data       : xDataMap
            ,success    : asBackToPreURL_success
            ,error      : asBackToPreURL_error
            ,complete   : asBackToPreURL_complete
        });
        break;
    }
}
function asBackToPreURL_success(text, status) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("intCurrentPage");
            apMeisaiParameter.addFormDefById("intMeisaiDisplayCount");
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidCurrentPage");
            apMeisaiParameter.addFormDefById("hidMaxPage");
            apMeisaiParameter.addFormDefById("strSourceId");
            asConsoleLog("明細ParameterObjの初期化完了");
            break;
        case <% = G_CON_RESULT_CODE_NO_DATA %>:
            <%' データ無し '%>
            afShowMessage("<%= MSG_INF007 %>");
            break;
        case <% = G_CON_RESULT_CODE_NG %>:
            afShowMessage("<% = MSG_ERR057 %>");
            break;            
        default:
            <%' エラー '%>
            afShowMessage("<%= MSG_ERR001 %>");
            break;
    }
}
function asBackToPreURL_error(text, status) {
    <%' ajaxエラー '%>
    afShowMessage("<%= MSG_ERR057%>");
    <%If apblnConst_DebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(text);
    $("#divMeisai").show();
    <%End If%>
    <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
    asConsoleLog(text, "asMeisaiSearch");
    if (text.length > 1024) {
        asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
    }
}
function asBackToPreURL_complete(text, status) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asChangeMeisaiGyoKbn
'*  機能概要    : 明細行区分変更時処理(検索条件画面)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asChangeMeisaiGyoKbn() {
    var xMeisaiGyoKbn = $("input[name=rdoMeisaiGyoKbn]:checked").val();
    switch (xMeisaiGyoKbn) {
    case "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>":
        $("#selHyojijun option[value='0']").text("食材コード");
        $("#lblLossText").text("の食材のみ抽出")
        break;
    case "<% = P_CON_KBN_MEISAI_GYO_TENPOBUMON %>":
        $("#selHyojijun option[value='0']").text("店舗コード");
        $("#lblLossText").text("の店舗部門のみ抽出")
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeMeisaiGyoKbn_Search
'*  機能概要    : 明細行区分変更時処理(明細画面)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asChangeMeisaiGyoKbn_Search() {
    var xMeisaiGyoKbn = $("#selMeisaiGyoKbn").val();
    switch (xMeisaiGyoKbn) {
    case "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>":
        $("#selHyojijun_Search option[value='0']").text("食材コード");
        break;
    case "<% = P_CON_KBN_MEISAI_GYO_TENPOBUMON %>":
        $("#selHyojijun_Search option[value='0']").text("店舗コード");
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asChangeLossKbn
'*  機能概要    : ロス抽出区分変更時処理(検索条件画面)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'************************************************************************
%>
function asChangeLossKbn() {
    var xLossKbn = $("#selLossRateKbn").val();
    switch (xLossKbn) {
    case "<% = P_CON_KBN_LOSS_RATE_KBN_RATE %>":
        $("#lblLossTanni").text("％");
        $("#txtLossRate").removeClass("txtNum9").addClass("txtNum4").attr("maxlength",4).val("");
        break;
    case "<% = P_CON_KBN_LOSS_RATE_KBN_MONEY %>":
        $("#lblLossTanni").text("円");
        $("#txtLossRate").removeClass("txtNum4").addClass("txtNum9").attr("maxlength",9).val("");
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiPreview_LossRate
'*  機能概要    : ロス率ブレビュー(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asMeisaiPreview_LossRate() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgBackToPreUrl]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    
    <%'パラメータ取得 '%>
    if ($("#hidSenniFlg") == 1) {
        var xDataMap = {};
        xDataMap["intMeisaiGyoKbn"] = $("#intMeisaiGyoKbn").val();
        xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
        xDataMap["intHyojijun"] = 1;
        xDataMap["intSortMode"] = 1;
    } else {
        var xDataMap = apKensakuParameter.getDataMap();
        xDataMap["intMeisaiGyoKbn"] = $("input[name=rdoMeisaiGyoKbn]:checked").val();
        xDataMap["intMeisaiValueKbn"] = $("input[name=rdoMeisaiValueKbn]:checked").val();
        xDataMap["intHyojijun"] = $("#selHyojijun").val();
        xDataMap["intSortMode"] = $("#selSortMode").val();
        xDataMap["idBumonSelector"] = afAjaxSearch_EscapeSJIS($("#idBumonSelector").val().join());
        xDataMap["lngLossRate"] =  $("#txtLossRate").val();
    }
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["strSourceId"] = "MEISAI_PREVIEW";
    xDataMap["hidPage"] = csLoadCookie("hidPage");
    xDataMap["hidDate"] = csLoadCookie("hidDate");
    xDataMap["hidTime"] = csLoadCookie("hidTime");

    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に帳票を表示する '%>
    var xCallback = function (vExeKickDateTime) {
        <%'パラメータ取得 '%>
        xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
        asDebugShowMap(xDataMap, "asMeisaiPreview");
        <%' 明細Divをクリア '%>
        $("#divMeisai").html("");
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
            name       : "asMeisaiPreview_LossRate"
            ,url        : "../tgf480/Kensaku_loss_rateLoad_preview.asp"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,data       : xDataMap
            ,success    : function(text, textStatus) { // 正常系処理
                try {
                    if (text.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                        <%' 帳票表示 '%>
                        var xUrl = "";
                        xUrl = xUrl + "../tgf480/pop_pdf.asp";
                        xUrl = xUrl + "?hidPdfFileName=" + text.strPdfName;
                        xUrl = xUrl + "&hidPdfType=" + text.strPdfType;
                        var xOption = ""
                        xOption = xOption + "width=900,height=600,left=50,top=50";
                        xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                        window.open(xUrl, "", xOption)
                    } else {
                        <%'エラーメッセージ表示'%>
                        afShowMessage(text.strMessage);
                        asToggleDivKensaku(false);
                    }
                } catch (e) {
                    afShowMessage("<% Response.Write MSG_ERR001 %>");
                    asToggleDivKensaku(false);
                    <%If apblnConst_DebugMode Then%>
                    <%'エラー内容をメッセージ部に表示 '%>
                    $("#spanJyokenMessage").html(text);
                    <%End If%>
                    asConsoleLog(e, "asPreview");
                }
            }
            ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
                <%' ajaxエラー '%>
                afShowMessage("<% Response.Write MSG_ERR057 %>");
                asToggleDivKensaku(false);
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容をメッセージ部に表示 '%>
                $("#spanJyokenMessage").html(xhr.responseText);
                <%End If%>
                <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
                asConsoleLog(xhr);
                asConsoleLog(errorThrown);
            }
            ,complete   : function(xhr, textStatus) { // 共通後処理
                csSessionCheck_Ajax(xhr.responseText);
                <%'ajaxWait画面非表示化'%>
                afAjaxWaitHide();
            }
        });
    };

    <%' 在庫単価計算共通バッチ実行 '%>
    asKickZaikoTankaBatch("<% = P_CON_SHORI_MODE_LOSSRATE %>", xDataMap, null, xCallback);
}


<%'
'************************************************************************
'*  JS関数名    : asAllDataPreview_LossRate
'*  機能概要    : ロス率全データ出力(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asAllDataPreview_LossRate() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
    xDataMap["intMeisaiGyoKbn"] = $("#intMeisaiGyoKbn").val();
    xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
    xDataMap["chkKetaFlg"] = 0;
    xDataMap["intShukeiFlg"] = $("#intShukeiFlg").val();
    xDataMap["intTenpoCd"] = $("#intTenpoCd").val(); 
    xDataMap["intBumonCd"] = $("#intBumonCd").val();
    xDataMap["intHyojijun"] = $("#intHyojijun").val();
    xDataMap["intSortMode"] = $("#intSortMode").val();
    xDataMap["strKigyoShokuzaiCd"] = $("#strKigyoShokuzaiCd").val();
    xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val();
    xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
    xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
    xDataMap["strShokuzaiCodeFrom"] = $("#strShokuzaiCodeFrom").val();
    xDataMap["strShokuzaiCodeTo"] = $("#strShokuzaiCodeTo").val();
    xDataMap["strShokuzaiCode"] = $("#strShokuzaiCode").val();
    xDataMap["intShokuzaiCodeShiteiMethod"] = $("#intShokuzaiCodeShiteiMethod").val();
    xDataMap["strShokuzaiName"] = $("#strShokuzaiName").val();
    xDataMap["selLossRateKbn"]  = $("#intLossRateKbn").val();
    xDataMap["lngLossRate"]     = $("#lngLossRate").val();
    xDataMap["selLossRateBorderKbn"] = $("#intLossRateBorderKbn").val();
    xDataMap["chkMinusLossRateFlg"] = $("#intMinusLossRateFlg").val();
    xDataMap["intBackFlg"] = $("#intBackFlg").val();
    xDataMap["rdoLossKubun"] = $("#intLossKubun").val();
    xDataMap["strSourceId"] = "All_DATA_PREVIEW";
    xDataMap["hidPage"] = csLoadCookie("hidPage");
    xDataMap["hidDate"] = csLoadCookie("hidDate");
    xDataMap["hidTime"] = csLoadCookie("hidTime");
    asDebugShowMap(xDataMap, "asAllDataPreview");

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asAllDataPreview_LossRate"
        ,url        : "../tgf480/Kensaku_loss_rateLoad_preview.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(text, textStatus) { // 正常系処理
            try {
                if (text.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%' 帳票表示 '%>
                    var xUrl = "";
                    xUrl = xUrl + "../tgf480/pop_pdf.asp";
                    xUrl = xUrl + "?hidPdfFileName=" + text.strPdfName;
                    xUrl = xUrl + "&hidPdfType=" + text.strPdfType;
                    var xOption = ""
                    xOption = xOption + "width=900,height=600,left=50,top=50";
                    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                    window.open(xUrl, "", xOption)
                } else {
                    <%'エラーメッセージ表示'%>
                    afShowMessage(text.strMessage);
                    asToggleDivKensaku(false);
                }
            } catch (e) {
                afShowMessage("<% Response.Write MSG_ERR001 %>");
                asToggleDivKensaku(false);
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容をメッセージ部に表示 '%>
                $("#spanJyokenMessage").html(text);
                <%End If%>
                asConsoleLog(e, "asPreview");
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>
            afShowMessage("<% Response.Write MSG_ERR057 %>");
            asToggleDivKensaku(false);
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容をメッセージ部に表示 '%>
            $("#spanJyokenMessage").html(xhr.responseText);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        }
        ,complete   : function(xhr, textStatus) { // 共通後処理
            csSessionCheck_Ajax(xhr.responseText);
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });

}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiPreview_Nyushukko
'*  機能概要    : 入出庫一覧プレビュー(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asMeisaiPreview_Nyushukko() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgBackToPreUrl]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    
    <%'パラメータ取得 '%>
    if ($("#hidSenniFlg").val() == 1) {
        var xDataMap = {};
        xDataMap["intPreShoriMode"] = $("#hidPreShoriMode").val();
        xDataMap["intSenniFlg"] = 1;
        xDataMap["intShukeiFlg"] = 0;
        xDataMap["intMeisaiGyoKbn"] = $("#hidMeisaiGyoKbn").val();
        xDataMap["intMeisaiValueKbn"] = $("#hidMeisaiValueKbn").val();  
        xDataMap["intTenpoCd"] = $("#hidTenpoCd").val(); 
        xDataMap["intBumonCd"] = $("#hidBumonCd").val();
        xDataMap["strShokuzaiCd"] = $("#hidShokuzaiCd").val();
        xDataMap["strKijunDate"] = $("#hidKijunDate").val();
        xDataMap["intKijunTenpo"] = $("#hidKijunTenpo").val();
        xDataMap["intKijunBumon"] = $("#hidKijunBumon").val();
        xDataMap["strKijunTenpoName"] = afAjaxSearch_EscapeSJIS($("#hidKijunTenpoName").val());
        xDataMap["strKijunBumonName"] = afAjaxSearch_EscapeSJIS($("#hidKijunBumonName").val());
        xDataMap["rdoDateMode"] = $("#hidTargetDateKbn").val();
        xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val();
        xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
    } else {
        $("img[name=imgBackToPreUrl]").hide();
        var xDataMap = apKensakuParameter.getDataMap();
        xDataMap["intMeisaiGyoKbn"] = $("input[name=rdoMeisaiGyoKbn]:checked").val();
        xDataMap["intMeisaiValueKbn"] = $("input[name=rdoMeisaiValueKbn]:checked").val();
        xDataMap["idBumonSelector"] = afAjaxSearch_EscapeSJIS($("#idBumonSelector").val().join());
    }
    xDataMap["strSourceId"] = "MEISAI_PREVIEW";
    xDataMap["hidPage"] = csLoadCookie("hidPage");
    xDataMap["hidDate"] = csLoadCookie("hidDate");
    xDataMap["hidTime"] = csLoadCookie("hidTime");

    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に帳票を表示する '%>
    var xCallback = function (vExeKickDateTime) {
        <%'パラメータ取得 '%>
        xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
        asDebugShowMap(xDataMap, "asMeisaiPreview")
        <%' 明細Divをクリア '%>
        $("#divMeisai").html("");
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
            name       : "asMeisaiPreview_Nyushukko"
            ,url        : "../tgf480/Kensaku_nyushukkoLoad_preview.asp"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,data       : xDataMap
            ,success    : function(text, textStatus) { // 正常系処理
                try {
                    if (text.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                        <%' 帳票表示 '%>
                        var xUrl = "";
                        xUrl = xUrl + "../tgf480/pop_pdf.asp";
                        xUrl = xUrl + "?hidPdfFileName=" + text.strPdfName;
                        xUrl = xUrl + "&hidPdfType=" + text.strPdfType;
                        var xOption = ""
                        xOption = xOption + "width=900,height=600,left=50,top=50";
                        xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                        window.open(xUrl, "", xOption)
                    } else {
                        <%'エラーメッセージ表示'%>
                        afShowMessage(text.strMessage);
                        asToggleDivKensaku(false);
                    }
                } catch (e) {
                    afShowMessage("<% Response.Write MSG_ERR001 %>");
                    asToggleDivKensaku(false);
                    <%If apblnConst_DebugMode Then%>
                    <%'エラー内容をメッセージ部に表示 '%>
                    $("#spanJyokenMessage").html(text);
                    <%End If%>
                    asConsoleLog(e, "asPreview");
                }
            }
            ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
                <%' ajaxエラー '%>
                afShowMessage("<% Response.Write MSG_ERR057 %>");
                asToggleDivKensaku(false);
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容をメッセージ部に表示 '%>
                $("#spanJyokenMessage").html(xhr.responseText);
                <%End If%>
                <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
                asConsoleLog(xhr);
                asConsoleLog(errorThrown);
            }
            ,complete   : function(xhr, textStatus) { // 共通後処理
                csSessionCheck_Ajax(xhr.responseText);
                <%'ajaxWait画面非表示化'%>
                afAjaxWaitHide();
            }
        });
    };

    <%' 在庫単価計算共通バッチ実行 '%>
    asKickZaikoTankaBatch("<% = P_CON_SHORI_MODE_NYUSHUKKO %>", xDataMap, null, xCallback);
}

<%'
'************************************************************************
'*  JS関数名    : asAllDataPreview_Nyushukko
'*  機能概要    : 入出庫一覧全データ出力(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asAllDataPreview_Nyushukko() {


    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["idKigyoSelector"] = $("#hidKigyoCd").val();
    xDataMap["intMeisaiGyoKbn"] = $("#intMeisaiGyoKbn").val();
    xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
    xDataMap["chkKetaFlg"] = 0;
    xDataMap["intShukeiFlg"] = $("#intShukeiFlg").val();
    xDataMap["intTenpoCd"] = $("#intTenpoCd").val(); 
    xDataMap["intBumonCd"] = $("#intBumonCd").val();
    xDataMap["strKigyoShokuzaiCd"] = $("#strKigyoShokuzaiCd").val();
    xDataMap["rdoDateMode"] = $("#intTargetDateKbn").val();
    xDataMap["hidTargetDateFrom"] = $("#strTargetDateFrom").val(); 
    xDataMap["hidTargetDateTo"] = $("#strTargetDateTo").val();
    xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
    xDataMap["strShokuzaiCodeFrom"] = $("#strShokuzaiCodeFrom").val();
    xDataMap["strShokuzaiCodeTo"] = $("#strShokuzaiCodeTo").val();
    xDataMap["strShokuzaiCode"] = $("#strShokuzaiCode").val();
    xDataMap["intShokuzaiCodeShiteiMethod"] = $("#intShokuzaiCodeShiteiMethod").val();
    xDataMap["strShokuzaiName"] = $("#strShokuzaiName").val();
    xDataMap["intBackFlg"] = $("#intBackFlg").val();
    xDataMap["rdoLossKubun"] = $("#intLossKubun").val();
    xDataMap["strSourceId"] = "All_DATA_PREVIEW";
    xDataMap["hidPage"] = csLoadCookie("hidPage");
    xDataMap["hidDate"] = csLoadCookie("hidDate");
    xDataMap["hidTime"] = csLoadCookie("hidTime");
    asDebugShowMap(xDataMap, "asAllDataPreview")

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asAllDataPreview_Nyushukko"
        ,url        : "../tgf480/Kensaku_nyushukkoLoad_preview.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(text, textStatus) { // 正常系処理
            try {
                if (text.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%' 帳票表示 '%>
                    var xUrl = "";
                    xUrl = xUrl + "../tgf480/pop_pdf.asp";
                    xUrl = xUrl + "?hidPdfFileName=" + text.strPdfName;
                    xUrl = xUrl + "&hidPdfType=" + text.strPdfType;
                    var xOption = ""
                    xOption = xOption + "width=900,height=600,left=50,top=50";
                    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                    window.open(xUrl, "", xOption)
                } else {
                    <%'エラーメッセージ表示'%>
                    afShowMessage(text.strMessage);
                    asToggleDivKensaku(false);
                }
            } catch (e) {
                afShowMessage("<% Response.Write MSG_ERR001 %>");
                asToggleDivKensaku(false);
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容をメッセージ部に表示 '%>
                $("#spanJyokenMessage").html(text);
                <%End If%>
                asConsoleLog(e, "asPreview");
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>
            afShowMessage("<% Response.Write MSG_ERR057 %>");
            asToggleDivKensaku(false);
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容をメッセージ部に表示 '%>
            $("#spanJyokenMessage").html(xhr.responseText);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        }
        ,complete   : function(xhr, textStatus) { // 共通後処理
            csSessionCheck_Ajax(xhr.responseText);
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiPreview_ShukeiNone
'*  機能概要    : 食材入出庫明細プレビュー(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asMeisaiPreview_ShukeiNone(vIdx) {

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["intShukeiFlg"] = 0;
    xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
    xDataMap["intMeisaiGyoKbn"] = $("#selMeisaiGyoKbn").val();
    xDataMap["intMeisaiValueKbn"] = $("#selMeisaiValueKbn").val();
    xDataMap["intShukeiFlg"] = $("#intShukeiFlg").val();
    xDataMap["strKijunDate"] = $("#strKijunDate").val();
    xDataMap["rdoDateMode"] = $("#intTargetDateKbn").val();
    xDataMap["hidTargetDateFrom"] = $("#strTargetDateFrom").val(); 
    xDataMap["hidTargetDateTo"] = $("#strTargetDateTo").val();
    xDataMap["hidZaikoShimeNengetsu"] = $("#hidZaikoShimeNengetsu").val();
    xDataMap["intPreShoriMode"] = $("#intPreShoriMode").val();

    if ($("#selMeisaiGyoKbn").val() == "<% = P_CON_KBN_MEISAI_GYO_SHOKUZAI %>") {
        xDataMap["strKigyoShokuzaiCd"] = $("#strShokuzaiCode_" + vIdx).val();
        xDataMap["intTenpoCd"] = $("#intTenpoCd").val();
        xDataMap["intBumonCd"] = $("#intBumonCd").val();
    } else {
        xDataMap["strKigyoShokuzaiCd"] = $("#strKigyoShokuzaiCd").val();
        xDataMap["intTenpoCd"] = $("#intTenpoCode_" + vIdx).val();
        xDataMap["intBumonCd"] = $("#intBumonCode_" + vIdx).val();
    }
    xDataMap["strSourceId"] = "All_DATA_PREVIEW";
    xDataMap["hidPage"] = csLoadCookie("hidPage");
    xDataMap["hidDate"] = csLoadCookie("hidDate");
    xDataMap["hidTime"] = csLoadCookie("hidTime");
    asDebugShowMap(xDataMap, "asMeisaiPreview_ShukeiNone")

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asMeisaiPreview_ShukeiNone"
        ,url        : "../tgf480/preview_nyushukko_meisai_ajax.asp"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,data       : xDataMap
        ,success    : function(text, textStatus) { // 正常系処理
            try {
                if (text.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    <%' 帳票表示 '%>
                    var xUrl = "";
                    xUrl = xUrl + "../tgf480/pop_pdf.asp";
                    xUrl = xUrl + "?hidPdfFileName=" + text.strPdfName;
                    xUrl = xUrl + "&hidPdfType=" + text.strPdfType;
                    var xOption = ""
                    xOption = xOption + "width=900,height=600,left=50,top=50";
                    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                    window.open(xUrl, "", xOption)
                } else {
                    <%'エラーメッセージ表示'%>
                    afShowMessage(text.strMessage);
                    asToggleDivKensaku(false);
                }
            } catch (e) {
                afShowMessage("<% Response.Write MSG_ERR001 %>");
                asToggleDivKensaku(false);
                <%If apblnConst_DebugMode Then%>
                <%'エラー内容をメッセージ部に表示 '%>
                $("#spanJyokenMessage").html(text);
                <%End If%>
                asConsoleLog(e, "asPreview");
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>
            afShowMessage("<% Response.Write MSG_ERR057 %>");
            asToggleDivKensaku(false);
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容をメッセージ部に表示 '%>
            $("#spanJyokenMessage").html(xhr.responseText);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        }
        ,complete   : function(xhr, textStatus) { // 共通後処理
            csSessionCheck_Ajax(xhr.responseText);
            <%'ajaxWait画面非表示化'%>
            afAjaxWaitHide();
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : asMeisaiDownload_ZaikoKaiten
'*  機能概要    : 在庫回転期間ダウンロード(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asMeisaiDownload_ZaikoKaiten() {
    
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgBackToPreUrl]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();

    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    var xTenpoBumonList = [];
    $("#idTenpoBumonSelector").children().each(function(){
        xTenpoBumonList.push($(this).val());
    });
    xDataMap["strTenpoBumonList"] = xTenpoBumonList.join(",");
    xDataMap["strSourceId"] = "MEISAI_DOWNLOAD";

    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後にダウンロードする '%>
    var xCallback = function (vExeKickDateTime) {
        <%'パラメータ取得 '%>
        xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
        asDebugShowMap(xDataMap, "asMeisaiDownload_ZaikoKaiten");
        <%' 明細Div・ダウンロードDivをクリア '%>
        $("#divMeisai").html("");
        $("#frmDownload").html("");
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#frmDownload"
            ,name       : "asMeisaiDownload_ZaikoKaiten"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgf480/kensaku_zaiko_kaitenLoad_download.asp"
            ,data       : xDataMap
            ,success    : asMeisaiDownload_success
            ,error      : asMeisaiDownload_error
            ,complete   : asMeisaiDownload_complete
        });
    };

    <%' 在庫単価計算共通バッチ実行 '%>
    asKickZaikoTankaBatch("<% = P_CON_SHORI_MODE_ZAIKOKAITEN %>", xDataMap, null, xCallback);
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiDownload_LossRate
'*  機能概要    : ロス率ダウンロード(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asMeisaiDownload_LossRate() {
    
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgBackToPreUrl]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    
    <%'パラメータ取得 '%>
    if ($("#hidSenniFlg") == 1) {
        var xDataMap = {};
        xDataMap["intMeisaiGyoKbn"] = $("#intMeisaiGyoKbn").val();
        xDataMap["intMeisaiValueKbn"] = $("#intMeisaiValueKbn").val();
        xDataMap["intHyojijun"] = 1;
        xDataMap["intSortMode"] = 1;
    } else {
        var xDataMap = apKensakuParameter.getDataMap();
        xDataMap["intMeisaiGyoKbn"] = $("input[name=rdoMeisaiGyoKbn]:checked").val();
        xDataMap["intMeisaiValueKbn"] = $("input[name=rdoMeisaiValueKbn]:checked").val();
        xDataMap["intHyojijun"] = $("#selHyojijun").val();
        xDataMap["intSortMode"] = $("#selSortMode").val();
        xDataMap["idBumonSelector"] = afAjaxSearch_EscapeSJIS($("#idBumonSelector").val().join());
        xDataMap["lngLossRate"] =  $("#txtLossRate").val();
    }
    xDataMap["strLogName"] = $("#strLogName").val();
    xDataMap["strSourceId"] = "MEISAI_DOWNLOAD";

    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後にダウンロードする '%>
    var xCallback = function (vExeKickDateTime) {
        <%'パラメータ取得 '%>
        xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
        asDebugShowMap(xDataMap, "asMeisaiDownload_LossRate");
        <%' 明細Div・ダウンロードDivをクリア '%>
        $("#divMeisai").html("");
        $("#frmDownload").html("");
    
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#frmDownload"
            ,name       : "asMeisaiDownload_LossRate"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgf480/kensaku_loss_rateLoad_download.asp"
            ,data       : xDataMap
            ,success    : asMeisaiDownload_success
            ,error      : asMeisaiDownload_error
            ,complete   : asMeisaiDownload_complete
        });
    };

    <%' 在庫単価計算共通バッチ実行 '%>
    asKickZaikoTankaBatch("<% = P_CON_SHORI_MODE_LOSSRATE %>", xDataMap, null, xCallback);
}

<%'
'************************************************************************
'*  JS関数名    : asMeisaiDownload_Nyushukko
'*  機能概要    : 入出庫一覧ダウンロード(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by 安田
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asMeisaiDownload_Nyushukko() {
    
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgBackToPreUrl]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    
    <%'パラメータ取得 '%>
    if ($("#hidSenniFlg").val() == 1) {
        var xDataMap = {};
        xDataMap["intPreShoriMode"] = $("#hidPreShoriMode").val();
        xDataMap["intSenniFlg"] = 1;
        xDataMap["intShukeiFlg"] = 0;
        xDataMap["intMeisaiGyoKbn"] = $("#hidMeisaiGyoKbn").val();
        xDataMap["intMeisaiValueKbn"] = $("#hidMeisaiValueKbn").val();  
        xDataMap["intTenpoCd"] = $("#hidTenpoCd").val(); 
        xDataMap["intBumonCd"] = $("#hidBumonCd").val();
        xDataMap["strShokuzaiCd"] = $("#hidShokuzaiCd").val();
        xDataMap["strKijunDate"] = $("#hidKijunDate").val();
        xDataMap["intKijunTenpo"] = $("#hidKijunTenpo").val();
        xDataMap["intKijunBumon"] = $("#hidKijunBumon").val();
        xDataMap["strKijunTenpoName"] = afAjaxSearch_EscapeSJIS($("#hidKijunTenpoName").val());
        xDataMap["strKijunBumonName"] = afAjaxSearch_EscapeSJIS($("#hidKijunBumonName").val());
        xDataMap["rdoDateMode"] = $("#hidTargetDateKbn").val();
        xDataMap["hidTargetDateFrom"] = $("#hidTargetDateFrom").val();
        xDataMap["hidTargetDateTo"] = $("#hidTargetDateTo").val();
    } else {
        $("img[name=imgBackToPreUrl]").hide();
        var xDataMap = apKensakuParameter.getDataMap();
        xDataMap["intMeisaiGyoKbn"] = $("input[name=rdoMeisaiGyoKbn]:checked").val();
        xDataMap["intMeisaiValueKbn"] = $("input[name=rdoMeisaiValueKbn]:checked").val();
        xDataMap["idBumonSelector"] = afAjaxSearch_EscapeSJIS($("#idBumonSelector").val().join());
    }
    xDataMap["strSourceId"] = "MEISAI_DOWNLOAD";

    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後にダウンロードする '%>
    var xCallback = function (vExeKickDateTime) {
        <%'パラメータ取得 '%>
        xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
        asDebugShowMap(xDataMap, "asMeisaiDownload_Nyushukko");
    
        <%' 明細Div・ダウンロードDivをクリア '%>
        $("#divMeisai").html("");
        $("#frmDownload").html("");
    
        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#frmDownload"
            ,name       : "asMeisaiDownload_Nyushukko"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgf480/kensaku_nyushukkoLoad_download.asp"
            ,data       : xDataMap
            ,success    : asMeisaiDownload_success
            ,error      : asMeisaiDownload_error
            ,complete   : asMeisaiDownload_complete
        });
    };

    <%' 在庫単価計算共通バッチ実行 '%>
    asKickZaikoTankaBatch("<% = P_CON_SHORI_MODE_NYUSHUKKO %>", xDataMap, null, xCallback);
}

function asMeisaiDownload_success(text, status) {
    switch ($("#hidDownloadResult").val() - 0) {
        case <% = G_CON_RESULT_CODE_SUCCESSFUL %>:
            frmDownload.submit()
            // 明細Divを表示化
            $("#divMeisai").show();
            break;
        case <% = G_CON_RESULT_CODE_NO_DATA %>:
            <%' データ無し '%>
            afShowMessage("<%= MSG_INF007 %>");
            break;
        case <% = P_CON_RESULT_CODE_NOT_OUTPUT %>:
            <%' 出力対象なし '%>
            afShowMessage("<%= P_CON_RESULT_MSG_NOT_OUTPUT %>");
            break;
        case <% = G_CON_RESULT_CODE_NG %>:
            afShowMessage("<% = MSG_ERR057 %>");
            break;            
        default:
            <%' エラー '%>
            afShowMessage("<%= MSG_ERR001 %>");
            break;
    }
}
function asMeisaiDownload_error(text, status) {
    <%' ajaxエラー '%>
    afShowMessage("<%= MSG_ERR057%>");
    <%If apblnConst_DebugMode Then%>
    <%'エラー内容を明細部に表示 '%>
    $("#divMeisai").html(text);
    $("#divMeisai").show();
    <%End If%>
    <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
    asConsoleLog(text, "asMeisaiSearch");
    if (text.length > 1024) {
        asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
    }
}
function asMeisaiDownload_complete(text, status) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asKickZaikoTankaBatch
'*  機能概要    : 在庫単価計算共通バッチ実行(ajax)
'*  引数        : vShoriMode       : 処理モード（入出庫一覧／在庫回転期間／ロス率）
'*              : vDataMap         : 送信データ
'*              : vExeKickDateTime : バッチ実行日時（null指定時、バッチを実行する）
'*              : vCallBack        : コールバック関数
'*  備考        : 無し
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asKickZaikoTankaBatch(vShoriMode, vDataMap, vExeKickDateTime, vCallBack) {
    var xRecursiveCallMilliSeconds = 3000;
    
    var xDataMap = vDataMap ? Object.assign({}, vDataMap) : {}; // 送信データを複製
    xDataMap["blnIsKick"] = vExeKickDateTime ? 0 : 1;
    xDataMap["strExeKickDateTime"] = vExeKickDateTime;
    xDataMap["intShoriMode"] = vShoriMode;
    asDebugShowMap(xDataMap, "asKickZaikoTankaBatch");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asKickZaikoTankaBatch"
        ,url        : "../tgf480/ajax_kick_zaikoTankaBatch.asp"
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
                        asKickZaikoTankaBatch(vShoriMode, vDataMap, xResult.strExeKickDateTime, vCallBack);
                    }, xRecursiveCallMilliSeconds);
                    break;
                default:
                    afShowMessage("<% Response.Write MSG_ERR001 %>");
                    asToggleDivKensaku(false);
                    <%If apblnConst_DebugMode Then%>
                    <%'エラー内容をメッセージ部に表示 '%>
                    $("#spanJyokenMessage").html(text);
                    <%End If%>
                    break;
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>
            afShowMessage("<% Response.Write MSG_ERR057 %>");
            asToggleDivKensaku(false);
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容をメッセージ部に表示 '%>
            $("#spanJyokenMessage").html(xhr.responseText);
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr);
            asConsoleLog(errorThrown);
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asPopupHelpPDF
'*  機能概要    : 説明PDFをポップアップ表示
'*  引数        : vShoriMode : 処理モード
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.19 新規作成 by 鈴木
'************************************************************************
%>
function asPopupHelpPDF(vShoriMode) {
    var xPdfFilePath;
    var xWintowTitle;
    
    switch (vShoriMode){
        case <%=P_CON_SHORI_MODE_ZAIKOKAITEN%>:
            xPdfFilePath = '../tgf480/zaikokaitenkikan.pdf';
            xWintowTitle = '在庫回転期間について';
            break;
        case <%=P_CON_SHORI_MODE_LOSSRATE%>:
            xPdfFilePath = '../tgf480/loss.pdf';
            xWintowTitle = 'ロスについて';
            break;
        case <%=P_CON_SHORI_MODE_NYUSHUKKO%>:
            xPdfFilePath = '../tgf480/kaitensu.pdf';
            xWintowTitle = '回転数について';
            break;
    }
    
    if (apPopupWindow != null && !apPopupWindow.closed) {
        apPopupWindow.close();
    }
    var style = "toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes";
    apPopupWindow = window.open(xPdfFilePath, xWintowTitle, style);
    return true;
}

// -->
</script>
<%
End Sub
%>
