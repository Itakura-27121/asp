<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
var apRangeDateFrom;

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
    apKensakuParameter.addCookieDef("lngRangeDateDays");
    <%'DateObj取得'%>
    apRangeDateFrom = cfCreateDateObj("dateRangeDateFrom", "日付範囲(From)");
    apRangeDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apRangeDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apRangeDateFrom.setWeekNameFunc = apRangeDateFrom.setWeekName;
    apRangeDateFrom.setWeekName = asChangeRangeDate;
    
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
        case "imgCmdPreview":    <%'『プレビュー』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            
            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'プレビュー実行'%>
            asPreview();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgRangeDateFrom_Calender":    <%' 『日付範囲(From)』（カレンダー） '%>
            apRangeDateFrom.showCalendar();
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
    
    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateRangeDateFrom_Y, #dateRangeDateFrom_M, #dateRangeDateFrom_D, #lngRangeDateDays", asChangeRangeDate);
    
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
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#lngRangeDateDays").val(csLoadCookie("lngRangeDateDays", "<% cwStr(aplngRangeDateDays) %>"));
    <%'表示制御 '%>
    asChangeRangeDate();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgCmdPdf]").show();
        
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
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function afValidateInput(){
    
    <%'生産計画対象期間：日付妥当性チェック・過去1年以内 '%>
    var $xFromY = $("#dateRangeDateFrom_Y");
    var $xFromM = $("#dateRangeDateFrom_M");
    var $xFromD = $("#dateRangeDateFrom_D");
    if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
        if (!afValidateDateRange_jQueryObj($xFromY, $xFromM, $xFromD, "<% cwStr(cfFormatDateYMD(DateAdd("yyyy", -1, Now))) %>", "")) {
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
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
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
'*  JS関数名    : asChangeRangeDate
'*  機能概要    : 日付範囲(From)の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asChangeRangeDate() {
    apRangeDateFrom.setWeekNameFunc();
    var xMoment = moment(cfGetDateByKey("dateRangeDateFrom"), "YYYY/MM/DD");
    if (xMoment.isValid()) {
        var xDiff = $("#lngRangeDateDays").val() - 1;
        xMoment.add("days", xDiff);
        $("#idRangeDateTo").text(xMoment.format("YYYY年MM月DD日(ddd)"));
    } else {
        $("#idRangeDateTo").text("");
    }
}

<%
'******
'*----- 帳票出力系のJavascript関数
'******
%>

<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.1.27  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'************************************************************************
%>
function asPreview() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asPreview"
        ,url        : "../tcr050/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%' 帳票表示 '%>
                var xUrl = "";
                xUrl = xUrl + "../tcr050/pop_pdf.asp";
                xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                xUrl = xUrl + "&hidPdfType=" + json.strPdfType;
                var xOption = ""
                xOption = xOption + "width=900,height=600,left=50,top=50";
                xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                window.open(xUrl, "", xOption)
                break;
            default:
                <%' エラー '%>
                asShowMessage(json.strResultMessage);
                break;
            }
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
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
            <%' 検索条件入力部非表示化 '%>
            asToggleDivKensaku(false);
        }
    });
}

// -->
</script>
<%
End Sub
%>
