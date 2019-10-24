<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If Not apstrWkComType = CON_SIIRE Then
        If Not(apblnIsTenpo) Then
            '店舗セレクト・検索レイヤを使用
            Call csIncludeTenpoSelectHeader_Param("lngTenpo", agblnDebugMode)
            Call csIncludeTenpoSearchHeader_Param(True, agblnDebugMode)
        End If

        '部門セレクトボックスを利用
        Call csIncludeBumonSelectHeader_Param("idBumonSelector", agblnDebugMode)
        '仕入先セレクトボックスを利用
        Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", agblnDebugMode)

	    '仕入先検索レイヤーを利用
	    Call csIncludeShiiresakiSearchHeader_Param(True, agblnDebugMode)
    Else
        '企業セレクト・検索レイヤを使用
        Call csIncludeKigyoSelectHeader_Shiiresaki("idKigyoSelector", agblnDebugMode)
        Call csIncludeKigyoSearchHeader_Shiiresaki(True, agblnDebugMode)
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Shiiresaki("strTenpoCd", agblnDebugMode)
        Call csIncludeTenpoSearchHeader_Shiiresaki(True, agblnDebugMode)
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
<%'DateObj'%>
var apNouhinDay;
<%'タイマー'%>
var apResizeTimer;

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
    <%'DateObj取得'%>
    apNouhinDay = cfCreateDateObj("NouhinDay", "納品日");
    apNouhinDay.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apNouhinDay.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    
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
            csSaveCookie("blnDisplayBeforeHacchuJime", ($("#blnDisplayBeforeHacchuJime").prop("checked") ? 1 : 0));
            
            <%'プレビュー実行'%>
            asPreview();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgNouhinDay_Calender":  <%' 『更新日付(From)』（カレンダー） '%>
            apNouhinDay.showCalendar();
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
    ' その他画面固有                                    '
    '---------------------------------------------------'
    %>
    <%'カレンダーの設定 '%>
    $(document).on("change", "#NouhinDay_Y, #NouhinDay_M, #NouhinDay_D", apNouhinDay.setWeekName);
    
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
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#blnDisplayBeforeHacchuJime").prop("checked", (csLoadCookie("blnDisplayBeforeHacchuJime", '0') == "1"));
    <%'表示制御 '%>
    apNouhinDay.setWeekName();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdPreview]").show();
        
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
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
%>
function afValidateInput(){

    <%'更新日付：日付妥当性チェック・大小比較チェック '%>
    var $xNouhinDayY = $("#NouhinDay_Y");
    var $xNouhinDayM = $("#NouhinDay_M");
    var $xNouhinDayD = $("#NouhinDay_D");
    cfConvertToHankaku_jQueryObj($xNouhinDayY);
    if (!cfValidateIsBlank_jQueryObj($xNouhinDayY, "納品日")) {
        return false;
    }
    if (!cfValidateIsNumeric2_jQueryObj($xNouhinDayY, 4, 0)) {
        return false;
    }
    if ($xNouhinDayY.val() != "" && $xNouhinDayM.val() != "" && $xNouhinDayD.val() != "") {
        if (!cfValidateIsDate_jQueryObj($xNouhinDayY, $xNouhinDayM, $xNouhinDayD)) {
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
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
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
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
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
'*  JS関数名    : asPreview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
%>
function asPreview() {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["idBumonSelectorName"] = afAjaxSearch_EscapeSJIS($("#idBumonSelector option:selected").text());
    xDataMap.strPdfType = "tsr300";
    asDebugShowMap(xDataMap, "asPreview")
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asPreview"
        ,url        : "../tsr300/kensakuAjax_preview.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            switch (json.lngResultCode) {
            case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                <%' 帳票表示 '%>
                var xUrl = "";
                xUrl = xUrl + "../tsr300/pop_pdf.asp";
                xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                xUrl = xUrl + "&hidPdfType=" + json.strPdfType;
                var xOption = ""
                xOption = xOption + "width=900,height=600,left=50,top=50";
                xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=no,scrollbars=no";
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
            <%' 検索条件入力部非表示化 '%>
            asToggleDivKensaku(false);
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.1.30 新規作成 by力久
'************************************************************************
%>
function asShowMessage_Insert(vMessage) {
    $("#spanMessage_Insert").html(vMessage);
    $("#idMessageBlock_Insert").show();
    afAjaxWaitHide();
}

// -->
</script>
<%
End Sub
%>
