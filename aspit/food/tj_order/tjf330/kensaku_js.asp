<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 21.4.27  【保守対応】No.239 食材マスタで更新エラーとなる不具合(help-6614) by 松尾
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If apblnIsShiire Then
        '企業セレクト・検索レイヤを使用
        Call csIncludeKigyoSelectHeader_Shiiresaki("strKigyoCd", agblnDebugMode)
        Call csIncludeKigyoSearchHeader_Shiiresaki(True, agblnDebugMode)
    Else
            '仕入先セレクト・検索レイヤを使用
        Call csIncludeShiiresakiSelectHeader_Param("lngShiiresaki", agblnDebugMode)
        Call csIncludeShiiresakiSearchHeader_Param(True, agblnDebugMode)
    End If
%>
<script type="text/javascript" src="../../../food/common_t/js_ajax_escape.js"></script>
<script type="text/javascript">
<!--

<%
'******
'*----- モジュールグローバル変数の宣言
'******
%>
var apKensakuParameter;
var apMeisaiParameter;
var apShokuzaiParameter;
var apMitsumoriParameter;
var apInsertParameter;


var apIraiDayDateFrom;
var apIraiDayDateTo;
var apKaitouKigenDateFrom;
var apKaitouKigenDateTo;
    
var apWindowTMF210;
<%'編集フラグ'%>
var apblnModified;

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
    apShokuzaiParameter = cfCreateParameterObj();
    apMitsumoriParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apIraiDayDateFrom = cfCreateDateObj("dateIraiDayDateFrom", "依頼日(From)");
    apIraiDayDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apIraiDayDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apIraiDayDateTo = cfCreateDateObj("dateIraiDayDateTo", "依頼日(To)");
    apIraiDayDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apIraiDayDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apKaitouKigenDateFrom = cfCreateDateObj("dateKaitouKigenDateFrom", "見積回答期限(From)");
    apKaitouKigenDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apKaitouKigenDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR_KAITOU) %>";
    apKaitouKigenDateTo = cfCreateDateObj("dateKaitouKigenDateTo", "見積回答期限(To)");
    apKaitouKigenDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apKaitouKigenDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR_KAITOU) %>";
    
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

            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            csSaveCookie("blnTankaEndDayAllUpdate", ($("#blnTankaEndDayAllUpdate").prop("checked") ? 1 : 0));

            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgIraiDayDateFrom_Calender":  <%' 『依頼日(From)』（カレンダー） '%>
            apIraiDayDateFrom.showCalendar();
            break;
        case "imgIraiDayDateTo_Calender":    <%' 『依頼日(To)』（カレンダー） '%>
            apIraiDayDateTo.showCalendar();
            break;
        case "imgKaitouKigenDateFrom_Calender":  <%' 『見積回答期限(From)』（カレンダー） '%>
            apKaitouKigenDateFrom.showCalendar();
            break;
        case "imgKaitouKigenDateTo_Calender":    <%' 『見積回答期限(To)』（カレンダー） '%>
            apKaitouKigenDateTo.showCalendar();
            break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        case "imgCmdTnakaAllKaitou":    <%' 『単価変更無し一括回答』（ボタン） '%>


            if (!afTankaNotChangeAllKaitouCheck()) {
                break;
            }

            if ($("#hidTankaEndDayAllUpdate").val() == 1){
                if (confirm('チェックされている食材について、単価変更無しの一括回答（申請）処理を行います。\nよろしいですか？\n※単価終了日は一覧の内容で上書き更新されます。')) {
                    asTankaNotChangeAllKaitou();
                }
            }else {
                if (confirm('チェックされている食材について、単価変更無しの一括回答（申請）処理を行います。\nよろしいですか？\n※単価終了日は更新されません。')) {
                    asTankaNotChangeAllKaitou();
                }
            }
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
        return true;
    };
    
    <%' cfClosePopupに割り込み %>
    var funcOriginal = cfClosePopup;
    cfClosePopup = function() {
        //入力確認
        if (apblnModified) {
            if (!confirm("入力途中のデータが存在します。\n入力データはクリアされますがよろしいですか？")) {
                return false;
            }
        }
        funcOriginal();
    }
    
    <%
    '---------------------------------------------------'
    ' 編集フラグの有効可                                '
    '---------------------------------------------------'
    %>
    $(document).on("change", "#divIraiTorikeshiLayerInput textarea, #divIraiTorikeshiLayerInput select", function(){
        apblnModified = true;
    });

    <%'コード・指定方法 '%>
    $(document).on("click", "#idKigyoShokuzaiCodeShiteiMethod input[name=lngKigyoShokuzaiCodeShiteiMethod]", asChangeKigyoShokuzaiCodeShiteiMethod);
    <%'カレンダーの設定 '%>
    $(document).on("change", "#dateIraiDayDateFrom_Y, #dateIraiDayDateFrom_M, #dateIraiDayDateFrom_D", apIraiDayDateFrom.setWeekName);
    $(document).on("change", "#dateIraiDayDateTo_Y, #dateIraiDayDateTo_M, #dateIraiDayDateTo_D", apIraiDayDateTo.setWeekName);
    $(document).on("change", "#dateKaitouKigenDateFrom_Y, #dateKaitouKigenDateFrom_M, #dateKaitouKigenDateFrom_D", apKaitouKigenDateFrom.setWeekName);
    $(document).on("change", "#dateKaitouKigenDateTo_Y, #dateKaitouKigenDateTo_M, #dateKaitouKigenDateTo_D", apKaitouKigenDateTo.setWeekName);
    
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    asToggleDivKensaku(false);

    <%'クッキー値の適用 '%>
    $("#lngDisplayCount").val(csLoadCookie("lngDisplayCount", <% cwStr(aplngDisplayCount) %>));
    $("#blnTankaEndDayAllUpdate").prop("checked", (csLoadCookie("blnTankaEndDayAllUpdate", '0') == "1"));
    <%'表示制御 '%>
    apIraiDayDateFrom.setWeekName();
    apIraiDayDateTo.setWeekName();
    apKaitouKigenDateFrom.setWeekName();
    apKaitouKigenDateTo.setWeekName();
    asChangeKaitouKigenShitei();
    asChangeIraiDayShitei();
    asChangeKigyoShokuzaiCodeShiteiMethod();
    if (!vResetFlg) {
        
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();

        <%'検索実行を初期表示で行う '%>
        $("img[name=imgCmdSearch]").click();
    }else {
        asToggleDivKensaku(true);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeIraiDayShitei
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asChangeIraiDayShitei() {
    var xIraiDayShitei = $("#idIraiDayShitei input[name=lngIraiDayShitei]:checked").val();
    switch (xIraiDayShitei) {
        case "<% cwStr(P_CON_DATE_SHITEI_NOTHING) %>":
            //指定なし
            $("#dateIraiDayDateFrom_Y").prop("disabled", true).addClass("txtDisabled");
            $("#dateIraiDayDateFrom_M").prop("disabled", true).addClass("txtDisabled");
            $("#dateIraiDayDateFrom_D").prop("disabled", true).addClass("txtDisabled");
            $("#dateIraiDayDateTo_Y").prop("disabled", true).addClass("txtDisabled");
            $("#dateIraiDayDateTo_M").prop("disabled", true).addClass("txtDisabled");
            $("#dateIraiDayDateTo_D").prop("disabled", true).addClass("txtDisabled");
            $("#imgIraiDayDateFrom_Calender").prop("disabled", true).removeClass("img_button point");
            $("#imgIraiDayDateFrom_Calender").prop("src","<%= G_CON_IMG_CALENDER_DIS%>");
            $("#imgIraiDayDateTo_Calender").prop("disabled", true).removeClass("img_button point");
            $("#imgIraiDayDateTo_Calender").prop("src","<%= G_CON_IMG_CALENDER_DIS%>");
            break;
        case "<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>":
            //範囲指定
            $("#dateIraiDayDateFrom_Y").prop("disabled", false).removeClass("txtDisabled");
            $("#dateIraiDayDateFrom_M").prop("disabled", false).removeClass("txtDisabled");
            $("#dateIraiDayDateFrom_D").prop("disabled", false).removeClass("txtDisabled");
            $("#dateIraiDayDateTo_Y").prop("disabled", false).removeClass("txtDisabled");
            $("#dateIraiDayDateTo_M").prop("disabled", false).removeClass("txtDisabled");
            $("#dateIraiDayDateTo_D").prop("disabled", false).removeClass("txtDisabled");
            $("#imgIraiDayDateFrom_Calender").prop("disabled", false).addClass("img_button point");
            $("#imgIraiDayDateFrom_Calender").prop("src","<%= G_CON_IMG_CALENDER%>");
            $("#imgIraiDayDateTo_Calender").prop("disabled", false).addClass("img_button point");
            $("#imgIraiDayDateTo_Calender").prop("src","<%= G_CON_IMG_CALENDER%>");
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : asChangeMitsumoriKaitouKigen
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asChangeKaitouKigenShitei() {
    var xKaitouKigenShitei = $("#idKaitouKigenShitei input[name=lngKaitouKigenShitei]:checked").val();
    switch (xKaitouKigenShitei) {
        case "<% cwStr(P_CON_DATE_SHITEI_NOTHING) %>":
            //指定なし
            $("#dateKaitouKigenDateFrom_Y").prop("disabled", true).addClass("txtDisabled");
            $("#dateKaitouKigenDateFrom_M").prop("disabled", true).addClass("txtDisabled");
            $("#dateKaitouKigenDateFrom_D").prop("disabled", true).addClass("txtDisabled");
            $("#dateKaitouKigenDateTo_Y").prop("disabled", true).addClass("txtDisabled");
            $("#dateKaitouKigenDateTo_M").prop("disabled", true).addClass("txtDisabled");
            $("#dateKaitouKigenDateTo_D").prop("disabled", true).addClass("txtDisabled");
            $("#imgKaitouKigenDateFrom_Calender").prop("disabled", true).removeClass("img_button point");
            $("#imgKaitouKigenDateFrom_Calender").prop("src","<%= G_CON_IMG_CALENDER_DIS%>");
            $("#imgKaitouKigenDateTo_Calender").prop("disabled", true).removeClass("img_button point");
            $("#imgKaitouKigenDateTo_Calender").prop("src","<%= G_CON_IMG_CALENDER_DIS%>");
            break;
        case "<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>":
            //範囲指定
            $("#dateKaitouKigenDateFrom_Y").prop("disabled", false).removeClass("txtDisabled");
            $("#dateKaitouKigenDateFrom_M").prop("disabled", false).removeClass("txtDisabled");
            $("#dateKaitouKigenDateFrom_D").prop("disabled", false).removeClass("txtDisabled");
            $("#dateKaitouKigenDateTo_Y").prop("disabled", false).removeClass("txtDisabled");
            $("#dateKaitouKigenDateTo_M").prop("disabled", false).removeClass("txtDisabled");
            $("#dateKaitouKigenDateTo_D").prop("disabled", false).removeClass("txtDisabled");
            $("#imgKaitouKigenDateFrom_Calender").prop("disabled", false).addClass("img_button point");
            $("#imgKaitouKigenDateFrom_Calender").prop("src","<%= G_CON_IMG_CALENDER%>");
            $("#imgKaitouKigenDateTo_Calender").prop("disabled", false).addClass("img_button point");
            $("#imgKaitouKigenDateTo_Calender").prop("src","<%= G_CON_IMG_CALENDER%>");
            break;
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function afValidateInput(){
    var xIraiDayShitei = $("#idIraiDayShitei input[name=lngIraiDayShitei]:checked").val();
    var xKaitouKigenShitei = $("#idKaitouKigenShitei input[name=lngKaitouKigenShitei]:checked").val();
    //aa
    if (xIraiDayShitei == "<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>"){

        <%'依頼日：日付妥当性チェック・大小比較チェック '%>
        var $xFromY = $("#dateIraiDayDateFrom_Y");
        var $xFromM = $("#dateIraiDayDateFrom_M");
        var $xFromD = $("#dateIraiDayDateFrom_D");
        var $xToY = $("#dateIraiDayDateTo_Y");
        var $xToM = $("#dateIraiDayDateTo_M");
        var $xToD = $("#dateIraiDayDateTo_D");
        if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
            if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
                return false;
            }
        }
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

    if (xKaitouKigenShitei == "<% cwStr(P_CON_DATE_SHITEI_MULTIPLE) %>"){

        <%'見積回答期限：日付妥当性チェック・大小比較チェック '%>
        var $xFromY = $("#dateKaitouKigenDateFrom_Y");
        var $xFromM = $("#dateKaitouKigenDateFrom_M");
        var $xFromD = $("#dateKaitouKigenDateFrom_D");
        var $xToY = $("#dateKaitouKigenDateTo_Y");
        var $xToM = $("#dateKaitouKigenDateTo_M");
        var $xToD = $("#dateKaitouKigenDateTo_D");
        if ($xFromY.val() != "" && $xFromM.val() != "" && $xFromD.val() != "") {
            if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
                return false;
            }
        }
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

    // 食材コード（複数指定）
    if ($("input[name=lngKigyoShokuzaiCodeShiteiMethod]:checked").val() == <%cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>) {
        
        //SQL文字チェック
        cfValidateSQL_ById('strKigyoShokuzaiCode');
        
        //--全角⇒半角
        cfConvertToHankaku_ById('strKigyoShokuzaiCode');
                
        // 改行ごとに配列化して各要素に対してチェックを行う
        var xShokuzaiF =  $("#strKigyoShokuzaiCode").val();
        xShokuzaiF = xShokuzaiF.replace(/\r\n/g, ",");
        xShokuzaiF = xShokuzaiF.replace(/\r/g, ",");
        xShokuzaiF = xShokuzaiF.replace(/\n/g, ",");
        xShokuzaiF = xShokuzaiF.replace(",,", ","); 
        
        var xTempArray = xShokuzaiF.split(",");

        for (var i in xTempArray) {
        
            if (xTempArray[i] != "") {
                $("#strKigyoShokuzaiCodeTemp").val( $.trim(xTempArray[i]) );
                
                //SQL文字チェック
                cfValidateSQL_ById('strKigyoShokuzaiCodeTemp');
                
                //--全角⇒半角
                cfConvertToHankaku_ById('strKigyoShokuzaiCodeTemp');
                
                // 桁数チェック
                if (!cfValidateLength_ById("strKigyoShokuzaiCodeTemp",13)) {
                    $("#strKigyoShokuzaiCode").focus();
                    return false;
                }
                // 英数値チェック
                if (!cfValidateIsSyokuzaiCd_ById('strKigyoShokuzaiCodeTemp','食材コード',true)){
                    $("#strKigyoShokuzaiCode").focus();
                    return false;
                }
            } else {
                xTempArray.splice(i, 1);
            }
        }
    } else {
        // 食材コード（複数指定以外）
        cfValidateSQL_ById('strKigyoShokuzaiCodeFrom');
        //--全角⇒半角
        cfConvertToHankaku_ById('strKigyoShokuzaiCodeFrom');
                
        if (!(cfValidateIsSyokuzaiCd_ById('strKigyoShokuzaiCodeFrom','食材コードFrom',true))){
            return false;
        }
        // 桁数チェック
        if (!cfValidateLength_ById("strKigyoShokuzaiCodeFrom",13)) {
            $("#strKigyoShokuzaiCodeFrom").focus();
            return false;
        }
        
        //範囲指定の場合
        if ($("input[name=lngKigyoShokuzaiCodeShiteiMethod]:checked").val() == <%cwStr(G_CON_SHITEI_METHOD_RANGE) %>) {
            //SQL文字チェック
            cfValidateSQL_ById('strKigyoShokuzaiCodeTo');
            
            //--全角⇒半角
            cfConvertToHankaku_ById('strKigyoShokuzaiCodeTo');
        
            // 桁数チェック
            if (!cfValidateLength_ById("strKigyoShokuzaiCodeTo",13)) {
                $("#strKigyoShokuzaiCodeTo").focus();
                return false;
            }
            
            //大小比較
            if (!(cfValidateIsSyokuzaiCd_ById('strKigyoShokuzaiCodeTo','食材コードTo',true))){
                return false;
            }
            if (!(cfValidateNumCompare_ById('strKigyoShokuzaiCodeFrom', 'strKigyoShokuzaiCodeTo'))) {
                return false;
            }   
        }
    }

    // 食材名称：SQLチェック、桁数チェック
    cfValidateSQL_ById('strKigyoShokuzaiName');
    if (cfValidateZenkakuLength_ById('strKigyoShokuzaiName', 50)==false){
        return false;
    }


    return true;
}


<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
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
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdTnakaAllKaitou]").hide();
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
        ,url        : "../tjf330/kensakuLoad_meisai.asp"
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
        <%'明細ParameterObjの初期化 '%>
        asConsoleLog("明細ParameterObjの初期化");
        apMeisaiParameter.initialize();
        apMeisaiParameter.addFormDefById("hidDisplayCount");
        apMeisaiParameter.addFormDefById("hidEntryType");
        apMeisaiParameter.addFormDefById("hidIraiDayShitei");
        apMeisaiParameter.addFormDefById("hidKaitouKigenShitei");
        apMeisaiParameter.addFormDefById("hidTargetShitei");
        apMeisaiParameter.addFormDefById("hiddateIraiDayDateFrom");
        apMeisaiParameter.addFormDefById("hiddateIraiDayDateTo");
        apMeisaiParameter.addFormDefById("hiddateKaitouKigenDateFrom");
        apMeisaiParameter.addFormDefById("hiddateKaitouKigenDateTo");
        apMeisaiParameter.addFormDefById("hidTankaEndDayAllUpdate");
        apMeisaiParameter.addFormDefById("hidKigyoShokuzaiCodeMethod");
        apMeisaiParameter.addFormDefById("hidKigyoShokuzaiCodeFrom");
        apMeisaiParameter.addFormDefById("hidKigyoShokuzaiCodeTo");
        apMeisaiParameter.addFormDefById("hidKigyoShokuzaiCode");
        apMeisaiParameter.addFormDefById("hidKigyoShokuzaiName");
        apMeisaiParameter.addFormDefById("strWorkCreateDate");
        apMeisaiParameter.addFormDefById("strSourceId");
        apShokuzaiParameter.initialize();
        apShokuzaiParameter.addFormDefById("strWorkCreateDate");
        apShokuzaiParameter.addFormDefById("strSourceId");
        apMitsumoriParameter.initialize();
        apMitsumoriParameter.addFormDefById("strWorkCreateDate");
        apMitsumoriParameter.addFormDefById("strSourceId");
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
'*  JS関数名    : afValidateInput_MeisaiSearch
'*  機能概要    : 入力検索条件を検証する(明細表示部)
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function afValidateInput_MeisaiSearch() {
    var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
    var $xObj;
    for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
        <%'名称：禁則チェック・全角文字数チェック(30) '%>
        $xObj = $("#strPrototypeName_" + xIdx);
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 30)) {
            return false;
        }
        <%'数量：数値チェック(8,0) '%>
        $xObj = $("#lngPrototypeAmount_" + xIdx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 8, 0)) {
            return false;
        }
        <%'倍率：数値チェック(4,3) '%>
        $xObj = $("#curPrototypeRate_" + xIdx);
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 4, 3)) {
            return false;
        }
        <%'ファイル名：ファイル名禁則チェック・半角文字数チェック(100) '%>
        $xObj = $("#strPrototypeFileName_" + xIdx);
        if (!cfValidateFileName_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 100)) {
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
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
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
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
            break;
        case "lngCurrentPage":              <%'指定ページへ移動'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val());
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
            $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
            break;
        case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
            $("#hidCurrentPage").val($("#hidMaxPage").val());
            break;
        case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
            $("#hidCurrentPage").val(1);
            break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdTnakaAllKaitou]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMeisaiParameterの初期化(パラメータ項目探索)は、asMeisaiSearch_CallBack内で実施。'%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["lngDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,url        : "../tjf330/kensakuLoad_meisai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
<%'
'************************************************************************
'*  JS関数名    : asShokuzaiSearch
'*  機能概要    : 食材登録依頼検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asShokuzaiSearch(vKigyoCode, vShiiresakiCode, vRecordNum) {

    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdTnakaAllKaitou]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["hidstrKigyoCd"] = vKigyoCode;
    xDataMap["hidstrShiiresakiCd"] = vShiiresakiCode;
    xDataMap["hidSelectRecordNum"] = vRecordNum;
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asShokuzaiSearch"
        ,url        : "../tjf330/kensakuLoad_shokuzai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asShokuzaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

function asShokuzaiSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidShokuzaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:

            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apShokuzaiParameter.initialize();
            apShokuzaiParameter.addFormDefById("lngCurrentPage");
            apShokuzaiParameter.addFormDefById("lngMeisaiDisplayCount");
            apShokuzaiParameter.addFormDefById("strWorkCreateDate");
            apShokuzaiParameter.addFormDefById("strWorkCreateDate_S");
            apShokuzaiParameter.addFormDefById("lngRecordCnt");
            apShokuzaiParameter.addFormDefById("hidCurrentPage");
            apShokuzaiParameter.addFormDefById("hidMaxPage");
            apShokuzaiParameter.addFormDefById("strSourceId");

            apShokuzaiParameter.addFormDefById("hidDisplayCount");
            apShokuzaiParameter.addFormDefById("hidEntryType");
            apShokuzaiParameter.addFormDefById("hidIraiDayShitei");
            apShokuzaiParameter.addFormDefById("hidKaitouKigenShitei");
            apShokuzaiParameter.addFormDefById("hidTargetShitei");
            apShokuzaiParameter.addFormDefById("hiddateIraiDayDateFrom");
            apShokuzaiParameter.addFormDefById("hiddateIraiDayDateTo");
            apShokuzaiParameter.addFormDefById("hiddateKaitouKigenDateFrom");
            apShokuzaiParameter.addFormDefById("hiddateKaitouKigenDateTo");
            apShokuzaiParameter.addFormDefById("hidKigyoShokuzaiCodeMethod");
            apShokuzaiParameter.addFormDefById("hidKigyoShokuzaiCodeFrom");
            apShokuzaiParameter.addFormDefById("hidKigyoShokuzaiCodeTo");
            apShokuzaiParameter.addFormDefById("hidKigyoShokuzaiCode");
            apShokuzaiParameter.addFormDefById("hidKigyoShokuzaiName");
            apShokuzaiParameter.addFormDefById("hidstrKigyoCd");
            apShokuzaiParameter.addFormDefById("hidSelectID");
            
            $("#idMessageBlock_Update").hide();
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
        case <% cwStr(P_CON_RESULT_MAX_RECORD_NUMBER_OVER) %>:
            <%' レコード件数超過 '%>
            asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_MAX_RECORD_NUMBER_OVER) %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            break;
    }
}
    
<%'
'************************************************************************
'*  JS関数名    : asReDisplay_ShokuzaiSearch
'*  機能概要    : 食材登録依頼再表示処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asReDisplay_ShokuzaiSearch(vObj) {
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
                $("#hidCurrentPage").val(1);
                break;
            case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
                break;
            case "lngCurrentPage":              <%'指定ページへ移動'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val());
                break;
            case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
                break;
            case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
                $("#hidCurrentPage").val($("#hidMaxPage").val());
                break;
            case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
                $("#hidCurrentPage").val(1);
                break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdTnakaAllKaitou]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apShokuzaiParameterの初期化(パラメータ項目探索)は、asShokuzaiSearch_CallBack内で実施。'%>
    var xDataMap = apShokuzaiParameter.getDataMap();
    xDataMap["hidDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["strSourceId"] = vObj.id;
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_ShokuzaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divResult_ShokuzaiSearch"
        ,name       : "asReDisplay_ShokuzaiSearch"
        ,url        : "../tjf330/kensakuLoad_shokuzai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asShokuzaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}
<%'
'************************************************************************
'*  JS関数名    : asIraiTorikeshiLayer
'*  機能概要    : 依頼取消レイヤ表示
'*  引数        : vIdx  :  選択レコードのインデックス
'*              : vMode :  1:食材登録依頼 2:見積依頼
'*  備考        : 
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'*              : Rev 21.4.27  【保守対応】No.239 食材マスタで更新エラーとなる不具合(help-6614) by 松尾
'************************************************************************
%>
function asOpenIraiTorikeshiLayer(vIdx, vMode, vBotton) {
    var xTargetShokuzai
    var xKaitouCode

    //機能別処理
    if (vMode == <% cwStr(P_CON_IRAI_TORIKESHI_MODE_SHIIRESAKI_SHOKUZAI) %> || 
        vMode == <% cwStr(P_CON_IRAI_TORIKESHI_MODE_KIGYO_SHOKUZAI) %> || 
        vMode == <% cwStr(P_CON_IRAI_TORIKESHI_MODE_TENPO_SHOKUZAI) %>){
        //食材登録依頼
        
        xTargetShokuzai = $("#hidKigyoShokuzaiCode_" + vIdx).val() + "：" + $("#hidKigyoShokuzaiName_" + vIdx).val() //対象食材情報
        xKaitouCode = $("#hidKaitouKubunCode_" + vIdx).val() + $("#hidNeedCommentFlg_" + vIdx).val()                 //回答区分リスト値(回答コード + コメント必須ﾌﾗｸﾞ)


    }else{
        //見積依頼
        
        //チェック状態を確認
        if($("#blnDeleteFlg_" + vIdx).prop('checked')) {
            if (confirm("単価変更無しにチェックされていますが、\n依頼取消レイヤを表示してもよろしいですか？") == false){
                return false;
            }
        }
        
        xTargetShokuzai = $("#hidKigyoShokuzaiCode_" + vIdx).val() + "：" + $("#hidKigyoShokuzaiName_" + vIdx).val() + "【" + $("#hidMitsumoriNumber_" + vIdx).val() + "】" //対象食材情報
    }

    //ﾛｸﾞｲﾝ別処理
    if (vMode == <% cwStr(P_CON_IRAI_TORIKESHI_MODE_SHIIRESAKI_SHOKUZAI) %> || 
        vMode == <% cwStr(P_CON_IRAI_TORIKESHI_MODE_SHIIRESAKI_MITSUMORI) %>){
        //仕入先
        $("#spanIraiTorikeshiShiiresakiCommentLabel").html("○コメント入力");
        $("#strIraiTorikeshiShiiresakiComment").val($("#hidShiiresakiComment_" + vIdx).val()); //仕入先コメント代入
        $("#spanIraiTorikeshiKigyoComment").html($("#hidKigyoComment_" + vIdx).val().replace(/\n/g, "<br>")); //企業コメント代入
        $("#spanIraiTorikeshiKaitouKubun").html(""); //回答区分ラベル初期化
        $("#divIraiTorikeshiKigyoComment").hide(); //企業コメントテキストエリア非表示
        if ($("#hidStatusCode_" + vIdx).val() == <%cwStr(P_CON_STATUS_KUBUN_FINISH_SHORI)%> || $("#hidStatusCode_" + vIdx).val() == <%cwStr(P_CON_STATUS_KUBUN_IRAI_TORIKESHI_FINISH)%>){ //処理済み、依頼取消確定済
            $("#divIraiTorikeshi_Button_Shiiresaki").hide();
            $("#spanIraiTorikeshiShiiresakiComment").html($("#hidShiiresakiComment_" + vIdx).val().replace(/\n/g, "<br>"));
            $("#divIraiTorikeshiShiiresakiComment").hide();
            $("#spanIraiTorikeshiKaitouKubun").html($("#hidKaitouKubunName_" + vIdx).val());
            $("#idIraiTorikeshiKaitouKubun").hide();
            $("#spanIraiTorikeshiKaitouKubun").show();
        }else{
            if (afExistValueToSelectBox($("#hidKaitouKubunCode_" + vIdx).val() + $("#hidNeedCommentFlg_" + vIdx).val())){ //回答区分リストに存在するかチェック
                $("#idIraiTorikeshiKaitouKubun").val(parseInt($("#hidKaitouKubunCode_" + vIdx).val() + $("#hidNeedCommentFlg_" + vIdx).val(), 10));
            }else{
                $("#idIraiTorikeshiKaitouKubun").val("");
            }
            $("#idIraiTorikeshiKaitouKubun").show();
            $("#spanIraiTorikeshiKaitouKubun").hide();
            $("#divIraiTorikeshi_Button_Shiiresaki").show();
            $("#strIraiTorikeshiShiiresakiComment").val($("#hidShiiresakiComment_" + vIdx).val());
            $("#divIraiTorikeshiShiiresakiComment").show();
        }

    }else{
        //企業
        $("#spanIraiTorikeshiShiiresakiCommentLabel").html("○仕入先からのコメント");
        $("#idIraiTorikeshiKaitouKubun").val("");
        $("#spanIraiTorikeshiShiiresakiComment").html($("#hidShiiresakiComment_" + vIdx).val().replace(/\n/g, "<br>"));
        $("#spanIraiTorikeshiKaitouKubun").html($("#hidKaitouKubunName_" + vIdx).val());
        $("#idIraiTorikeshiKaitouKubun").hide();
        $("#spanIraiTorikeshiKaitouKubun").show();
        $("#divIraiTorikeshiShiiresakiComment").hide();
        if ($("#hidStatusCode_" + vIdx).val() == <%cwStr(P_CON_STATUS_KUBUN_FINISH_SHORI)%> || $("#hidStatusCode_" + vIdx).val() == <%cwStr(P_CON_STATUS_KUBUN_IRAI_TORIKESHI_FINISH)%>
            || vMode == <% cwStr(P_CON_IRAI_TORIKESHI_MODE_TENPO_SHOKUZAI) %> || vMode == <% cwStr(P_CON_IRAI_TORIKESHI_MODE_TENPO_MITSUMORI) %>){
            //処理済、依頼取消確定、店舗ログイン時
            $("#divIraiTorikeshi_Button_Kigyo").hide();
            $("#spanIraiTorikeshiKigyoComment").html($("#hidKigyoComment_" + vIdx).val().replace(/\n/g, "<br>"));
            $("#divIraiTorikeshiKigyoComment").hide();
            $("#spanIraiTorikeshiKigyoComment").show();
        }else{
            $("#divIraiTorikeshi_Button_Kigyo").show();
            $("#strIraiTorikeshiKigyoComment").val($("#hidKigyoComment_" + vIdx).val());
            $("#divIraiTorikeshiKigyoComment").show();
            $("#spanIraiTorikeshiKigyoComment").hide();

        }
    }
    $("#idMessageBlock_IraiTorikeshi").hide();
    $("#idIraiTorikeshiTargetName").html(xTargetShokuzai);
    $("#hidIraiTorikeshiTargetID").val($("#hidID_" + vIdx).val());
    $("#hidIraiTorikeshiTargetIdx").val(vIdx);
    $("#hidIraiTorikeshiMode").val(vMode);
    $("#divIraiTorikeshiLayerInput").show();
    apblnModified = false;
    asShowIraiTorikeshiLayer("divIraiTorikeshi");

}
<%'
'************************************************************************
'*  JS関数名    : asIraiTorikeshi_Common
'*  機能概要    : 依頼取消共通処理
'*  引数        : vBtn: 1:実行 2:承認 3:却下
'*  備考        : 無し
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
function asIraiTorikeshi_Common(vBtn) {
    var xShoriMode = $("#hidIraiTorikeshiMode").val();

    if (xShoriMode == <%cwStr(P_CON_IRAI_TORIKESHI_MODE_SHIIRESAKI_SHOKUZAI)%>
         || xShoriMode == <%cwStr(P_CON_IRAI_TORIKESHI_MODE_KIGYO_SHOKUZAI)%>
         || xShoriMode == <%cwStr(P_CON_IRAI_TORIKESHI_MODE_TENPO_SHOKUZAI)%>){
        asIraiTorikeshi_Shokuzai(vBtn);
    }else{
        asIraiTorikeshi_Mitsumori(vBtn);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asIraiTorikeshi_Shokuzai
'*  機能概要    : 依頼取消処理
'*  引数        : vBtn     : 1:実行 2:承認 3:却下
'*              : vopt_Idx : Index(企業ﾛｸﾞｲﾝ用)
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 16.7.28 リンク押下時のspanをaタグへ変更する修正 by 藤本
'*              : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
function asIraiTorikeshi_Shokuzai(vBtn, vopt_Idx) {
    var xID

    if (vBtn == <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI)%>){
        xID = $("#hidID_" + vopt_Idx).val();
    }else{
        xID = $("#hidIraiTorikeshiTargetID").val();
    }

    if (asIraiTorikeshi_Check(vBtn) == false){
        return false;
    }

    var xMsg = afIraiTorikeshiMessage(vBtn, <%cwStr(P_CON_SHORI_MODE_SYOKUZAI_TOUROKU)%>)
    if (confirm(xMsg) == false){
        return false;
    }

    $("#hidSelectID").val(xID)

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apShokuzaiParameter.getDataMap();
    <% If apblnIsShiire Then %>
        //仕入先ログイン
        var xKaitouKubuntemp = $("#idIraiTorikeshiKaitouKubun").val();
        var xKaitouKubun = xKaitouKubuntemp.substring(0, xKaitouKubuntemp.length - 1);
        xDataMap["idIraiTorikeshiKaitouKubun"] = xKaitouKubun;
        xDataMap["strIraiTorikeshiShiiresakiComment"] = afAjaxSearch_EscapeSJIS($("#strIraiTorikeshiShiiresakiComment").val());
    <% Else %>
        //企業ログイン
        xDataMap["strIraiTorikeshiKigyoComment"] = afAjaxSearch_EscapeSJIS($("#strIraiTorikeshiKigyoComment").val());
    <% End If %>
    xDataMap["lngPushButtonKubun"] = vBtn;
    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asUpdate_Meisai"
        ,url        : "../tjf330/meisaiAjax_update_shokuzai.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            var xIndex
            if (vBtn == <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI)%>){
                xIndex = vopt_Idx;
            }else{
                xIndex = $("#hidIraiTorikeshiTargetIdx").val();
            }
            //ajaxでエラーがあった場合、ﾒｯｾｰｼﾞを出力する
            if (json.lngResultCode != <%cwStr(G_CON_RESULT_CODE_SUCCESSFUL)%>){ 
                if (vBtn == <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI)%>){
                    asShowMessage_Update(json.strResultMessage);
                }else{
                    asShowMessage_IraiTorikeshi(json.strResultMessage);
                }
            }else {
                switch (vBtn){
                    case <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_EXECUTE)%>:       <%'実行ボタン'%>
                        asShowMessage_IraiTorikeshi(json.strResultMessage);
                        break;
                    case <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_SHONIN)%>:       <%'承認ボタン'%>
                        asShowMessage_IraiTorikeshi(json.strResultMessage);
                        $("#spanIraiTorikeshiKakuninMessage_" +  xIndex).show();
                        break;
                    case <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_REJECT)%>:       <%'却下ボタン'%>
                        asShowMessage_IraiTorikeshi(json.strResultMessage);
                        $("#spanIraiTorikeshiKakuninMessage_" +  xIndex).show();
                        break;
                }
                
                $("#divIraiTorikeshiLayerInput").hide();
                $("#idIraiTorikeshi_" +  xIndex).hide();
                $("#imgIraiTorikeshiCheck_" + xIndex).hide();
                $("#idKigyoShokuzaiCode_" + xIndex + " a").removeAttr("href");
                $("#idShokuzaiName_" + xIndex + " a").removeAttr("href");
            }

        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_IraiTorikeshi("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            apblnModified = false;
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });
    
}

<%'
'************************************************************************
'*  JS関数名    : asIraiTorikeshi_Check
'*  機能概要    : 依頼取消時チェック
'*  引数        : vBtn: 1:実行 2:承認 3:却下
'*  備考        : 無し
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
function asIraiTorikeshi_Check(vBtn) {
    var $xObj
    <% If apblnIsShiire Then %>
        //仕入先ログイン時
        $xObj = $("#idIraiTorikeshiKaitouKubun") //回答区分チェック
        if (!cfValidateIsBlank_jQueryObj($xObj, "回答区分")) {
            return false;
        }
        var xNeedCommentKubun = cfRight($xObj.val(), 1);
        $xObj = $("#strIraiTorikeshiShiiresakiComment")[0];
        if (xNeedCommentKubun == "1"){ //選択回答区分がコメント必須であれば、仕入先コードをチェック
            if (afCountLength($xObj.value) == 0) {
                alert("コメントを入力してください。");
                $xObj.focus();
                return false;
            }
        }
    <% Else %>
        //企業ﾛｸﾞｲﾝ時(本部のみ)
        if (vBtn == <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_SHONIN)%> || vBtn == <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI)%>){ //依頼取消、承認時チェックなし
            return true;
        }
        $xObj = $("#strIraiTorikeshiKigyoComment")[0];
        if (afCountLength($xObj.value) == 0) {
            alert("コメントを入力してください。");
            $xObj.focus();
            return false;
        }
    <% End If %>
    if (afValidateZenkakuLength_jQueryObj($xObj, <%cwStr(P_CON_INPUT_COMMENT_LIMIT)%>) == false) {
        return false;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asMitsumoriSearch
'*  機能概要    : 見積依頼検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asMitsumoriSearch(vKigyoCode, vShiiresakiCode, vRecordNum) {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdTnakaAllKaitou]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["hidstrKigyoCd"] = vKigyoCode;
    xDataMap["hidstrShiiresakiCd"] = vShiiresakiCode;
    xDataMap["hidSelectRecordNum"] = vRecordNum;
    asDebugShowMap(xDataMap, "asMeisaiSearch")
    <%' 明細Divをクリア '%>
    $("#divMeisai").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divMeisai"
        ,name       : "asMitsumoriSearch"
        ,url        : "../tjf330/kensakuLoad_mitsumori.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMitsumoriSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

function asMitsumoriSearch_success(responseText, textStatus, jqXHR) {
    switch ($("#hidMitsumoriSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:

            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            <%If apblnIsShiire Then %>
                $("img[name=imgCmdTnakaAllKaitou]").show();
            <%End If %>
            <%'明細ParameterObjの初期化 '%>
            asConsoleLog("明細ParameterObjの初期化");
            apMitsumoriParameter.initialize();
            apMitsumoriParameter.addFormDefById("lngCurrentPage");
            apMitsumoriParameter.addFormDefById("lngMeisaiDisplayCount");
            apMitsumoriParameter.addFormDefById("strWorkCreateDate");
            apMitsumoriParameter.addFormDefById("strWorkCreateDate_M");
            apMitsumoriParameter.addFormDefById("lngRecordCnt");
            apMitsumoriParameter.addFormDefById("hidCurrentPage");
            apMitsumoriParameter.addFormDefById("hidMaxPage");
            apMitsumoriParameter.addFormDefById("strSourceId");
            apMitsumoriParameter.addFormDefById("hidAllSelectOrCansel");

            apMitsumoriParameter.addFormDefById("hidDisplayCount");
            apMitsumoriParameter.addFormDefById("hidEntryType");
            apMitsumoriParameter.addFormDefById("hidIraiDayShitei");
            apMitsumoriParameter.addFormDefById("hidKaitouKigenShitei");
            apMitsumoriParameter.addFormDefById("hidTargetShitei");
            apMitsumoriParameter.addFormDefById("hiddateIraiDayDateFrom");
            apMitsumoriParameter.addFormDefById("hiddateIraiDayDateTo");
            apMitsumoriParameter.addFormDefById("hiddateKaitouKigenDateFrom");
            apMitsumoriParameter.addFormDefById("hiddateKaitouKigenDateTo");
            apMitsumoriParameter.addFormDefById("hidstrKigyoCd");
            apMitsumoriParameter.addFormDefById("hidSelectID");
            apMitsumoriParameter.addFormDefById("hidTankaEndDayAllUpdate");
            apMitsumoriParameter.addFormDefById("hidKigyoShokuzaiCodeMethod");
            apMitsumoriParameter.addFormDefById("hidKigyoShokuzaiCodeFrom");
            apMitsumoriParameter.addFormDefById("hidKigyoShokuzaiCodeTo");
            apMitsumoriParameter.addFormDefById("hidKigyoShokuzaiCode");
            apMitsumoriParameter.addFormDefById("hidKigyoShokuzaiName");

            var xlngRecordCnt = $("#lngRecordCnt").val() - 0;
            for (var xIdx = 0; xIdx < xlngRecordCnt ; xIdx++) {
                <%If apblnIsShiire Then %>
                    apMitsumoriParameter.addFormDefById("blnDeleteFlg_" + xIdx);
                <%End If%>
                apMitsumoriParameter.addFormDefById("hidID_" + xIdx);
            }
            $("#idMessageBlock_Update").hide();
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
        case <% cwStr(P_CON_RESULT_MAX_RECORD_NUMBER_OVER) %>:
            <%' レコード件数超過 '%>
            asShowMessage("<% Response.Write afGetMessage(P_CON_RESULT_MAX_RECORD_NUMBER_OVER) %>");
            break;
        default:
            <%' エラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            break;
    }
}

    
<%'
'************************************************************************
'*  JS関数名    : asReDisplay_MitsumoriSearch
'*  機能概要    : 見積依頼再表示処理
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asReDisplay_MitsumoriSearch(vObj) {
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
            case "imgPagePrev2_MeisaiSearch":   <%'先頭ページに戻る'%>
                $("#hidCurrentPage").val(1);
                break;
            case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val() - 1);
                break;
            case "lngCurrentPage":              <%'指定ページへ移動'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val());
                break;
            case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val() - 0 + 1);
                break;
            case "imgPageNext2_MeisaiSearch":   <%'最終ページに進む'%>
                $("#hidCurrentPage").val($("#hidMaxPage").val());
                break;
            case "lngMeisaiDisplayCount":       <%'表示件数変更'%>
                $("#hidCurrentPage").val(1);
                break;
            case "imgSelectAll_MeisaiSearch":       <%'全選択'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val());
                $("#hidAllSelectOrCansel").val(1);
                $("#hidTankaNotChangeFlg").val(1);
                break;
            case "imgSelectAllCancel_MeisaiSearch":       <%'全選択解除'%>
                $("#hidCurrentPage").val($("#lngCurrentPage").val());
                $("#hidAllSelectOrCansel").val(0);
                $("#hidTankaNotChangeFlg").val(0);
                break;
        }
    }
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdTnakaAllKaitou]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    <%'apMitsumoriParameterの初期化(パラメータ項目探索)は、asMitsumoriSearch_CallBack内で実施。'%>
    var xDataMap = apMitsumoriParameter.getDataMap();
    xDataMap["hidDisplayCount"] = xDataMap["lngMeisaiDisplayCount"];
    xDataMap["lngCurrentPage"] = xDataMap["hidCurrentPage"];
    xDataMap["strSourceId"] = vObj.id;
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MitsumoriSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divResult_MitsumoriSearch"
        ,name       : "asReDisplay_MitsumoriSearch"
        ,url        : "../tjf330/kensakuLoad_Mitsumori.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asMitsumoriSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}

<%'
'************************************************************************
'*  JS関数名    : asIraiTorikeshi_Mitsumori
'*  機能概要    : 依頼取消処理
'*  引数        : vBtn      : 1:実行 2:承認 3:却下 4:依頼取消
'*              : vopt_Idx : Index(企業ﾛｸﾞｲﾝ用)
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
'************************************************************************
%>
function asIraiTorikeshi_Mitsumori(vBtn, vopt_Idx) {
    
    var xID
    if (vBtn == <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI)%>){
        xID = $("#hidID_" + vopt_Idx).val();
    }else{
        xID = $("#hidIraiTorikeshiTargetID").val()
    }

    if (asIraiTorikeshi_Check(vBtn) == false){
        return false;
    }
    xMsg = afIraiTorikeshiMessage(vBtn, <%cwStr(P_CON_SHORI_MODE_MITSUMORI)%>)
    if (confirm(xMsg) == false){
        return false;
    }

    $("#hidSelectID").val(xID);

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMitsumoriParameter.getDataMap();
    <% If apblnIsShiire Then %>
        //仕入先ログイン
        var xKaitouKubuntemp = $("#idIraiTorikeshiKaitouKubun").val();
        var xKaitouKubun = xKaitouKubuntemp.substring(0, xKaitouKubuntemp.length - 1);
        xDataMap["idIraiTorikeshiKaitouKubun"] = xKaitouKubun;
        xDataMap["strIraiTorikeshiShiiresakiComment"] = afAjaxSearch_EscapeSJIS($("#strIraiTorikeshiShiiresakiComment").val());
    <% Else %>
        //企業ログイン
        xDataMap["strIraiTorikeshiKigyoComment"] = afAjaxSearch_EscapeSJIS($("#strIraiTorikeshiKigyoComment").val());
    <% End If %>
    xDataMap["lngPushButtonKubun"] = vBtn;

    asDebugShowMap(xDataMap, "asUpdate_Meisai");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asUpdate_Meisai"
        ,url        : "../tjf330/meisaiAjax_update_mitsumori.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            var xIndex
            if (vBtn == <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI)%>){
                    xIndex = vopt_Idx;
            }else{
                    xIndex = $("#hidIraiTorikeshiTargetIdx").val();
            }
            //ajaxでエラーがあった場合、ﾒｯｾｰｼﾞを出力する
            if (json.lngResultCode != <%cwStr(G_CON_RESULT_CODE_SUCCESSFUL)%>){ 
                if (vBtn == <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI)%>){
                    asShowMessage_Update(json.strResultMessage);
                }else{
                    asShowMessage_IraiTorikeshi(json.strResultMessage);
                }
            }else {
                switch (vBtn){
                    case <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_EXECUTE)%>:       <%'実行ボタン'%>
                        asShowMessage_IraiTorikeshi(json.strResultMessage);
                        break;
                    case <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_SHONIN)%>:       <%'承認ボタン'%>
                        asShowMessage_IraiTorikeshi(json.strResultMessage);
                        $("#spanIraiTorikeshiKakuninMessage_" +  xIndex).show();
                        break;
                    case <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_REJECT)%>:       <%'却下ボタン'%>
                        asShowMessage_IraiTorikeshi(json.strResultMessage);
                        $("#spanIraiTorikeshiKakuninMessage_" +  xIndex).show();
                        break;
                }
                $("#divIraiTorikeshiLayerInput").hide();

                //依頼取消されたレコードを使用不可に
                $("#blnDeleteFlg_" + xIndex).prop("disabled", true).removeClass("blnDeleteFlg");
                $("#blnDeleteFlg_" + xIndex).prop("checked", false);
                $("#blnDeleteFlg_" + xIndex).prop("disabled", true);
                $("#idIraiTorikeshi_" + xIndex).hide();
                $("#imgIraiTorikeshiCheck_" + xIndex).hide();
                $("#idKigyoShokuzaiCode_" + xIndex + " a").removeAttr("href");
                $("#idShokuzaiName_" + xIndex + " a").removeAttr("href");
                $("#idKigyoShokuzaiCode_" + xIndex).removeClass("forLinkText");
                $("#idShokuzaiName_" + xIndex).removeClass("forLinkText");
                $("#idKigyoShokuzaiCode_" + xIndex).removeAttr("onclick");
                $("#idShokuzaiName_" + xIndex).removeAttr("onclick");
            }

        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage_IraiTorikeshi("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
            <%If agblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            apblnModified = false;
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });

}
<%
'************************************************************************
'*  JS関数名    : asTankaNotChangeAllKaitouCheck
'*  機能概要    : 単価変更無し一括回答チェック状態確認
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function afTankaNotChangeAllKaitouCheck(){
    var xtemp = $("input[name=blnDeleteFlg]:checked").val()

    if ($("#hidTankaNotChangeFlg").val() != 1){
        if ($("input[name=blnDeleteFlg]:checked").val() != 1){
            alert('単価変更無しを一つ以上選択してください。');
            return false;
        }
    }

    return true;
}
<%
'************************************************************************
'*  JS関数名    : asTankaNotChangeAllKaitou
'*  機能概要    : 単価変更無し一括回答処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
var apResultTankaNotChangeAllKaitou
function asTankaNotChangeAllKaitou(){
        
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    $("img[name=imgCmdTnakaAllKaitou]").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%' パラメータ取得 '%>
    var xDataMap = apMitsumoriParameter.getDataMap();
    asDebugShowMap(xDataMap, "asTankaNotChangeAllKaitou");
    <%' Ajax実行 '%>

    csAspitAjaxJSON({
        name       : "asUpdate_Meisai"
        ,url        : "../tjf330/mitsumoriAjax_NotChange_AllKaitou.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            apResultTankaNotChangeAllKaitou = json;
            switch (apResultTankaNotChangeAllKaitou.lngResultCode) {
                case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                    asShowMessage(json.strResultMessage);
                    break;
                case <% cwStr(P_CON_RESULT_CODE_TANKA_NOT_CHANGE_PREEXE_CHECK) %>:
                    <%' 食材コード重複 '%>
                    asShowMessage_TankaNotChangeAllKaitou(json.strResultMessage);
                    $("img[name=imgCmdTnakaAllKaitou]").show();
                    $("#divMeisai").show();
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
            <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
            asToggleDivKensaku(false);
            afAjaxWaitHide();
        }
    });

}
<%
'************************************************************************
'*  JS関数名    : asOpenNewWindowTMF210_Shokuzai
'*  機能概要    : 食材登録依頼の業者食材マスタ（TMF210）を起動
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asOpenNewWindowTMF210_Shokuzai(vSessionId, vSysDate, vServerName, vKeyId){

    var apWindowRegistTMF210;

    if (apWindowRegistTMF210 != null && !apWindowRegistTMF210.closed) {
        apWindowRegistTMF210.close();
    }
    apWindowRegistTMF210
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowRegistTMF210"
                    , "width=1250,height=550,toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    frmOpenTMF210.shoriMode.value = 12;
    frmOpenTMF210.sessionId.value = vSessionId;
    frmOpenTMF210.workCreateDate.value = vSysDate;
    frmOpenTMF210.serverName.value = vServerName;
    frmOpenTMF210.keyId.value = vKeyId;
    frmOpenTMF210.submit();


}
<%
'************************************************************************
'*  JS関数名    : asOpenNewWindowTMF210_Mitsumori
'*  機能概要    : 見積依頼の業者食材マスタ（TMF210）を起動
'*  引数        : vShokuzaiCode：食材コード
'*  戻り値      : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'************************************************************************
%>
function asOpenNewWindowTMF210_Mitsumori(vShokuzaiId, vSessionId, vSysDate, vServerName, vKeyId){

    var apWindowRegistTMF210;

    if (apWindowRegistTMF210 != null && !apWindowRegistTMF210.closed) {
        apWindowRegistTMF210.close();
    }
    apWindowRegistTMF210
        = window.open("../../../food/common_t/vbs_null.asp"
                    , "WindowRegistTMF210"
                    , "width=1250,height=550,toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    frmOpenTMF210.shoriMode.value = 4;
    frmOpenTMF210.shokuzaiId.value = vShokuzaiId;
    frmOpenTMF210.sessionId.value = vSessionId;
    frmOpenTMF210.workCreateDate.value = vSysDate;
    frmOpenTMF210.serverName.value = vServerName;
    frmOpenTMF210.keyId.value = vKeyId;
    frmOpenTMF210.submit();

}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asShowMessage_TankaNotChangeAllKaitou(vMessage) {
    $("#spanMessage_TankaNotChangeAllKaitou").html(vMessage);
    $("#idMessageBlock_TankaNotChangeAllKaitou").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Update
'*  機能概要    : 指定メッセージを表示する(依頼取消後)
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 16.4.22 新規作成 by 力久
'************************************************************************
%>
function asShowMessage_Update(vMessage) {
    $("#spanMessage_Update").html(vMessage);
    $("#idMessageBlock_Update").show();
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asNotRegistShokuzaiAlert
'*  機能概要    : 未登録食材クリック時にアラートを表示する
'*  引数        : vTargetShitei : 検索条件「対象」 1:未処理 2:処理済み
'*  備考        : 
'*  更新履歴    : Rev 17.5.11 No.17_021 見積依頼データ連携改修（s-689） by 力久
'************************************************************************
%>
function asNotRegistShokuzaiAlert(vTargetShitei) {
    if (vTargetShitei == <%cwStr(P_CON_TARGET_SHORI_NOT_COMPLETE)%>){
        alert("未登録の食材です。登録依頼一覧から登録を行ってください");
    }else{
        alert("この食材は業者企業食材マスタに移動できません");
    }
}
<%
'************************************************************************
'*	JS関数名    : afCountLength
'*	機能概要    : strのバイト数計算
'*	引数        : str : 文字列
'*	備考        : 無し
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
function afCountLength(str) { 
    var r = 0; 
    for (var i = 0; i < str.length; i++) { 
        var c = str.charCodeAt(i); 
        // Shift_JIS: 0x0 ～ 0x80, 0xa0 , 0xa1 ～ 0xdf , 0xfd ～ 0xff 
        // Unicode : 0x0 ～ 0x80, 0xf8f0, 0xff61 ～ 0xff9f, 0xf8f1 ～ 0xf8f3 
        if ( (c >= 0x0 && c < 0x81) || (c == 0xf8f0) || (c >= 0xff61 && c < 0xffa0) || (c >= 0xf8f1 && c < 0xf8f4)) { 
            r += 1; 
        } else { 
            r += 2; 
        } 
        //改行コードの文字数追加
        <% If Not cfGetBrowserName() = "Internet Explorer" Then %>
            if (c == 10){
                r += 1; 
            }
        <% End If %>
        } 
    return r; 
} 
<%
'************************************************************************
'*	JS関数名    : afValidateZenkakuLength_jQueryObj
'*	機能概要    : コメントの最大長チェック
'*	引数        : $Obj      : チェックするテキストボックスのオブジェクト
'*	            : maxLength : 文字列の最大長
'*	備考        : 無し
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
function afValidateZenkakuLength_jQueryObj(txtBox,maxLength) {
    var xValue=txtBox.value;
    var cnt = 0;
    for(var i=0; i<xValue.length; i++){
        var c = xValue.charCodeAt(i);
        // Shift_JIS: 0x0 ～ 0x80, 0xa0 , 0xa1 ～ 0xdf , 0xfd ～ 0xff 
        // Unicode : 0x0 ～ 0x80, 0xf8f0, 0xff61 ～ 0xff9f, 0xf8f1 ～ 0xf8f3 
        if ( (c >= 0x0 && c < 0x81) || (c == 0xf8f0) || (c >= 0xff61 && c < 0xffa0) || (c >= 0xf8f1 && c < 0xf8f4)) { 
            cnt += 1; 
        } else { 
            cnt += 2; 
        } 
        //改行コードの文字数追加
        <% If Not cfGetBrowserName() = "Internet Explorer" Then %>
            if (c == 10){
                cnt += 1; 
            }
        <% End If %>
        }
    if (cnt > maxLength){
        alert("全角"+parseInt(maxLength / 2) + "文字以内で入力してください(半角は2文字で1文字カウント)");
        <%'ロックされていない場合のみセットフォーカス%>
        if(txtBox.disabled == false){
            txtBox.focus();
        }
        return false;
    }
    return true;
}
<%'
'************************************************************************
'*  JS関数名    : asChangeKigyoShokuzaiCodeShiteiMethod
'*  機能概要    : コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
function asChangeKigyoShokuzaiCodeShiteiMethod() {
    var xKigyoShokuzaiCodeShiteiMethod = $("#idKigyoShokuzaiCodeShiteiMethod input[name=lngKigyoShokuzaiCodeShiteiMethod]:checked").val();
    switch (xKigyoShokuzaiCodeShiteiMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            //値指定 or 前方一致
            $("#strKigyoShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strKigyoShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
            $("#strKigyoShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
            $("#idKigyoShokuzaiCodeTextArea").hide();
            $("#idKigyoShokuzaiCodeText").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
            //複数指定
            $("#strKigyoShokuzaiCodeFrom").prop("disabled", true).addClass("txtDisabled");
            $("#strKigyoShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
            $("#strKigyoShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
            $("#idKigyoShokuzaiCodeText").hide();
            $("#idKigyoShokuzaiCodeTextArea").show();
            break;
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
            //範囲指定
            $("#strKigyoShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
            $("#strKigyoShokuzaiCodeTo").prop("disabled", false).removeClass("txtDisabled");
            $("#strKigyoShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
            $("#idKigyoShokuzaiCodeTextArea").hide();
            $("#idKigyoShokuzaiCodeText").show();
            break;
    }
}
<%'
'************************************************************************
'*  JS関数名    : afExistValueToSelectBox
'*  機能概要    : セレクトボックスに特定値が存在するかチェック
'*  引数        : vValue : 検索値
'*  備考        : 無し
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
function afExistValueToSelectBox(vValue) {
    var obj = $("#idIraiTorikeshiKaitouKubun").children();
    for( var i=0; i<obj.length; i++ ){
        if (obj.eq(i).val() == vValue){
            return true;
        }
    }
    return false;
}
<%'
'************************************************************************
'*  JS関数名    : asShowMessage_IraiTorikeshi
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
function asShowMessage_IraiTorikeshi(vMessage) {
    $("#spanMessage_IraiTorikeshi").html(vMessage);
    $("#idMessageBlock_IraiTorikeshi").show();
    afAjaxWaitHide();
}
<%'
'************************************************************************
'*  JS関数名    : afIraiTorikeshiMessage
'*  機能概要    : 依頼取消を実行する際のメッセージを取得
'*  引数        : vBtn  : 
'*              : vMode : 1:食材登録依頼 2:見積依頼
'*  戻り値      : 依頼取消実行ﾒｯｾｰｼﾞ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 17.11.21 No.17_022 食材ステータスの確認機能（s-698） by 力久
'************************************************************************
%>
function afIraiTorikeshiMessage(vBtn, vMode) {
    var xMsg
    switch (vBtn) {
        case <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_EXECUTE)%>:
            xMsg = "依頼取消を実行します。\nよろしいですか？"
            break;
        case <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_SHONIN)%>:
            xMsg = "依頼取消を承認し、\n食材の登録を行いません。\nよろしいですか？"
            break;
        case <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_REJECT)%>:
            xMsg = "依頼取消を却下し、\n仕入先画面に\n再処理対象として表示します。\nよろしいですか？"
            break;
        case <%cwStr(P_CON_IRAI_TORIKESHI_BUTTON_IRAITORIKESHI)%>:
            if (vMode == <%cwStr(P_CON_SHORI_MODE_SYOKUZAI_TOUROKU)%>){
                xMsg = "選択行の食材登録依頼を取り消します。\nよろしいですか？"
            }else{
                xMsg = "選択行の見積依頼を取り消します。\nよろしいですか？"
            }
            break;
    }

    return xMsg;
}

// -->
</script>
<%
End Sub
%>
