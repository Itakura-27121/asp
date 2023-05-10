<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
	'営業所セレクト・検索レイヤを使用
	Call csIncludeEigyoshoSelectHeader_Shiiresaki("idEigyoshoSelector", agblnDebugMode)
	Call csIncludeEigyoshoSearchHeader_Shiiresaki(True, agblnDebugMode)
    '企業セレクト・検索レイヤを使用
    Call csIncludeKigyoSelectHeader_Shiiresaki("lngKigyo", agblnDebugMode)
    Call csIncludeKigyoSearchHeader_Shiiresaki(True, agblnDebugMode)
    '配送ルートグループセレクト
	Call csIncludeHaisouRouteGroupSelectHeader_Shiiresaki("lngHaisouRouteGroupCode",agblnDebugMode)
    '配送ルートセレクト
	Call csIncludeHaisouRouteSelectHeader_Shiiresaki("lngHaisouRouteCode",agblnDebugMode)
    '仕分グループセレクト
	Call csIncludeShiwakeGroupSelectHeader_Shiiresaki("lngShiwakeGroupCode",agblnDebugMode)
    '配送パターンセレクト
	Call csIncludeShiiresakiHaisouPatternSelectHeader_Shiiresaki("lngHaisouPatternCode",agblnDebugMode)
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
var apNouhinYoteiDateFrom;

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
    apKensakuParameter.addCookieDef("lngDispJoken");
    apKensakuParameter.addCookieDef("lngOutputKubun");
    apKensakuParameter.addCookieDef("lngDispTanni");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apNouhinYoteiDateFrom = cfCreateDateObj("dateNouhinYoteiDateFrom", "<% cwStr(aplbltextNohinYoteiDate) %>(From)");
    apNouhinYoteiDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apNouhinYoteiDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    <%' カレンダ決定後の処理について個別処理化（asChangeNouhinYoteiDate()関数へ） '%>
    apNouhinYoteiDateFrom.setWeekNameFunc = apNouhinYoteiDateFrom.setWeekName;
    apNouhinYoteiDateFrom.setWeekName = asChangeNouhinYoteiDate;
    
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
        case "imgCmdPreview":     <%'『プレビュー』  （コマンド） '%>
        case "imgCmdDownload":    <%'『ダウンロード』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);
            
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }

            <%'クッキー値保存 '%>
            apKensakuParameter.saveCookie();
            
            <%'検索実行-->実行レイヤ表示'%>
            asSearchExecute(this);
            break;
       case "imgCmdHistorySearch":    <%'『履歴検索』（コマンド） '%>
            <%'一番上にスクロールさせる '%>
            $(window).scrollTop(0);

            <%'レイヤ表示 '%>
            asOpenPopupSearchExecuteHistoryLayer(<% cwStr(P_CON_MODE_HISTORY_OPEN_TRIGGER_CMD_HISTORY) %>);
            
            break;
        case "imgBtnSearchDetail":    <%' 『検索オプション開閉ボタン』（ボタン） '%>
            asChangeKensakuDetailDisplay();
            break;
        case "imgNouhinYoteiDateFrom_Calender":  <%' 『納品予定日(From)』（カレンダー） '%>
            apNouhinYoteiDateFrom.showCalendar();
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
    $(document).on("change", "#dateNouhinYoteiDateFrom_Y, #dateNouhinYoteiDateFrom_M, #dateNouhinYoteiDateFrom_D", asChangeNouhinYoteiDate);

    <%'[検索画面]各ラジオボタン変更時イベントをバインド'%>
    <%'  -- 表示条件([出力区分]の表示制御 '%>
    $(document).on("click", "input[name=lngDispJoken]", asDispControl_OutputKubun);
    <%'  -- 差分出力([表示条件]と[出力区分]の表示制御) '%>
    $(document).on("click", "input[name=lngSabunOutput]", function(){
        asDispControl_DispJoken();
        asDispControl_OutputKubun();
    });
    <%'  -- 業者食材コード・指定方法 '%>
    $(document).on("click", "#idGyoshaShokuzaiCodeShiteiMethod input[name=lngGyoshaShokuzaiCodeShiteiMethod]", asChangeGyoshaShokuzaiCodeShiteiMethod);
    <%'  -- 改ページ可否ラジオボタン変更時 '%>
    $(document).on("click", "input[name=intKaiPageHaisouPattern]", asOnChangeKaiPageHaisouPattern);

    <%'[検索実行履歴レイヤ]各ラジオボタン変更時イベントをバインド'%>
    <%'  -- 参照期間 '%>
    $(document).on("click", "input[name=lngReferenceDateKubun]", asChangeRdoReferenceDateKubun);
    <%'  -- 関連履歴 '%>
    $(document).on("click", "input[name=rdoKanrenHistorySelect]", asChangeRdoKanrenHistorySelect);
    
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
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }

    <%'クッキー値の適用 '%>
    $("input[name=lngDispJoken]").val([csLoadCookie("lngDispJoken", "<% cwStr(aplngDispJoken) %>")]);
    $("input[name=lngOutputKubun]").val([csLoadCookie("lngOutputKubun", "<% cwStr(aplngOutputKubun) %>")]);
    $("input[name=lngDispTanni]").val([csLoadCookie("lngDispTanni", "<% cwStr(aplngDispTanni) %>")]);

    <%' 初期表示(リセット)時は差分検索モードでは無いので、差分履歴IDを0で初期化する '%>
    $("#hidSabunRirekiId").val("0");

    <%' 値セット後の各種表示制御 '%>
    asInitialize_DispControl();
    
    <%' 検索条件オプションを閉じる・開くの表示制御 '%>
    asToggleTableKensakuDetail(false);

    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgCmdHistorySearch]").show();
        $("img[name=imgCmdDownload]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();

        <%' 履歴レイヤを初期表示 '%>
        asOpenPopupSearchExecuteHistoryLayer(<% cwStr(P_CON_MODE_HISTORY_OPEN_TRIGGER_INITIALIZE) %>);
    }
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize_DispControl
'*  機能概要    : 表示初期化処理(表示制御部分のみを抜粋)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asInitialize_DispControl() {

    <%' 差分検索_履歴日時表示部分の表示制御 '%>
    if( $("#hidSabunRirekiId").val() != "0" ){
        <%'☆差分検索モード'%>
        <%' ｜--○(差分元の実行日時メッセージを表示し、[差分出力]ラジオボタンの行を表示する)'%>
        $("#divSabunSearchMessage").show();
        $("#trSabunOutput").show();
        <%' ｜--○(納品予定日と営業所セレクトと企業セレクトの非活性処理) '%>
        asDisabledControl_EigyoshoSelect(true);
        asDisabledControl_KigyoSelect(true);
        asDisabledControl_NohinYoteiDate(true);
    }else{
        <%'☆全件検索モード'%>
        <%' ｜--○(差分元の実行日時メッセージと[差分出力]ラジオボタンの行を非表示)'%>
        $("#divSabunSearchMessage").hide();
        $("#trSabunOutput").hide();
        <%' ｜--○(納品予定日と営業所セレクトと企業セレクトの活性処理)'%>
        asDisabledControl_EigyoshoSelect(false);
        asDisabledControl_KigyoSelect(false);
        asDisabledControl_NohinYoteiDate(false);
    }

    <%' 納品予定日From(曜日設定) '%>
    apNouhinYoteiDateFrom.setWeekName();
    <%' 納品予定日Fromより当日含む7日後を算出し納品予定日Toへセット '%>
    asChangeNouhinYoteiDate();
    
    <%'表示条件の表示制御'%>
    asDispControl_DispJoken();
    <%'出力条件の表示制御'%>
    asDispControl_OutputKubun();
    <%'業者食材コード - 指定条件の表示制御 '%>
    asChangeGyoshaShokuzaiCodeShiteiMethod();
    <%'配送ﾊﾟﾀｰﾝｾﾚｸﾄの表示(活性/非活性)制御'%>
    asOnChangeKaiPageHaisouPattern();

}

<%'
'************************************************************************
'*  JS関数名    : asDisabledControl_EigyoshoSelect
'*  機能概要    : 営業所セレクトの活性非活性制御
'*  引数        : vDisabled : 非活性の場合true , 活性の場合false
'*  備考        : ｾﾚｸﾄの活性非活性制御と同時に営業所検索レイヤ表示ボタンの活性非活性制御も行う
'*  更新履歴    : Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
%>
function asDisabledControl_EigyoshoSelect(vDisabled){
    if( ! vDisabled ){
        $("#idEigyoshoSelector").prop("disabled",false);
        $("#tdEigyoshoSearchArea").addClass("EigyoshoSearchAreaOpener_Shiiresaki")
    }else{
        $("#idEigyoshoSelector").prop("disabled",true);
        $("#tdEigyoshoSearchArea").removeClass("EigyoshoSearchAreaOpener_Shiiresaki")
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDisabledControl_KigyoSelect
'*  機能概要    : 企業セレクトの活性非活性制御
'*  引数        : vDisabled : 非活性の場合true , 活性の場合false
'*  備考        : ｾﾚｸﾄの活性非活性制御と同時に企業検索レイヤ表示ボタンの活性非活性制御も行う
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asDisabledControl_KigyoSelect(vDisabled){
    if( ! vDisabled ){
        $("#lngKigyo").prop("disabled",false);
        $("#tdKigyoSearchArea").addClass("KigyoSearchAreaOpenerSecond_Shiiresaki")
    }else{
        $("#lngKigyo").prop("disabled",true);
        $("#tdKigyoSearchArea").removeClass("KigyoSearchAreaOpenerSecond_Shiiresaki")
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDisabledControl_NohinYoteiDate
'*  機能概要    : 納品予定日の活性非活性制御
'*  引数        : vDisabled : 非活性の場合true , 活性の場合false
'*  備考        : 納品予定日横のカレンダも合わせた活性非活性制御を行う
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asDisabledControl_NohinYoteiDate(vDisabled){
    if( ! vDisabled ){
        $("select[name=dateNouhinYoteiDateFrom]").prop("disabled",false);
        $("#imgNouhinYoteiDateFrom_Calender").show();
        $("#imgNouhinYoteiDateFrom_Calender_dis").hide();
    }else{
        $("select[name=dateNouhinYoteiDateFrom]").prop("disabled",true);
        $("#imgNouhinYoteiDateFrom_Calender").hide();
        $("#imgNouhinYoteiDateFrom_Calender_dis").show();
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_DispJoken
'*  機能概要    : 表示条件の表示制御
'*  引数        : 無し
'*  備考        : 差分出力が"差分のある食材のみを出力"の場合は、表示条件を表示させない
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asDispControl_DispJoken() {
    var xSabunOutput = $("input[name=lngSabunOutput]:checked").val();
    switch (xSabunOutput) {
    case "<% cwStr(P_CON_SABUN_OUTPUT_ALL) %>":
        <%' 全件を出力し差分を合計欄に出力 '%>
        $("#trDispJoken").show();
        break;
    default:
        <%' 差分のある食材のみを出力 '%>
        $("#trDispJoken").hide();
        break;
    }
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_OutputKubun
'*  機能概要    : 出力区分の表示制御
'*  引数        : 無し
'*  備考        : 出力区分の表示制御には[差分出力]と[表示条件]の選択値が絡んでくる
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asDispControl_OutputKubun() {
    var xDispJoken = $("input[name=lngDispJoken]:checked").val();
    var xSabunOutput = $("input[name=lngSabunOutput]:checked").val();

    <%' 差分出力が[全件を出力し差分を合計欄に出力]でかつ表示条件が[店舗別]の場合は出力区分を非表示 '%>
    if( xSabunOutput == "<% cwStr(P_CON_SABUN_OUTPUT_ALL) %>" && xDispJoken == "<% cwStr(P_CON_DISP_JOKEN_TENPO) %>"){
        $("#trOutputKubun").hide();
    }else{
        $("#trOutputKubun").show();
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeNouhinYoteiDate
'*  機能概要    : 納品予定日From変更時処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        : 納品日FromからToを算出しラベルへセットする
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asChangeNouhinYoteiDate(){
    <%' 納品予定日Fromの曜日ラベルをセットする '%>
    apNouhinYoteiDateFrom.setWeekNameFunc();

    var xMoment = moment(cfGetDateByKey("dateNouhinYoteiDateFrom"), "YYYY/MM/DD");
    <%' 納品日Fromの日付が妥当かどうか '%>
    if (xMoment.isValid()) {
        <%' 現在設定されている納品予定日Fromより、当日含めて7日後を算出しToのHidden値とラベルへセットする '%>
        xMoment.add("days", 6);
        $("#dateNouhinYoteiDateTo_Y").val(xMoment.format("YYYY"));
        $("#dateNouhinYoteiDateTo_M").val(xMoment.format("MM"));
        $("#dateNouhinYoteiDateTo_D").val(xMoment.format("DD"));
        $("#spanNouhinYoteiDateTo_YMD").text("　～　7日間 [ " + xMoment.format("YYYY年MM月DD日 (ddd) ") + "]");
    } else {
        <%' 納品日Fromの日付が妥当ではないため、Toは空でセットする '%>
        $("#dateNouhinYoteiDateTo_Y").val("");
        $("#dateNouhinYoteiDateTo_M").val("");
        $("#dateNouhinYoteiDateTo_D").val("");
        $("#spanNouhinYoteiDateTo_YMD").text("");
    }
}

<%'
'************************************************************************
'*  JS関数名    : asOnChangeKaiPageHaisouPattern
'*  機能概要    : 配送ﾊﾟﾀｰﾝ毎の改ページ可否ラジオボタン変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asOnChangeKaiPageHaisouPattern(){
    if ($("input[name=intKaiPageHaisouPattern]:checked").val() == "<% cwStr(P_CON_KAI_PAGE_HAISOU_PATTERN_ON) %>"){
        <%'改ページする場合→配送ﾊﾟﾀｰﾝセレクト活性化' %>
        $("#lngHaisouPatternCode").prop("disabled", false);
    }else{
        <%'改ページしない場合→配送ﾊﾟﾀｰﾝセレクトに「選択無し」をセット後、非活性化' %>
        $("#lngHaisouPatternCode").val("<% cwStr(P_CON_HAISOU_SELECT_NO_SELECT_CODE) %>");
        $("#lngHaisouPatternCode").prop("disabled", true);
    }
}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function afValidateInput(){
    
    <%'納品予定日：日付妥当性チェック '%>
    var $xFromY = $("#dateNouhinYoteiDateFrom_Y");
    var $xFromM = $("#dateNouhinYoteiDateFrom_M");
    var $xFromD = $("#dateNouhinYoteiDateFrom_D");
    if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
        return false;
    }

    <%' 検索オプションが開かれている場合のみ、検索オプション内のチェックを行う '%>
    if( $("#tblSearchOption").css("display") != "none" ){

        <%'業者食材コード：コードチェック・半角文字数チェック(13)・大小比較チェック '%>
        var $xObj;
        var $xObj2;
        var xMethod = $("input[name=lngGyoshaShokuzaiCodeShiteiMethod]:checked").val();
        switch(xMethod) {
        case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
        case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
            $xObj = $("#strGyoshaShokuzaiCodeFrom");
            $xObj2 = $("#strGyoshaShokuzaiCodeTo");
            cfValidateSQL_jQueryObj($xObj);
            if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj,"業者食材コード",true)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj, 13)) {
                return false;
            }
            if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
                cfValidateSQL_jQueryObj($xObj2);
                if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"業者食材コード",true)) {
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
            $xObj = $("#strGyoshaShokuzaiCode");
            $xObj2 = $("#strGyoshaShokuzaiCodeTemp");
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
                    if (!cfValidateIsSyokuzaiCd_jQueryObj($xObj2,"業者食材コード",true)) {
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
        <%'業者食材名称：禁則チェック・全角文字数チェック(50) '%>
        $xObj = $("#strGyoshaShokuzaiName");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            return false;
        }
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asChangeKensakuDetailDisplay
'*  機能概要    : 検索条件入力(オプション)部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asChangeKensakuDetailDisplay() {
    asToggleTableKensakuDetail($("#tblSearchOption").css("display") !== "table");
}
<%'
'************************************************************************
'*  JS関数名    : asToggleTableKensakuDetail
'*  機能概要    : 検索条件入力(オプション)部の表示設定
'*  引数        : vFlg：true:表示する、false:非表示にする
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asToggleTableKensakuDetail(vFlg) {
    $("#tblSearchOption").toggle(vFlg);
    <%'画像を変更 '%>
    $("#imgBtnSearchDetail").attr("title",(vFlg ? "検索オプションを閉じる" : "検索オプションを開く"))
                           .attr("alt",  (vFlg ? "検索オプションを閉じる" : "検索オプションを開く"))
                           .attr("src",  (vFlg ? "<% cwStr(G_CON_IMG_BTN_SEARCHOPTION_CLOSE) %>" : "<% cwStr(G_CON_IMG_BTN_SEARCHOPTION_OPEN) %>"));
}

<%'
'************************************************************************
'*  JS関数名    : asChangeGyoshaShokuzaiCodeShiteiMethod
'*  機能概要    : 業者食材コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asChangeGyoshaShokuzaiCodeShiteiMethod() {
    var xGyoshaShokuzaiCodeShiteiMethod = $("#idGyoshaShokuzaiCodeShiteiMethod input[name=lngGyoshaShokuzaiCodeShiteiMethod]:checked").val();
    switch (xGyoshaShokuzaiCodeShiteiMethod) {
    case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
    case "<% cwStr(G_CON_SHITEI_METHOD_PREFIX_SEARCH) %>":
        //値指定 or 前方一致
        $("#strGyoshaShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strGyoshaShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strGyoshaShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
        $("#idGyoshaShokuzaiCodeTextArea").hide();
        $("#idGyoshaShokuzaiCodeText").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_MULTIPLE) %>":
        //複数指定
        $("#strGyoshaShokuzaiCodeFrom").prop("disabled", true).addClass("txtDisabled");
        $("#strGyoshaShokuzaiCodeTo").prop("disabled", true).addClass("txtDisabled");
        $("#strGyoshaShokuzaiCode").prop("disabled", false).removeClass("txtDisabled");
        $("#idGyoshaShokuzaiCodeText").hide();
        $("#idGyoshaShokuzaiCodeTextArea").show();
        break;
    case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
        //範囲指定
        $("#strGyoshaShokuzaiCodeFrom").prop("disabled", false).removeClass("txtDisabled");
        $("#strGyoshaShokuzaiCodeTo").prop("disabled", false).removeClass("txtDisabled");
        $("#strGyoshaShokuzaiCode").prop("disabled", true).addClass("txtDisabled");
        $("#idGyoshaShokuzaiCodeTextArea").hide();
        $("#idGyoshaShokuzaiCodeText").show();
        break;
    }
}


<%'
'************************************************************************
'*  JS関数名    : asSearchExecute
'*  機能概要    : プレビュー/ダウンロード実行処理(ajax)
'*  引数        : vObj : クリックされたオブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asSearchExecute(vObj) {

    <%' 差分出力：差分のみ出力  で  ダウンロードは出来ないためエラーとする '%>
    if( $(vObj).hasClass("clsDownload") && $("input[name=lngSabunOutput]:checked").val() == "<% cwStr(P_CON_SABUN_OUTPUT_SABUN_ONLY) %>" ){
        alert("差分のある食材のみをダウンロードすることはできません");
        return false;
    }

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%'パラメータ取得 '%>
    var xDataMap = afGetDataMap_SearchExecute(vObj);
   
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asSearchExecute"
        ,url        : "../tjr350/kensakuAjax_SearchExecute.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.strMessage == "") {
                <%' バッチ起動後の処理完了待ちの監視へ '%>
                asWatchingExecute(json.strShoriId);
            } else {
                <%' エラーメッセージを表示し、ajaxWait画面非表示化 '%>
                asShowMessage(json.strMessage);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : afGetDataMap_SearchExecute
'*  機能概要    : (検索画面)プレビュー/ダウンロード実行Ajaxへ渡すDataMapの生成・返却
'*  引数        : vObj : クリックされたオブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function afGetDataMap_SearchExecute(vObj){
    <%'基本パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();

    <%' 帳票出力設定をパラメータへ追加(Cookieより取得) %>
    xDataMap.hidFormatPage = csLoadCookie("hidPage", "<% cwStr(P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM) %>");
    xDataMap.hidFormatDate = csLoadCookie("hidDate", "<% cwStr(P_CON_FORMAT_DATE_NENGAPPI) %>");
    xDataMap.hidFormatTime = csLoadCookie("hidTime", "<% cwStr(P_CON_FORMAT_TIME_HH24MM) %>");

    <%' 検索条件画面の選択名称値をセット '%>
	xDataMap["strKigyoName"] = afAjaxSearch_EscapeSJIS($("#lngKigyo option:selected").text());
	xDataMap["strHaisouRouteGroupName"] = afAjaxSearch_EscapeSJIS($("#lngHaisouRouteGroupCode option:selected").text());
	xDataMap["strHaisouRouteName"] = afAjaxSearch_EscapeSJIS($("#lngHaisouRouteCode option:selected").text());
	xDataMap["strShiwakeGroupName"] = afAjaxSearch_EscapeSJIS($("#lngShiwakeGroupCode option:selected").text());
	xDataMap["strHaisouPatternCodeName"] = afAjaxSearch_EscapeSJIS($("#lngHaisouPatternCode option:selected").text());

    <%' 検索オプションが表示されているかどうかをフラグにしてセット(検索条件の絞り込みの判断に使用) '%>
    if( $("#tblSearchOption").css("display") != "none" ){
        xDataMap["lngDispSearchOptionFlg"] = "<% cwStr(P_CON_DISP_SEARCH_OPTION_ON) %>";
    }else{
        xDataMap["lngDispSearchOptionFlg"] = "<% cwStr(P_CON_DISP_SEARCH_OPTION_OFF) %>";
    }

    <%' 差分検索モード(差分履歴IDに0以外(ID)がセットされているか)かどうかで処理区分をセット '%>
    if( $("#hidSabunRirekiId").val() == "0" ){
        xDataMap["lngShoriKubun"] = "<% cwStr(P_CON_SHORI_KUBUN_ZENKEN) %>";
    }else{
        xDataMap["lngShoriKubun"] = "<% cwStr(P_CON_SHORI_KUBUN_SABUN) %>";
    }

    <%' ファイル区分(オブジェクトが所属するクラスより判断) '%>
    if( $(vObj).hasClass("clsPreview") ){
        xDataMap["lngOutputExtensionKubun"] = "<% cwStr(P_CON_OUTPUT_EXTENSION_KUBUN_PDF) %>";
    }else{
        xDataMap["lngOutputExtensionKubun"] = "<% cwStr(P_CON_OUTPUT_EXTENSION_KUBUN_CSV) %>";
    }
    
    return xDataMap;
}


<%'
'************************************************************************
'*  JS関数名    : asSearchExecuteFromLayer
'*  機能概要    : (検索履歴レイヤ)プレビュー/ダウンロード実行処理(ajax)
'*  引数        : vObj : クリックされたオブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asSearchExecuteFromLayer(vObj) {
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%'パラメータ取得 '%>
    var xDataMap = afGetDataMap_SearchExecuteFromLayer(vObj);

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asSearchExecuteFromLayer"
        ,url        : "../tjr350/kensakuAjax_SearchExecuteFromLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.strMessage == "") {
                <%' バッチ起動後の処理完了待ちの監視へ '%>
                asWatchingExecute(json.strShoriId);
            } else {
                <%' エラーメッセージを表示 '%>
                asShowMessage(json.strMessage);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : afGetDataMap_SearchExecuteFromLayer
'*  機能概要    : (検索履歴レイヤ)プレビュー/ダウンロード実行AjaxへのDataMapの生成・返却
'*  引数        : vObj : クリックされたオブジェクト
'*  備考        : .hasClassメソッド使用箇所については、オブジェクトが所属するクラスより判断し各種ﾌﾗｸﾞなどを設定する
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function afGetDataMap_SearchExecuteFromLayer(vObj){
    <%'基本パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();

    <%' 帳票出力設定をパラメータへ追加(Cookieより取得) %>
    xDataMap.hidFormatPage = csLoadCookie("hidPage", "<% cwStr(P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM) %>");
    xDataMap.hidFormatDate = csLoadCookie("hidDate", "<% cwStr(P_CON_FORMAT_DATE_NENGAPPI) %>");
    xDataMap.hidFormatTime = csLoadCookie("hidTime", "<% cwStr(P_CON_FORMAT_TIME_HH24MM) %>");

    <%' ファイル区分 '%>
    if( $(vObj).hasClass("clsPreview") ){
        xDataMap["lngOutputExtensionKubun"] = "<% cwStr(P_CON_OUTPUT_EXTENSION_KUBUN_PDF) %>";
    }else{
        xDataMap["lngOutputExtensionKubun"] = "<% cwStr(P_CON_OUTPUT_EXTENSION_KUBUN_CSV) %>";
    }

    <%' L_受注予定検索実行履歴の作成有無 '%>
    if( $(vObj).hasClass("clsHistoryCreate") ){
        xDataMap["lngHistoryCreateFlg"] = "<% cwStr(P_CON_CREATE_HISTORY_ON) %>";
    }else{
        xDataMap["lngHistoryCreateFlg"] = "<% cwStr(P_CON_CREATE_HISTORY_OFF) %>";
    }

    <%' 履歴ID取得(履歴確認/条件変更レイヤが表示されている場合は選択チェックのIDを、検索実行履歴レイヤの場合はindexからIDを特定 '%>
    if( $("#divSearchExecuteHistory_JokenChangeLayer").css("display") != "none" ){
        xDataMap["strRirekiId"] = $("input[name=rdoKanrenHistorySelect]:checked").val();
    }else{
        xDataMap["strRirekiId"] = vObj.id.substring(vObj.id.lastIndexOf("_") + 1);
    }

    <%' 翌週分をﾌﾟﾚﾋﾞｭｰ／翌週分をﾀﾞｳﾝﾛｰﾄﾞ をクリックされた場合に立つフラグを設定 '%>
    if( $(vObj).hasClass("clsNextWeek") ){
        xDataMap["lngNextWeekFlg"] = "<% cwStr(P_CON_CREATE_HISTORY_NEXT_WEEK_ON) %>";
    }else{
        xDataMap["lngNextWeekFlg"] = "<% cwStr(P_CON_CREATE_HISTORY_NEXT_WEEK_OFF) %>";
    }

    <%' PDF縦(差分のみ出力)を選んだ場合に立つフラグを設定 '%>
    if( $(vObj).hasClass("clsSabunOutputOnly") ){
        xDataMap["lngSabunOutput"] = "<% cwStr(P_CON_SABUN_OUTPUT_SABUN_ONLY) %>"
    }else{
        xDataMap["lngSabunOutput"] = "<% cwStr(P_CON_SABUN_OUTPUT_ALL) %>"
    }
    
    <%' 処理区分をセット '%>
    if( $(vObj).hasClass("clsShoriKubun_Zenken") ){
        xDataMap["lngShoriKubun"] = "<% cwStr(P_CON_SHORI_KUBUN_ZENKEN) %>";
    }else if( $(vObj).hasClass("clsShoriKubun_Sabun") ){
        xDataMap["lngShoriKubun"] = "<% cwStr(P_CON_SHORI_KUBUN_SABUN) %>";
    }else if( $(vObj).hasClass("clsShoriKubun_Snapshot") ){
        xDataMap["lngShoriKubun"] = "<% cwStr(P_CON_SHORI_KUBUN_SNAPSHOT) %>";
    }else{
        xDataMap["lngShoriKubun"] = "<% cwStr(P_CON_SHORI_KUBUN_RIREKI) %>";
    }
    
    return xDataMap;
}

<%'
'************************************************************************
'*  JS関数名    : asWatchingExecute
'*  機能概要    : バッチ起動後、対象処理IDにおける処理ｽﾃｰﾀｽの監視／完了後のﾌﾟﾚﾋﾞｭｰ/ﾀﾞｳﾝﾛｰﾄﾞ処理
'*  引数        : vstrShoriId : 対象処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asWatchingExecute(vstrShoriId) {
    var xstrShoriId = vstrShoriId ? vstrShoriId : "0";

    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName : $("#strLogName").val()
        ,strProgramId : "<% cwStr(SESSION("PROCID")) %>"
        ,strShoriId : xstrShoriId
    }
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asWatchingExecute"
        ,url        : "../tjr350/kensakuAjax_SearchExecute_Watching.asp"
        ,data       : xDataMap
        ,procid     : "<% Response.Write SESSION("PROCID") %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if(json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %> ){
                if (json.lngShoriStatus < 100) {
                    <%' ステータスが100未満の場合は、処理未完了のため、5秒後にリロード '%>
                    setTimeout(function(){asWatchingExecute(json.strShoriId)}, 5000);
                }else{
                    if(json.lngShoriStatus == <% cwStr(P_CON_SHORI_STATUS_SUCCESS) %>){
                        <%' 処理正常完了'%>
                        if( json.lngFileKubun == "<% cwStr(P_CON_OUTPUT_EXTENSION_KUBUN_PDF) %>" ){
                            <%' ﾌﾟﾚﾋﾞｭｰ実行 '%>
                            asPreview(json.strFileName);
                        }else{
                            <%' ﾀﾞｳﾝﾛｰﾄﾞ実行 '%>
                            asDownload(json.strShoriId);
                        }
                    }else{
                        <%' エラーメッセージを表示 '%>
                        asShowMessage(json.strMessage);
                    }
                    afAjaxWaitHide();
                }
            }else{
                <%'エラーメッセージを表示'%>
                $("#spanMessage_SearchExecute").html("<% Response.Write MSG_ERR001 %>");
                asShowLayerSecond("divSearchExecuteErrorLayer");
                afAjaxWaitHide();
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
});
}


<%'
'************************************************************************
'*  JS関数名    : asDownload
'*  機能概要    : CSVﾀﾞｳﾝﾛｰﾄﾞ処理
'*  引数        : vShoriId : 処理ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asDownload(vShoriId) {
    $("#hidDownloadExecuteHistoryLayer_ShoriId").val(vShoriId);
    frmDownload_DownloadExecuteHistoryLayer.submit();
}


<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : 帳票PDF出力処理
'*  引数        : vPdfName  : 帳票ファイル名
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asPreview(vPdfName) {
    <%' 帳票表示 '%>
    var xUrl = "";
    xUrl = xUrl + "../tjr350/pop_pdf.asp";
    xUrl = xUrl + "?hidPdfFileName=" + vPdfName;
    var xOption = ""
    xOption = xOption + "width=900,height=600,left=50,top=50";
    xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
    window.open(xUrl, "", xOption)
}


<%'
'************************************************************************
'*  JS関数名    : asOpenPopupSearchExecuteHistoryLayer
'*  機能概要    : 検索実行履歴レイヤ表示(ajax)
'*  引数        : vMode :  1:初期表示時
'*              :          2:ｺﾏﾝﾄﾞﾎﾞﾀﾝの[履歴検索]ｸﾘｯｸ時
'*              :          3:履歴確認/条件変更ﾚｲﾔから[戻る]ｸﾘｯｸ時
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              :Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
%>
function asOpenPopupSearchExecuteHistoryLayer(vMode) {

    <%'実行履歴レイヤDiv・履歴確認/条件変更を非表示'%>
    $("#divSearchExecuteHistoryLayer").hide();
    $("#divSearchExecuteHistory_JokenChangeLayer").hide();

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    
    <% If apEigyoshoResultFlg Then %>
        var EigyoshoCD = $("#idEigyoshoSelector").val();
    <% Else %>
        var EigyoshoCD = "<%= aplngLogonEigyoshoCd %>";
    <% End If%>

    <%'パラメータ取得 '%>
    var xDataMap = { "strLogName" : $("#strLogName").val()
                    ,"lngModeHistoryOpenTrigger" : vMode 
                    ,"EigyoshoCD" : EigyoshoCD }

    <%'「戻る」ボタンクリック時の遷移に関しては、[参照期間]ラジオボタンの引継値をセットする '%>
    if( vMode == <% cwStr(P_CON_MODE_HISTORY_OPEN_TRIGGER_SUB_RETURN) %> ){
        xDataMap["lngReferenceDateKubun"] = $("#hidReferenceDateKubun").val();
    }

    asDebugShowMap(xDataMap, "asOpenPopupSearchExecuteHistoryLayer")

    <%' 実行履歴レイヤ明細Divをクリア '%>
    $("#divMain_SearchExecuteHistory").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMain_SearchExecuteHistory"
        ,name       : "asOpenPopupSearchExecuteHistoryLayer"
        ,url        : "../tjr350/kensakuAjax_SearchExecuteHistoryLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asOpenPopupSearchExecuteHistoryLayer_success
        ,error      : asOpenPopupSearchExecuteHistoryLayer_error
        ,complete   : asOpenPopupSearchExecuteHistoryLayer_complete
    });
}
function asOpenPopupSearchExecuteHistoryLayer_success(responseText, textStatus, jqXHR) {
    <%'初期画面表示時でかつ、履歴件数が１件もない場合に関しては、実行履歴レイヤを表示しない '%>
    if( $("#hidHistoryListCnt").val() > "0" || $("#hidModeHistoryOpenTrigger").val() != "<% cwStr(P_CON_MODE_HISTORY_OPEN_TRIGGER_INITIALIZE) %>"){
        <%'参照期間ラジオボタンの表示制御 '%>
        asChangeRdoReferenceDateKubun();
        <%' 実行履歴レイヤ表示 '%>
        asShowLayer("divSearchExecuteHistoryLayer");
    }
}
function asOpenPopupSearchExecuteHistoryLayer_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
}
function asOpenPopupSearchExecuteHistoryLayer_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asChangeRdoReferenceDateKubun
'*  機能概要    : 検索実行履歴レイヤ表示の「参照期間」ラジオボタン変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asChangeRdoReferenceDateKubun(){
    if( $("input[name=lngReferenceDateKubun]:checked").val() == "<% cwStr(P_CON_REFERENCE_NO_DISP_AFTER_NOHIN_DATE) %>" ){
        <%' [納品予定日を過ぎた履歴を表示しない] '%>
        $(".clsPast").hide();
    }else{
        <%' [納品日を過ぎた履歴を表示する(1ヶ月まで) ] '%>
        $(".clsPast").show();
    }
    <%' ※詳細行については参照期間ラジオボタンが押されるたびに常に非表示状態へ '%>
    $(".clsPast_Detail").hide();
}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupSearchExecuteHistory_JokenChangeLayer
'*  機能概要    : 検索実行履歴(履歴確認/条件変更)レイヤ表示(ajax)
'*  引数        : vRirekiId : 対象履歴ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              :Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
%>
function asOpenPopupSearchExecuteHistory_JokenChangeLayer(vRirekiId) {

    <%'実行履歴レイヤDiv・履歴確認/条件変更レイヤを非表示'%>
    $("#divSearchExecuteHistoryLayer").hide();
    $("#divSearchExecuteHistory_JokenChangeLayer").hide();

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <% If apEigyoshoResultFlg Then %>
        var EigyoshoCD = $("#idEigyoshoSelector").val();
    <% Else %>
        var EigyoshoCD = "<%= aplngLogonEigyoshoCd %>";
    <% End If%>

    <%'パラメータ取得 '%>
    var xDataMap = { "strLogName"  : $("#strLogName").val() 
                    ,"strRirekiId" : vRirekiId 
                    ,"lngReferenceDateKubun" : $("input[name=lngReferenceDateKubun]:checked").val() 
                    ,"EigyoshoCD" : EigyoshoCD }

    asDebugShowMap(xDataMap, "asOpenPopupSearchExecuteHistory_JokenChangeLayer")

    <%' 履歴確認/条件変更レイヤ明細Divをクリア '%>
    $("#divMain_SearchExecuteHistory").html("");

    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#divMain_SearchExecuteHistory_JokenChange"
        ,name       : "asOpenPopupSearchExecuteHistory_JokenChangeLayer"
        ,url        : "../tjr350/kensakuAjax_SearchExecuteHistory_JokenChangeLayer.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : asOpenPopupSearchExecuteHistory_JokenChangeLayer_success
        ,error      : asOpenPopupSearchExecuteHistory_JokenChangeLayer_error
        ,complete   : asOpenPopupSearchExecuteHistory_JokenChangeLayer_complete
    });
}
function asOpenPopupSearchExecuteHistory_JokenChangeLayer_success(responseText, textStatus, jqXHR) {
    <%'出力履歴_実行日時のラベルを更新する'%>
    asChangeRdoKanrenHistorySelect();
    <%'履歴確認/条件変更レイヤを表示'%>
    asShowLayer("divSearchExecuteHistory_JokenChangeLayer");
}
function asOpenPopupSearchExecuteHistory_JokenChangeLayer_error(responseText, textStatus, jqXHR) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
}
function asOpenPopupSearchExecuteHistory_JokenChangeLayer_complete(responseText, textStatus, jqXHR) {
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asChangeRdoKanrenHistorySelect
'*  機能概要    : 「関連履歴」内のラジオボタン変更時処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asChangeRdoKanrenHistorySelect(){

    <%' 現在選択されている関連履歴ラジオボタンの値(=履歴ID)を取得 '%>
    var xCheckedVal = $("input[name=rdoKanrenHistorySelect]:checked").val();

    <%' 取得した履歴IDよりその履歴の作成日時を取り出し、各ラベルへセットする '%>
    var xExecuteDate = $("#hidKanrenHistory_ExecuteDate_" + xCheckedVal).val();
    $(".cls_OutputHistoryDate").text(xExecuteDate);

}

<%'
'************************************************************************
'*  JS関数名    : asDeleteFlgOn_History
'*  機能概要    : 「関連履歴」内の削除ボタンクリック時処理
'*  引数        : vRirekiId : 履歴ID
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asDeleteFlgOn_History(vRirekiId){

    if( !confirm("本当に削除してよろしいですか？") ){
        return;
    }

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {
         strLogName   : $("#strLogName").val()
        ,strProgramId : "<% cwStr(SESSION("PROCID")) %>"
        ,strRirekiId  : vRirekiId
    }

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asDeleteFlgOn_History"
        ,url        : "../tjr350/kensakuAjax_SearchExecuteHistory_DeleteFlgOn_History.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.strMessage == "") {
                <%' 削除フラグを立て、削除後の表示制御を行う '%>
                $("#hidIsDeleted_" + json.strRirekiId).val(1);
                asDispControl_KanrenHistoryDeleted(json.strRirekiId);
            } else {
                <%' エラーメッセージを表示 '%>
                asShowMessage(json.strMessage);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' Ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

<%'
'************************************************************************
'*  JS関数名    : asDispControl_KanrenHistoryDeleted
'*  機能概要    : 「関連履歴」内の削除関連の整備(セル色・削除ボタン/ラジオボタンの表示制御)
'*  引数        : vstrRirekiId : 対象履歴ID
'*  備考        : 無し
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asDispControl_KanrenHistoryDeleted(vstrRirekiId){
    var xIsChecked = false;
    
    <%' 対象履歴列を灰色(非活性色)にする・削除ボタンと選択ラジオボタンを非表示にする '%>
    $("#trKanrenHistory_" + vstrRirekiId).children(".cell_field").addClass("clsDeleted");
    $("#imgDelete_" + vstrRirekiId).hide();
    $("#rdoKanrenHistorySelect_" + vstrRirekiId).hide();

    <%'もし削除されたセルが選択されていた状態だった場合の制御 '%>
    if( $("#rdoKanrenHistorySelect_" + vstrRirekiId).prop("checked") ){
        if( $("input[name=rdoKanrenHistorySelect]:visible").length != 0 ){
            <%' 選択できるラジオボタンが１つでもあれば、先頭を選択しなおす '%>
            $("input[name=rdoKanrenHistorySelect]:visible").first().prop("checked",true);
            <%' ラジオボタン変更時の表示制御関数を流す '%>
            asChangeRdoKanrenHistorySelect();
        }else{
            <%' 選択できるラジオボタンがひとつも無くなった場合は検索実行履歴レイヤに戻る '%>
            asOpenPopupSearchExecuteHistoryLayer(<% cwStr(P_CON_MODE_HISTORY_OPEN_TRIGGER_SUB_RETURN) %>);
        }
    }
}

<%'
'************************************************************************
'*  JS関数名    : asReflectSearchJoken
'*  機能概要    : 履歴確認/条件変更レイヤ内の内の[検索条件に戻る]ボタンクリック時処理
'*  引数        : 無し
'*  備考        : 選択された履歴IDの情報を検索画面に反映する
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'************************************************************************
%>
function asReflectSearchJoken(){

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {
         strLogName   : $("#strLogName").val()
        ,strProgramId : "<% cwStr(SESSION("PROCID")) %>"
        ,strRirekiId  : $("input[name=rdoKanrenHistorySelect]:checked").val()
    }

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asReflectSearchJoken"
        ,url        : "../tjr350/kensakuAjax_SearchExecuteHistory_JokenChange.asp"
        ,data       : xDataMap
        ,procid     : PROCID
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            if (json.strMessage == "") {
                <%' 検索条件反映処理 '%>
                $("#hidSabunRirekiId").val(json.strRirekiId);
                $("#dateNouhinYoteiDateFrom_Y").val(json.dateNouhinYoteiDateFrom_Y);
                $("#dateNouhinYoteiDateFrom_M").val(json.dateNouhinYoteiDateFrom_M);
                $("#dateNouhinYoteiDateFrom_D").val(json.dateNouhinYoteiDateFrom_D);
                $("#lngKigyo").val(json.lngKigyoCode);
                $("input[name=lngDispJoken]").val([json.lngDispJoken]);
                $("input[name=lngOutputKubun]").val([json.lngOutputJoken]);
                $("input[name=lngDispTanni]").val([json.lngDispTanni]);
                $("input[name=lngSabunOutput]").val([json.lngSabunOutput]);
                $("input[name=lngSabunOutput]").val([json.lngSabunOutput]);
                if(json.lngGyoshaShokuzaiCodeMethod != "<% cwStr(P_CON_SHITEI_METHOD_NO_SHITEI) %>"){
                	$("input[name=lngGyoshaShokuzaiCodeShiteiMethod]").val([json.lngGyoshaShokuzaiCodeMethod]);
                }else{
                    <%' 指定無しだった場合は、初期値である「値指定」をセット '%>
                	$("input[name=lngGyoshaShokuzaiCodeShiteiMethod]").val([<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>]);
                }
                $("#strGyoshaShokuzaiCode").val(json.strGyoshaShokuzaiCode);
                $("#strGyoshaShokuzaiCodeFrom").val(json.strGyoshaShokuzaiCodeFrom);
                $("#strGyoshaShokuzaiCodeTo").val(json.strGyoshaShokuzaiCodeTo);
                $("#strGyoshaShokuzaiName").val(json.strGyoshaShokuzaiName);
                $("#lngHaisouRouteGroupCode").val(json.lngHaisouRouteGroup);
                $("#lngHaisouRouteCode").val(json.lngHaisouRoute);
                $("#lngShiwakeGroupCode").val(json.lngShiwakeGroup);
                $("#lngHaisouPatternCode").val(json.lngHaisouPatternCode);
                $("input[name=intKaiPageHaisouPattern]").val([json.lngKaiPageHaisouPattern]);
                
                $("#divSabunSearchMessage").text("実行日時[" + json.strCreateDate + "]からの差分検索");
                $("#divSabunSearchMessage").show();

                <%' 値セット後の表示制御 '%>
                asInitialize_DispControl();
                <%' 検索条件オプションを閉じる・開くの表示制御 '%>
                asToggleTableKensakuDetail( (json.lngSearchOptionDispFlg == 1) );

                <%' レイヤを閉じる '%>
                cfClosePopup();
            } else {
                <%' エラーメッセージを表示 '%>
                asShowMessage(json.strMessage);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
        }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
    });
}

// -->
</script>
<%
End Sub
%>
