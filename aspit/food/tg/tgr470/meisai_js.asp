<!-- meisai_js.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateJavascriptHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai()
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************

    '--------------------------------------------------
    ' 明細画面JS関数
    '--------------------------------------------------
    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトボックスを利用
        Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnConst_DebugMode)
        Call csIncludeKigyoSearchHeader_Param(False, apblnConst_DebugMode)
    End If
    '店舗セレクトボックスを利用
    Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnConst_DebugMode)
    '店舗検索レイヤーを利用
    Call csIncludeTenpoSearchHeader_Param(False, apblnConst_DebugMode)
    '仕入先セレクトボックスを利用
    Call csIncludeShiiresakiSelectHeader_Param("idShiiresakiSelector", apblnConst_DebugMode)
    '仕入先検索レイヤーを利用
    Call csIncludeShiiresakiSearchHeader_Param(False, apblnConst_DebugMode)
    '大分類セレクトボックスを利用
    Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("idDaiBunruiSelector", apblnConst_DebugMode)
    Call csIncludeDaiBunruiSearchHeader_Param(False, apblnConst_DebugMode)
    '中分類セレクトボックスを利用
    Call csIncludeShokuzaiChuBunruiSelectHeader_Param("idChuBunruiSelector", apblnConst_DebugMode)
    Call csIncludeChuBunruiSearchHeader_Param(False, apblnConst_DebugMode)
%>
<script type="text/javascript">
<!--

<%'▼▼▼▼▼ 画面表示時に自動で実行する処理はここに記載して下さい ▼▼▼▼▼%>

var apTanaCal;

$(function(){
    <%'カレンダー初期化処理'%>
    apTanaCal = cfGetTgCalenderObj(G_CON_TG_TANAOROSHI_COUNT);
    apTanaCal.strCalenderId  = "idTanaoroshiCount";
    apTanaCal.intFcMode      = <% = apintFcMode %>;
    apTanaCal.intTenpoKbn    = <% = P_CON_TENPO_ALL %>;
    apTanaCal.strKitenDay    = "<% = apstrKitenDay %>";
    apTanaCal.strKigyoId     = "<% = cfIIf((apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER), "idKigyoSelector", "") %>";
    apTanaCal.strTenpoId     = "<% = cfIIf(apintTenpoKbn = 1, "idTenpoSelector", "") %>";
    apTanaCal.strNameFrom    = "前回棚卸日";
    apTanaCal.strIdFromY     = "idFromYear";
    apTanaCal.strIdFromM     = "idFromMonth";
    apTanaCal.strIdFromD     = "idFromDay";
    apTanaCal.intMinYearFrom = <% = cfIIf(apstrComType = CON_ASPIT, 1900, P_CON_MIN_YEAR) %>;
    apTanaCal.intMaxYearFrom = <% = cfIIf(apstrComType = CON_ASPIT, 2999, P_CON_MAX_YEAR) %>;
    apTanaCal.callbackFrom   = afGetYoubi_F;
    apTanaCal.strNameTo      = "今回棚卸日";
    apTanaCal.strIdToY       = "idToYear";
    apTanaCal.strIdToM       = "idToMonth";
    apTanaCal.strIdToD       = "idToDay";
    apTanaCal.intMinYearTo   = <% = cfIIf(apstrComType = CON_ASPIT, 1900, P_CON_MIN_YEAR) %>;
    apTanaCal.intMaxYearTo   = <% = cfIIf(apstrComType = CON_ASPIT, 2999, P_CON_MAX_YEAR) %>;
    apTanaCal.callbackTo     = afGetYoubi_T;
    
    //---------------------------------------------------
    // 画像ボタン押下イベントに処理をバインド
    //---------------------------------------------------
    $(document).on("click", "img.img_button", function() {
    
        // 全画像ボタンをdisabled化
        $(".img_button").prop("disabled", "true");
        
        // name属性からどの画像ボタンが押下されたかを判断
        var xName = $(this).attr("name");
        switch (xName) {
            
            case "imgCmdSearch": // 『検索実行』（コマンド）
                // 一番上にScrollTopさせる
                $(window).scrollTop(0);
                
                // クッキー値保存
                asjSetCookie();
                
                
                // 入力検索条件をチェック
                if (asCheckInput() == false) {break;};
                
                
                // 検索実行
                asMeisaiSearch(1, 1, 1, 0);
                
                break;
            case "imgPreview": // 『プレビュー』（コマンド）
                // 一番上にScrollTopさせる
                $(window).scrollTop(0);
                
                // クッキー値保存
                asjSetCookie();
                
                
                // 入力検索条件をチェック
                if (asCheckInput() == false) {break;};
                
                
                // 検索実行
                asMeisaiSearch(2, 1, 0, 0);
                
                break;
            case "idCalenderFrom1": <%' 『対象期間(From)』（カレンダー） '%>
                apTanaCal.showFrom();
                break;
            case "idCalenderTo1":   <%' 『対象期間(To)』（カレンダー） '%>
                apTanaCal.showTo();
                break;
            case "imgReset":        <%' 『入力リセット』（ボタン） '%>
                if (confirm(MSG_COMF016)) {
                    asInitialize(true);
                }
                break;
        }
        
        // 全画像ボタンのDisabled解除
        $(".img_button").prop("disabled", false);
        
    });
    
    <%'企業変更時の処理 %>
    <%If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
        $("#idKigyoSelector").change(asOnChangeKigyo);
    <%End If %>
    
    <%' 対象期間のラジオボタン変更時処理 '%>
    $("input[name=rdoKikan]").click(asChangeDate);
    
    <%' 食材コードのラジオボタン変更時処理 '%>
    $("input[name=rdoShokuzai]").click(asChangeSyokuzaiCodeShiteiMethod);
    
    <%'棚卸未入力食材の絞り込み条件変更時処理' %>
    $("#blnShowOnlyNotInput").click(asOnChangeNotInputCheckbox);
    $("#blnShowOnlyInputted").click(asOnChangeNotInputCheckbox);
    
    <%' 大分類計を出力の押下時処理 '%>
    $("#blnOutputDaiBunrui").click(asOnClickOutputDaiBunrui);
    
    <%'カレンダーの設定 '%>
    $("#idFromYear, #idFromMonth, #idFromDay").change(afGetYoubi_F);
    $("#idToYear, #idToMonth, #idToDay").change(afGetYoubi_T);
    
    <%'表示初期化処理 '%>
    asInitialize(false);
})

<%'▲▲▲▲▲ 画面表示時に自動で実行する処理はここに記載して下さい ▲▲▲▲▲%>


<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("input[name=rdoKikan]").val([csLoadCookie("tgr470Kikan", "<%=P_CON_KIKAN_GATSUDO%>")]);
    $("#blnShowOnlyNotInput").prop("checked", (csLoadCookie("blnShowOnlyNotInput", "0") == "1"))
    $("#blnShowOnlyInputted").prop("checked", (csLoadCookie("blnShowOnlyInputted", "0") == "1"))
    $("#blnShowOnlyNumMinus").prop("checked", (csLoadCookie("blnShowOnlyNumMinus", "0") == "1"))
    $("#blnShowOnlyDiffTanka").prop("checked", (csLoadCookie("blnShowOnlyDiffTanka", "0") == "1"))
    $("input[name=rdoNotInputDisplay]").val([csLoadCookie("intNotInputDisplay", "<%=P_CON_DISPLAY_NOT_INPUTTED%>")]);
    $("#chkHaiki").prop("checked", (csLoadCookie("tgr470Haiki", "0") == "1"))
    $("#blnOutputBumon").prop("checked", (csLoadCookie("blnOutputBumon", "0") == "1"))
    $("#blnOutputDaiBunrui").prop("checked", (csLoadCookie("blnOutputDaiBunrui", "0") == "1"))
    $("#blnOutputChuBunrui").prop("checked", (csLoadCookie("blnOutputChuBunrui", "0") == "1"))
    $("#blnOutputMeisai").prop("checked", (csLoadCookie("blnOutputMeisai", "1") == "1"))
    $("input[name=rdoOrder]").val([csLoadCookie("tgr470Order", "<%=P_CON_ORDER_SHOKUZAI_CODE%>")]);
    $("input[name=rdoDirection]").val([csLoadCookie("tgr470Direction", "<%=P_CON_DIRECTION_ASC%>")]);
    
    <%'表示制御 '%>
    asChangeDate();
    afGetYoubi_F();
    afGetYoubi_T();
    asChangeSyokuzaiCodeShiteiMethod();
    asOnChangeNotInputCheckbox();
    asOnClickOutputDaiBunrui();
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgPreview]").show();
        $("img[name=imgPdfBase]").show();
        
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
        
    }
}
<%'
'************************************************************************
'*  JS関数名    : asControlKensakuItem
'*  機能概要    : 企業毎のマスタ設定により検索項目の活性非活性を制御
'*  引数        : 無し
'*  備考        : ｼﾞｰ、ｻﾞｰログイン時のみ使用
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asControlKensakuItem() {
    <%'部門計を出力' %>
    <% If apblnBumonFlg Then %>
        if($("#hidBumonSumDisableFlg").val()==1){
            $("#blnOutputBumon").prop("checked",false).prop("disabled",true);
        }else{
            $("#blnOutputBumon").prop("disabled",false);
        }
    <%End If %>
    
    <%'中分類計を出力' %>
    <% If apblnChubunruiFlg Then %>
        if($("#hidChubunruiSumDisableFlg").val()==1){
            $("#blnOutputChuBunrui").prop("checked",false).prop("disabled",true);
        }else{
            if($("#blnOutputDaiBunrui").prop("checked")){
                $("#blnOutputChuBunrui").prop("disabled",false);
            }
        }
    <%End If %>
    
    <%'入出庫数量から廃棄数量を差し引く' %>
    <% If apblnHaikiLossMngFlg Then %>
        if($("#hidHaikiLossDisableFlg").val()==1){
            $("#chkHaiki").prop("checked",false).prop("disabled",true);
        }else{
            $("#chkHaiki").prop("disabled",false);
        }
    <%End If %>
    
    <%'棚卸理論値を使用' %>
    <% If apblnTheoreticalValueFlg Then %>
        if($("#hidTheoreticalValueDisableFlg").val()==0 && $("input[name=rdoKikan]:checked").val() == "<%=P_CON_KIKAN_GATSUDO %>"){
            <%'「今回未入力食材を含まない」checkbox' %>
            if(!$("#blnShowOnlyNotInput").prop("checked")){
                $("#blnShowOnlyInputted").prop("disabled",false);
            }
            <%'「棚卸未入力表示」radio' %>
            $("#rdoNotInputDisplay_<%=P_CON_DISPLAY_THEORETICAL_VALUE%>").prop("disabled",false);
            $("#rdoNotInputDisplay_<%=P_CON_DISPLAY_NOT_INPUTTED%>").prop("disabled",false);
            
        }else{
            if($("#hidTheoreticalValueDisableFlg").val()==1){
                <%'「今回未入力食材を含まない」checkbox' %>
                $("#blnShowOnlyInputted").prop("checked",false).prop("disabled",true);
            }
            <%'「棚卸未入力表示」radio' %>
            $("#rdoNotInputDisplay_<%=P_CON_DISPLAY_THEORETICAL_VALUE%>").prop("checked",false).prop("disabled",true);
            $("#rdoNotInputDisplay_<%=P_CON_DISPLAY_NOT_INPUTTED%>").prop("checked",true).prop("disabled",true);
            
        }
        asOnChangeNotInputCheckbox();
    <%End If %>
}
<%'
'************************************************************************
'*  JS関数名    : asjSetCookie
'*  機能概要    : 検索条件のCookie保存
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asjSetCookie() {
    <%'対象期間'%>
    csSaveCookie("tgr470Kikan", $("input[name=rdoKikan]:checked").val());
    <%'今回棚卸未入力の食材のみ表示'%>
    csSaveCookie("blnShowOnlyNotInput", ($("#blnShowOnlyNotInput").prop("checked") ? 1 : 0));
    <%'今回棚卸未入力の食材を含まない'%>
    csSaveCookie("blnShowOnlyInputted", ($("#blnShowOnlyInputted").prop("checked") ? 1 : 0));
    <%'使用量がﾏｲﾅｽの食材のみ表示'%>
    csSaveCookie("blnShowOnlyNumMinus", ($("#blnShowOnlyNumMinus").prop("checked") ? 1 : 0));
    <%'前回単価と今回単価の差が??%より大きい食材のみ表示'%>
    csSaveCookie("blnShowOnlyDiffTanka", ($("#blnShowOnlyDiffTanka").prop("checked") ? 1 : 0));
    <%'未入力食材表示'%>
    csSaveCookie("intNotInputDisplay", $("input[name=rdoNotInputDisplay]:checked").val());
    <%'出力条件'%>
    csSaveCookie("tgr470Haiki", ($("#chkHaiki").prop("checked") ? 1 : 0));
    <%'部門計を出力'%>
    csSaveCookie("blnOutputBumon", ($("#blnOutputBumon").prop("checked") ? 1 : 0));
    <%'大分類計を出力'%>
    csSaveCookie("blnOutputDaiBunrui", ($("#blnOutputDaiBunrui").prop("checked") ? 1 : 0));
    <%'中分類計を出力'%>
    csSaveCookie("blnOutputChuBunrui", ($("#blnOutputChuBunrui").prop("checked") ? 1 : 0));
    <%'食材明細を出力'%>
    csSaveCookie("blnOutputMeisai", ($("#blnOutputMeisai").prop("checked") ? 1 : 0));
    <%'表示順'%>
    csSaveCookie("tgr470Order", $("input[name=rdoOrder]:checked").val());
    <%'表示順(昇順or降順)'%>
    csSaveCookie("tgr470Direction", $("input[name=rdoDirection]:checked").val());
    
    // 検索条件Cookie保存用hidden項目への値セット
    // 選択店舗CDを隠し項目にｾｯﾄ
    // 本部ﾛｸﾞｲﾝ時は、ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽより選択された店舗ﾘｽﾄ
    <%If (apintTenpoKbn = 1) Then%>
        frmKensaku.hidSelTenpo.value = asjGetMultipleValue(frmKensaku.selTenpo);   // 選択店舗
    <%Else%>
        // 店舗ﾛｸﾞｲﾝ時は、ﾛｸﾞｲﾝ店舗ｺｰﾄﾞ
        frmKensaku.hidSelTenpo.value = frmKensaku.selTenpo.value;
    <%End If%>
    
    // PDF出力設定(Cookie値より取得)
    frmKensaku.hidPage.value = csLoadCookie("hidPage");
    frmKensaku.hidDate.value = csLoadCookie("hidDate");
    frmKensaku.hidTime.value = csLoadCookie("hidTime");
}
<%
'************************************************************************
'*  JS関数名    : asOnChangeKigyo
'*  機能概要    : 企業セレクト変更時のajax処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asOnChangeKigyo() {
    
    <%'ajaxWait画像を表示' %>
    afAjaxWaitShow()
    
    var xDataMap = {
                     strLogName     : "<%= apstrLogName%>"
                    ,intGetsudoFlg  : "<%=apintGetudoFlg %>"
                    ,intKessanDay   : "<%=apintKessanDay %>"
                    ,hidSelKigyo    : frmKensaku.selKigyoList.value
                   };
    
    // Ajax実行
    $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
    asDebugShowMap(xDataMap);
    $("#divKigyoChange").load
        (  "../tgr470/KigyoChange_ajax.asp"
          , xDataMap
          , function(text, status) {asOnChangeKigyo_CallBack(text, status);}
        );
}
function asOnChangeKigyo_CallBack(text, status) {
    // セッション切れチェック
    if (!csSessionCheck_Ajax(text)) {return;}
    
    // 処理結果確認
    if (status === "success") {
        try {
            var xResult = $.parseJSON(text);
            if (xResult.strMessage === "") {
                <%'取得した値をhiddenにセット'%>
                $("#hidZaikoShimeYM").val(xResult.strShimeYM);
                $("#hidZaikoShimeYM_third").val(xResult.strShimeYM_Third);
                $("#hidZaikoShimeYM_third_F").val(xResult.strShimeYM_Third_F);
                $("#hidZaikoShimeYM_Next").val(xResult.strShimeYM_Next);
                $("#hidZaikoShimeYM_CheckMsg").val(xResult.strShimeYM_CheckMsg);
                $("#hidBumonSumDisableFlg").val(xResult.intBumonFlg);
                $("#hidChubunruiSumDisableFlg").val(xResult.intChubunruiFlg);
                $("#hidHaikiLossDisableFlg").val(xResult.intHaikiLossFlg);
                $("#hidTheoreticalValueDisableFlg").val(xResult.intTheoreticalValueFlg);
                
                <%'検索項目の活性制御'%>
                asControlKensakuItem();
            } else {
                <%' エラーメッセージ表示 '%>
                afShowMessage(xResult.strMessage);
                asSetKensakuDisplay(0);
            }
        } catch (e) {
            afShowMessage("<%= MSG_ERR001%>");
            asSetKensakuDisplay(0);
            if (window.console) {
                window.console.log(e);
            }
        }
    } else {
        <%' ajaxエラー '%>
        afShowMessage("<%= MSG_ERR001%>");
        asSetKensakuDisplay(0);
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容をメッセージ部に表示 '%>
        $("#divReport").html(text);
        $("#divReport").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        if (window.console) {
            window.console.log(text);
        }
    }
    <%' ajaxWait画面非表示化 '%>
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : jBtnMode     : 1:検索実行(明細表示) 2:PDFプレビュー
'*              : jWkCreateFlg : 0:Wkを作成しない 1:Wkを作成する
'*              : jAddTenpo    : 0:検索条件に店舗CDを含めない 1:検索条件に店舗CDを含める
'*              : jBumonMode   : 0:部門セレクト変更なし 1:部門セレクト変更時
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>

function asMeisaiSearch(jBtnMode, jWkCreateFlg, jAddTenpo, jBumonMode) {
var xMeisaiTenpo = '0';     // 検索条件(店舗)
var xTenpoCd = '';          // 検索対象店舗CD

var xWkCreateDate = '';     // ワーク作成日付
var xDivTargetId = '';
var xhidrdoNotInputDisplay = <%=P_CON_DISPLAY_NOT_INPUTTED %>
var xblnOutputBumon = 0;
var xblnOutputDaiBunrui = 0;
var xblnOutputChuBunrui = 0;
var xblnOutputMeisai = 0;
var xhidrdoOrder = 0;
var xhidrdoDirection = <%=P_CON_DIRECTION_ASC %>;

var xBumonCd = '';          // 検索対象部門CD
var xShokuzaiF = '';        // 食材CD
    
    // 本部ログイン時のみ項目を表示
    xMeisaiTenpo = frmKensaku.hidSelTenpo.value;

    // Wk未作成時、ﾊﾟﾗﾒｰﾀの設定
    if(jWkCreateFlg == 0){
        xTenpoCd = frmMeisai.hidselMeisaiTenpo.value;
        xWkCreateDate = frmMeisai.hidWkCreateDate.value;
        xhidrdoNotInputDisplay = $("#hidrdoNotInputDisplay").val();
        xblnOutputBumon      = $("#hidOutputBumon").val();
        xblnOutputDaiBunrui  = $("#hidOutputDaiBunrui").val();
        xblnOutputChuBunrui  = $("#hidOutputChuBunrui").val();
        xblnOutputMeisai     = $("#hidOutputMeisai").val();
        xhidrdoOrder         = $("#hidRdoOrder").val();
        xhidrdoDirection     = $("#hidRdoDirection").val();
    } else {
        xhidrdoNotInputDisplay = $("input[name=rdoNotInputDisplay]:checked").val()
        xblnOutputBumon      = ($("#blnOutputBumon").prop("checked") ? 1 : 0);
        xblnOutputDaiBunrui  = ($("#blnOutputDaiBunrui").prop("checked") ? 1 : 0);
        xblnOutputChuBunrui  = ($("#blnOutputChuBunrui").prop("checked") ? 1 : 0);
        xblnOutputMeisai     = ($("#blnOutputMeisai").prop("checked") ? 1 : 0);
        xhidrdoOrder         = $("input[name=rdoOrder]:checked").val();
        xhidrdoDirection     = $("input[name=rdoDirection]:checked").val();
    }
    
    
    //明細画面をｸﾘｱ
    // PDF出力 かつ Wk未作成時は明細をクリアしない
    if(jBtnMode != 2 || jWkCreateFlg != 0){
        //$("#divMeisai").html("");
        // 明細Divを非表示化
        if(jBumonMode == 0){
            $("#divMeisai").hide();
        }
    }
    
    $("#divMeisaiForPDF").html("");
    
    // ajaxWait画像を表示
    afAjaxWaitShow()
    
    xDivTargetId = "#divMeisai";
    
    //部門セレクト時
    if(jBumonMode == 1){
        if (jBtnMode == 1) {
            $("#divMeisaiFrame").html("");
        }
        xDivTargetId = "#divMeisaiFrame";
        xBumonCd = frmMeisai.hidselMeisaiBumon.value;
    }
    
    if(jBtnMode == 2 && jWkCreateFlg == 0){
        xDivTargetId = "#divMeisaiForPDF";
    }
    
    
    //食材コード:複数選択時
    if($("input[name=rdoShokuzai]:checked").val() == 1){
        xShokuzaiF =  $("#txtSyokuzaiCode").val()
        xShokuzaiF = xShokuzaiF.replace(/\r\n/g, ",");
        xShokuzaiF = xShokuzaiF.replace(/\r/g, ",");
        xShokuzaiF = xShokuzaiF.replace(/\n/g, ",");
        xShokuzaiF = xShokuzaiF.replace(",,", ",");
    }else{
        //複数選択以外
        xShokuzaiF = frmKensaku.txtSyokuzaiCode_From.value;
    }
    <%'パラメータ取得 '%>
    var xRdoKikan = $("input[name=rdoKikan]:checked").val()
    var xDataMap = 
        { strLogName            : "<%= apstrLogName%>"
        , hidrdoKikan           : xRdoKikan
        , hidselYearF           : (xRdoKikan == <%=P_CON_KIKAN_DATE_RANGE%>) ? $("#idFromYear" ).val() : $("#idFromYear_Gatsudo" ).val()
        , hidselMonthF          : (xRdoKikan == <%=P_CON_KIKAN_DATE_RANGE%>) ? $("#idFromMonth" ).val() : $("#idFromMonth_Gatsudo" ).val()
        , hidselDayF            : (xRdoKikan == <%=P_CON_KIKAN_DATE_RANGE%>) ? $("#idFromDay" ).val() : ""
        , hidselYearT           : (xRdoKikan == <%=P_CON_KIKAN_DATE_RANGE%>) ? $("#idToYear" ).val() : ""
        , hidselMonthT          : (xRdoKikan == <%=P_CON_KIKAN_DATE_RANGE%>) ? $("#idToMonth" ).val() : ""
        , hidselDayT            : (xRdoKikan == <%=P_CON_KIKAN_DATE_RANGE%>) ? $("#idToDay" ).val() : ""
        , hidSelTenpo           : xMeisaiTenpo
        , hidSelKigyo           : frmKensaku.selKigyoList.value
        , hidSelSiire           : frmKensaku.selShiiresaki.value
        , hidSelDaibunrui       : frmKensaku.selDaiBunruiList.value
        , hidSelChubunrui       : frmKensaku.selChuBunruiList.value
        , hidrdoShokuzai        : $("input[name=rdoShokuzai]:checked").val()
        , hidShokuzaiCdF        : xShokuzaiF
        , hidShokuzaiCdT        : frmKensaku.txtSyokuzaiCode_To.value
        , hidShokuzaiNm         : afAjaxSearch_EscapeSJIS($("#txtSyokuzaiNm").val())
        , blnShowOnlyNotInput   : ($("#blnShowOnlyNotInput").prop("checked") ? 1 : 0)
        , blnShowOnlyInputted   : ($("#blnShowOnlyInputted").prop("checked") ? 1 : 0)
        , blnShowOnlyNumMinus   : ($("#blnShowOnlyNumMinus").prop("checked") ? 1 : 0)
        , blnShowOnlyDiffTanka  : ($("#blnShowOnlyDiffTanka").prop("checked") ? 1 : 0)
        , hidrdoNotInputDisplay : xhidrdoNotInputDisplay
        , intDiffRate           : $("#intDiffRate").val()
        , hidchkHaiki           : ($("#chkHaiki").prop("checked") ? 1 : 0)
        , blnOutputBumon        : xblnOutputBumon
        , blnOutputDaiBunrui    : xblnOutputDaiBunrui
        , blnOutputChuBunrui    : xblnOutputChuBunrui
        , blnOutputMeisai       : xblnOutputMeisai
        , hidrdoOrder           : xhidrdoOrder
        , hidrdoDirection       : xhidrdoDirection
        , hidDispMode           : jBtnMode
        , hidwkCreateFlg        : jWkCreateFlg
        , hidAddJyokenTenpo     : jAddTenpo
        , hidBumonMode          : jBumonMode
        , hidwkCreateDate       : xWkCreateDate
        , hidsearchTenpoCd      : xTenpoCd
        , hidsearchBumonCd      : xBumonCd
        , intFcMode             : $("#idSelect_Common_Mode").val()
        , hidTenpoKbn           : frmKensaku.hidTenpoKbn.value
        , hidKitenDay           : frmKensaku.hidKitenDay.value
       };

    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に明細を表示する '%>
    var xCallback = function (vExeKickDateTime) {
        <%'パラメータ取得 '%>
        xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
        asDebugShowMap(xDataMap, "asMeisaiSearch");
        <%' Ajax実行 '%>
        $.ajaxSetup({timeout:<%= P_CON_AJAX_TIMEOUT%>, type:"POST"});
        $(xDivTargetId).load
            (  "../tgr470/meisai_ajax_search.asp"
              , xDataMap
              , function(text, status) {asMeisaiSearch_CallBack(text, status);}
            );
    };

    if (jWkCreateFlg == 1) {
        <%' 在庫単価計算共通バッチ実行 '%>
        asKickZaikoTankaBatch(xDataMap, null, xCallback);
    } else {
        <%' 在庫単価計算共通バッチは実行不要 '%>
        xCallback(null);
    }
}

function asMeisaiSearch_CallBack(text, status) {
    // セッション切れチェック
    if (!csSessionCheck_Ajax(text)) {return;}
    
    // 処理結果確認
    if (status == "success") {
        switch (text) {
            case 'err': // エラー
                afShowMessage("<%= MSG_ERR001%>");
                break;
            case 'data_none': // 検索データ無し
                afShowMessage("<%= MSG_INF007%>");
                break;
            default: // 正常終了
                // 明細Divを表示化
                $("#divMeisai").show();
                break;
        }
    } else {
        <%' ajaxエラー '%>
        afShowMessage("<%= MSG_ERR001%>");
        <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
        <%End If%>
        <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
        if (window.console) {
            window.console.log(text);
        }
    }
    
    // 検索条件入力部非表示化
    asSetKensakuDisplay(0);
    
    // ajaxWait画面非表示化
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : asKickZaikoTankaBatch
'*  機能概要    : 在庫単価計算共通バッチ実行(ajax)
'*  引数        : vDataMap         : 送信データ
'*  引数        : vExeKickDateTime : バッチ実行日時（null指定時、バッチを実行する）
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
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : "../tgr470/ajax_kick_zaikoTankaBatch.asp"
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
                    <%'エラーメッセージ表示'%>
                    afShowMessage(xResult.strResultMessage);
                    // 検索条件入力部非表示化
                    asSetKensakuDisplay(0);
                    // ajaxWait画面非表示化
                    afAjaxWaitHide();
                    break;
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>
            afShowMessage("<%= MSG_ERR001%>");
            <%If apblnConst_DebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(text);
            $("#divMeisai").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            if (window.console) {
                window.console.log(text);
            }
        }
    });
}


<%
'************************************************************************
'*  JS関数名    : asCheckInput
'*  機能概要    : 検索条件入力部の入力チェック
'*  引数        : 無し
'*  備考        : true:チェックOK、false:チェックNG
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asCheckInput() {
var xZaikoMsg = '';

    <%'店舗名：必須チェック'%>
    if (frmKensaku.selTenpo.value==''){
        alert(cfReplaceMessage(MSG_ERR001, '店舗名'));
        return false;
    }
    
    xZaikoMsg = $("#hidZaikoShimeYM_Next").val() + "度の在庫締が行われていないため、\n"
    xZaikoMsg = xZaikoMsg + $("#hidZaikoShimeYM_CheckMsg").val() + "度までしか選択できません";
    
    
    switch ($("input[name=rdoKikan]:checked").val()) {
    case "<%=P_CON_KIKAN_GATSUDO%>":
        <%'月度：妥当性チェック'%>
        var $xFromY = $("#idFromYear_Gatsudo");
        var $xFromM = $("#idFromMonth_Gatsudo");
        
        <% If apstrComType = CON_ASPIT Then %>
            if (!cfValidateIsBlank_jQueryObj($xFromY, "対象期間")){ return false; }
                cfConvertToHankaku_jQueryObj($xFromY);
            if (!cfValidateIsNumeric2_jQueryObj($xFromY, 4, 0)){ return false; }
            //範囲チェック(1900～2999年まで)
            if (!cfValidateYearRange_jQueryObj($xFromY)) {
                return false;
            }
        <% End If %>
        
        //締め年月チェック
        //数値として比較
        if (eval($xFromY.val() + $xFromM.val()) >= eval($("#hidZaikoShimeYM_third").val())){
            alert(xZaikoMsg);
            $xFromY.focus();
            return false;
        }
        
        break;
    case "<%=P_CON_KIKAN_DATE_RANGE%>":
        <%'前回棚卸日＆今回棚卸日：日付妥当性チェック・大小比較チェック'%>
        var $xFromY = $("#idFromYear");
        var $xFromM = $("#idFromMonth");
        var $xFromD = $("#idFromDay");
        var $xToY = $("#idToYear");
        var $xToM = $("#idToMonth");
        var $xToD = $("#idToDay");
        var xFromDate;
        var xToDate;
        <% If apstrComType = CON_ASPIT Then %>
            if (!cfValidateIsBlank_jQueryObj($xFromY, "前回棚卸日")){ return false; }
                cfConvertToHankaku_jQueryObj($xFromY);
            if (!cfValidateIsNumeric2_jQueryObj($xFromY, 4, 0)){ return false; }
        <% End If %>
        if (!cfValidateIsDate_jQueryObj($xFromY, $xFromM, $xFromD)) {
            return false;
        }
        <% If apstrComType = CON_ASPIT Then %>
            if (!cfValidateIsBlank_jQueryObj($xToY, "今回棚卸日")){ return false; }
                cfConvertToHankaku_jQueryObj($xToY);
            if (!cfValidateIsNumeric2_jQueryObj($xToY, 4, 0)){ return false; }
        <% End If %>
        if (!cfValidateIsDate_jQueryObj($xToY, $xToM, $xToD)) {
            return false;
        }
        //大小比較チェック（同一日も不可とする）
        if (!cfValidateDateCompare_jQueryObj($xFromY,$xFromM,$xFromD,$xToY,$xToM,$xToD)) {
            return false;
        }
        xFromDate = $xFromY.val() + $xFromM.val() + $xFromD.val();
        xToDate = $xToY.val() + $xToM.val() + $xToD.val();
        if (xFromDate == xToDate){
            alert("日付の範囲指定が誤っています");
            csFocus($xFromY);
            return false;
        }

        
        //締め年月チェック
        if (eval($xFromY.val() + $xFromM.val() + $xFromD.val()) >= eval($("#hidZaikoShimeYM_third_F").val())){
            alert(xZaikoMsg);
            $xFromY.focus();
            return false;
        }

        if (eval($xToY.val() + $xToM.val() + $xToD.val()) >= eval($("#hidZaikoShimeYM_third_F").val())){
            alert(xZaikoMsg);
            $xToY.focus();
            return false;
        }
        
        break;
    }
    
    <%'食材コード：食材コードチェック＆大小チェック'%>
    if ($("input[name=rdoShokuzai]:checked").val() == "1") {
        //複数指定
        // 改行ごとに配列化して各要素に対してチェックを行う
        var xShokuzaiF =  $("#txtSyokuzaiCode").val()
        xShokuzaiF = xShokuzaiF.replace(/\r\n/g, ",");
        xShokuzaiF = xShokuzaiF.replace(/\r/g, ",");
        xShokuzaiF = xShokuzaiF.replace(/\n/g, ",");
        xShokuzaiF = xShokuzaiF.replace(",,", ",");
        var xTempArray = xShokuzaiF.split(",");
        
        for (var i in xTempArray) {
            if (xTempArray[i] != "") {
                $("#hidSyokuzaiCodeTmp").val( $.trim(xTempArray[i]) );
                
                //桁数チェック
                if (!cfValidateLength_ById("hidSyokuzaiCodeTmp",13)) {
                    $("#txtSyokuzaiCode").focus();
                    return false;
                }
                
                //英数値チェック(かつ必須チェック)
                if (!cfValidateIsSyokuzaiCd_ById('hidSyokuzaiCodeTmp','食材コード',true)){
                    $("#txtSyokuzaiCode").focus();
                    return false;
                }
            } else {
                xTempArray.splice(i, 1);
            }
        }
        if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
            alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
            $("#txtSyokuzaiCode").focus();
            return false;
        }
    } else {
        //英数値チェック
        if (!cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_From','食材コードFrom',true)){return false;}
        if ($("input[name=rdoShokuzai]:checked").val() == "3") {
        //範囲指定
            //英数値チェック
            if (!cfValidateIsSyokuzaiCd_ById('txtSyokuzaiCode_To','食材コードTo',true)){return false;}
            // 大小比較チェック
            if ($("#txtSyokuzaiCode_From").val() !="" && $("#txtSyokuzaiCode_To").val() !=""){
                if ($("#txtSyokuzaiCode_From").val() > $("#txtSyokuzaiCode_To").val()){
                    alert("コードの範囲指定が誤っています");
                    csFocus($("#txtSyokuzaiCode_From"));
                    return false;
                }
            }
        }
    }
    
    <%'食材名称：禁則チェック・全角文字数チェック(50) '%>
    var $xObj = $("#txtSyokuzaiNm");
    cfValidateSQL_jQueryObj($xObj);
    if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
        return false;
    }
    
    <%'絞込検索(前回単価と今回単価の…)：数値チェック・正数チェック'%>
    $xObj = $("#intDiffRate");
    if ($("#blnShowOnlyDiffTanka").prop("checked")) {
        if (!cfValidateIsNumeric2_jQueryObj($xObj, 3, 0)) {
            return false;
        }
        if (!cfValidateMinus_jQueryObj($xObj)) {
            return false;
        }
    }
    <%'出力明細：選択チェック'%>
    if (!$("#blnOutputBumon").prop("checked")
     && !$("#blnOutputDaiBunrui").prop("checked")
     && !$("#blnOutputChuBunrui").prop("checked")
     && !$("#blnOutputMeisai").prop("checked")) {
        alert("出力明細を1つ以上選択してください");
        csFocus($("#blnOutputMeisai"))
        return false;
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeKensakuDisplay
'*  機能概要    : 検索条件入力部の表示切替
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asChangeKensakuDisplay(){
    if (document.getElementById('divKensaku').style.display == 'none'){
        //表示させる
        asSetKensakuDisplay(1);
    }else{
        //非表示にする
        asSetKensakuDisplay(0);
    }
}

<%
'************************************************************************
'*  JS関数名    : asSetKensakuDisplay
'*  機能概要    : 検索条件入力部の表示設定
'*  引数        : 0:非表示化、0以外:表示化
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asSetKensakuDisplay(vFlg){
    if (vFlg == 0){
        document.getElementById("divKensaku").style.display = "none";
        //画像はOPENの画像に
        document.imgSearchLayer.src = "<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TG%>"
        document.imgSearchLayer.alt = "出力条件を表示します"
    }else{
        $("#idMainWrapper").css("display","");
        $("#idTenpoSelector").css("display","");
        $("#idKigyoSelector").css("display","");
        $("#divKensaku").toggle()
        document.getElementById("divKensaku").style.display = "block";
        //画像はCLOSEの画像に
        document.imgSearchLayer.src = "<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG%>"
        document.imgSearchLayer.alt = "出力条件を非表示にします"
    }
}
<%
'************************************************************************
'*  JS関数名    : asChangeDate
'*  機能概要    : 対象期間のラジオボタン変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asChangeDate() {
    
    var xDate
    
    switch ($("input[name=rdoKikan]:checked").val()) {
    case "<%=P_CON_KIKAN_GATSUDO%>":
        //0:月度
        $("#idTargetKikanArea_From_Gatsudo").show();
        $("#idTargetKikanArea_From_Day").hide();
        $("#idTargetKikanArea_To_Gatsudo").show();
        $("#idTargetKikanArea_To_Day").hide();
        
        <%' 対象期間の日付を初期値に戻す %>
        xDate = frmKensaku.hidselGetudo.value;
        $("#idFromYear_Gatsudo").val(xDate.substring(0, 4));
        $("#idFromMonth_Gatsudo").val(xDate.substring(5, 7));
        
        <%' 曜日取得 %>
        afGetYoubi_F();
        
        <%'未入力食材表示の活性化' %>
        <% If apblnTheoreticalValueFlg Then %>
            if($("#hidTheoreticalValueDisableFlg").val()==0){
                $("#rdoNotInputDisplay_<%=P_CON_DISPLAY_THEORETICAL_VALUE%>").prop("disabled",false);
                $("#rdoNotInputDisplay_<%=P_CON_DISPLAY_NOT_INPUTTED%>").prop("disabled",false);
            }
        <%End If %>
        
        break;
        
    case "<%=P_CON_KIKAN_DATE_RANGE%>":
        //1:日付範囲
        $("#idTargetKikanArea_From_Day").show();
        $("#idTargetKikanArea_From_Gatsudo").hide();
        $("#idTargetKikanArea_To_Day").show();
        $("#idTargetKikanArea_To_Gatsudo").hide();
            
        <%' 対象期間の日付を初期値に戻す %>
        xDate = frmKensaku.hidselGetudoDateF.value;
        $("#idFromYear").val(xDate.substring(0, 4));
        $("#idFromMonth").val(xDate.substring(5, 7));
        $("#idFromDay").val(xDate.substring(8, 10));
        
        xDate = frmKensaku.hidselGetudoDateT.value;
        $("#idToYear").val(xDate.substring(0, 4));
        $("#idToMonth").val(xDate.substring(5, 7));
        $("#idToDay").val(xDate.substring(8, 10));
        
        <%' 曜日取得 %>
        afGetYoubi_F()
        afGetYoubi_T();
        
        <%'未入力食材表示を『未入力として表示』で固定' %>
        <% If apblnTheoreticalValueFlg Then %>
            $("#rdoNotInputDisplay_<%=P_CON_DISPLAY_THEORETICAL_VALUE%>").prop("checked",false).prop("disabled",true);
            $("#rdoNotInputDisplay_<%=P_CON_DISPLAY_NOT_INPUTTED%>").prop("checked",true).prop("disabled",true);
        <%End If %>
        
        break;
    }
}

<%
'************************************************************************
'*  JS関数名    : asChangeSyokuzaiCodeShiteiMethod
'*  機能概要    : 食材コード・指定方法の変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asChangeSyokuzaiCodeShiteiMethod() {
    var xMenuCodeShiteiMethod = $("input[name=rdoShokuzai]:checked").val();
    
    switch (xMenuCodeShiteiMethod) {
    
    //【値指定】【前方一致】
    case "0":
    case "2":
        $("#txtSyokuzaiCode_To").prop("disabled", true).addClass("txtDisabled");
        $("#txtSyokuzaiCode_To").val('');
        $("#txtSyokuzaiCode_From").show();
        $("#txtSyokuzaiCode").hide();
        
        break;
        
    //【範囲指定】
    case "3": 
        $("#txtSyokuzaiCode_To").prop("disabled", false).removeClass("txtDisabled");
        $("#txtSyokuzaiCode_To").val('');
        $("#txtSyokuzaiCode_From").show();
        $("#txtSyokuzaiCode").hide();
        break;
        
    //【複数指定】
    case "1": 
        $("#txtSyokuzaiCode_To").prop("disabled", true).addClass("txtDisabled");
        $("#txtSyokuzaiCode_To").val('');
        $("#txtSyokuzaiCode_From").hide();
        $("#txtSyokuzaiCode").show();
        
        break;
    }
}
<%
'************************************************************************
'*  JS関数名    : asOnChangeNotInputCheckbox
'*  機能概要    : 棚卸未入力食材に関する絞込条件のチェックボックスの活性/非活性制御
'*  引数        : 無し
'*  備考        : ｼﾞｰ、ｻﾞｰログイン時は選択企業が理論値を使用しなければ非活性のまま
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asOnChangeNotInputCheckbox() {
    <%if apblnTheoreticalValueFlg Then %>
        <%'『今回棚卸未入力の食材のみ表示』にチェック有⇒『今回未入力の食材を含まない』を非活性化' %>
        if ($("#blnShowOnlyNotInput").prop("checked")) {
            $("#blnShowOnlyInputted").prop("checked", false);
            $("#blnShowOnlyInputted").prop("disabled", true);
        }else{
            <%If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
                if($("#hidTheoreticalValueDisableFlg").val()==0){
                    $("#blnShowOnlyInputted").prop("disabled", false);
                }
            <%Else %>
                $("#blnShowOnlyInputted").prop("disabled", false);
            <%End If %>
        }
        <%'『今回未入力の食材を含まない』にチェック有⇒『今回棚卸未入力の食材のみ表示』を非活性化' %>
        if ($("#blnShowOnlyInputted").prop("checked")) {
            $("#blnShowOnlyNotInput").prop("checked", false);
            $("#blnShowOnlyNotInput").prop("disabled", true);
        }else{
            $("#blnShowOnlyNotInput").prop("disabled", false);
        }
    <%End If %>
}

<%
'************************************************************************
'*  JS関数名    : asOnClickOutputDaiBunrui
'*  機能概要    : 大分類計を出力の押下時処理
'*  引数        : 無し
'*  備考        : ｼﾞｰ、ｻﾞｰログイン時は選択企業に中分類が無ければ非活性のまま
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asOnClickOutputDaiBunrui() {
    <% If apblnChubunruiFlg Then %>
        if ($("#blnOutputDaiBunrui").prop("checked")) {
        <%'『大分類計を出力』にチェック有⇒『中分類計を出力』を活性化(中分類がある企業の場合のみ)' %>
            <%If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then %>
                if($("#hidChubunruiSumDisableFlg").val()==0){
                    $("#blnOutputChuBunrui").prop("disabled", false);
                }
            <%Else %>
                $("#blnOutputChuBunrui").prop("disabled", false);
            <%End If %>
        } else {
        <%'『大分類計を出力』にチェック無し⇒『中分類計を出力』を非活性化' %>
            $("#blnOutputChuBunrui").prop("disabled", true);
            $("#blnOutputChuBunrui").prop("checked", false);
        }
    <% End If %>
}

<%
'************************************************************************
'*  JS関数名    : afGetYoubi_F
'*  機能概要    : 曜日名表示(対象期間From)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function afGetYoubi_F() {
    cfSetWeekdayName_ById("idFromYear","idFromMonth","idFromDay","idFromYoubi");
}
<%
'************************************************************************
'*  JS関数名    : afGetYoubi_T
'*  機能概要    : 曜日名表示(対象期間To)
'*  引数        : なし
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function afGetYoubi_T() {
    cfSetWeekdayName_ById("idToYear","idToMonth","idToDay","idToYoubi");
}


<%
'************************************************************************
'*  JS関数名    : asjGetMultipleValue
'*  機能概要    : ﾏﾙﾁｾﾚｸﾄﾎﾞｯｸｽからの選択値取得
'*  引数        : vObject : セレクトボックスオブジェクト
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asjGetMultipleValue(vObject){
    var jLength = vObject.length;
    var jValueTxt = '';
    
    if (jLength > 0){
        if (vObject[0].selected == true){
        //選択無しが一つでもあれば、0を返す
            return '0';
        }
        
        for (var jIdx=0; jIdx < jLength; jIdx++){
            if (vObject[jIdx].selected == true){
            //選択されている
                if (jValueTxt == ''){
                    jValueTxt = jValueTxt + vObject[jIdx].value;
                } else {
                    jValueTxt = jValueTxt + ',' + vObject[jIdx].value;
                }
            }
        }
    }else{
        jValueTxt = vObject.value;
    }
    return jValueTxt;
    
}

<%
'************************************************************************
'*  JS関数名    : asjOutPDFOnClick
'*  機能概要    : PDF(選択店舗)出力ボタン押下
'*  引数        : jBumonMode   : 0:部門セレクト変更なし 1:部門セレクト変更時
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asjOutPDFOnClick(jBumonMode){
    var jSelIdx;
    var jValue;

    // 現在選択値の値を隠し項目にセット(本部ログイン時)
    if(<%=cint(Request("tenpoKbn"))%> == 1){
    
        jSelIdx = frmMeisai.hidSelPos.value; 
        jValue = frmMeisai.selTenpoMeisai[jSelIdx].value;
    } else {
        // 店舗ログイン時は隠し項目のValue値より
        jValue = frmMeisai.selTenpoMeisai.value;
    }
    
    frmMeisai.hidselMeisaiTenpo.value = jValue;

    //出力単位：部門の場合
    if (jBumonMode == 1) {
        
        frmMeisai.hidselMeisaiBumon.value = frmMeisai.selBumonMeisai.value;
    }

    
    // Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含む)
    asMeisaiSearch(2, 0, 1, jBumonMode);

}

<%
'************************************************************************
'*  JS関数名    : asjOutPDFAllOnClick
'*  機能概要    : PDF(全店舗)出力ボタン押下
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asjOutPDFAllOnClick(){
    
    // Ajax起動処理呼び出し(PDF出力、Wk作成無、店舗CDを条件に含まない)
    asMeisaiSearch(2, 0, 0, 0);
}

<%
'************************************************************************
'*  JS関数名    : asjSelMeisaiTenpoChange
'*  機能概要    : 店舗ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
'*  引数        : jValue : 
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asjSelMeisaiTenpoChange(jValue){


    // 選択店舗をhidden項目に格納し、検索条件とする
    frmMeisai.hidselMeisaiTenpo.value = jValue;

    
    // Ajax起動処理呼び出し(検索実行・明細からの呼出)
    asMeisaiSearch(1, 0, 1, 0);
}

<%
'************************************************************************
'*  JS関数名    : asjSelMeisaiBumonChange
'*  機能概要    : 部門ｾﾚｸﾄﾎﾞｯｸｽ変更(ﾍﾟｰｼﾞ内遷移)
'*  引数        : jValue : 
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asjSelMeisaiBumonChange(jValue){


    // 選択店舗をhidden項目に格納し、検索条件とする
    frmMeisai.hidselMeisaiTenpo.value = frmMeisai.selTenpoMeisai.value;
    frmMeisai.hidselMeisaiBumon.value = jValue;

    
    // Ajax起動処理呼び出し(検索実行・明細からの呼出)
    asMeisaiSearch(1, 0, 1, 1);
}

<%
'************************************************************************
'*  JS関数名    : asjBtnMovePage
'*  機能概要    : 次へ/前へ押下(ﾍﾟｰｼﾞ内遷移)
'*  引数        : jHoukou : 0:前へ 1:次へ
'*  備考        : 
'*  更新履歴    : Rev 15.2.6 新在庫棚卸管理システム対応 新規作成 by 森川
'************************************************************************
%>
function asjBtnMovePage(jHoukou){
    var jSelIdx;
    var jValue;
    
    jSelIdx = frmMeisai.hidSelPos.value; 
    if(jHoukou == 0) {
        jSelIdx = parseInt(jSelIdx) - 1;
    } else {
        jSelIdx = parseInt(jSelIdx) + 1;
    }
    
    // 現在選択値の次(前)の値を隠し項目にセット
    jValue = frmMeisai.selTenpoMeisai[jSelIdx].value;
    frmMeisai.hidselMeisaiTenpo.value = jValue;
    
    
    // Ajax起動処理呼び出し(検索実行・明細からの呼出)
    asMeisaiSearch(1, 0, 1, 0);
    
}

// -->
</script>
<%
End Sub
%>
