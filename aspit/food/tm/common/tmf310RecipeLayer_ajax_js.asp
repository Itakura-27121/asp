<!-- tmf310RecipeLayer_ajax_js.asp -->
<!--#INCLUDE FILE="../../common/javascript.asp"-->   <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/tm/common/tmf310RecipeLayer_write_const.asp"-->
<!--#INCLUDE FILE="../../../food/tm/common/tmf310RecipeLayer_write_common_js.asp"-->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : tmf310RecipeLayer_ajax_js.asp
'*  機能概要    : メニューレシピ設定レイヤjavascript
'*  備考        : ★★tmf310より作成★★
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 廃棄率を金額に加味するための処理を追加・Enter連打対策機能の改善 by 吉村
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 24.4.19a  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
<%
Sub asTMF310LayerCreateJavascriptHtml_AjaxRecipeCommon()
'************************************************************************
'*  関数名      : Sub asTMF310LayerCreateJavascriptHtml_AjaxRecipeCommon() 
'*  機能概要    : ﾚｼﾋﾟ画面の共通Javascriptを出力する
'*  引数        : 無し
'*  備考        : 他のプログラムからも使用される(tgf410)
'*              :
'*              : Rev 17.1.11時点の実装関数は以下の通り
'*              : ・初期処理各種（$(function(){～}内）
'*              : ・asTMF310LayerMeisaiRecipeSearch_PreProcess  ★他機能からの呼び出し用関数
'*              : ・asTMF310LayerParameterCheck                 ★パラメータの入力・初期値設定
'*              :
'*              : ・asTMF310LayerMeisaiRecipeSearch
'*              : ・asTMF310LayerRecipeSyokuzaiKoshin
'*              : ・asTMF310LayerMathKingaku
'*              : ・asTMF310LayerMathTotalKingaku
'*              : ・afTMF310LayerNumCheck
'*              : ・afTMF310LayerPluschk
'*              : ・asTMF310LayerChangeMenuHedderDisplay
'*              : ・asTMF310LayerChangeCommonRecipeHedderDisplay
'*              : ・asTMF310LayerChangeNewRecipeHedderDisplay
'*              : ・asTMF310LayerSetHedderDisplay
'*              : ・afTMF310LayerGetYoubiRecipeSetteiDisp
'*              : ・asTMF310LayerRecipeDispChangeSetteiTani
'*              : ・asTMF310LayerOpenSyokuzaiSubWin
'*              : ・asTMF310LayerDelSyokuzai
'*              : ・asTMF310LayerRecipeSyokuzaiAllDelete
'*              : ・asTMF310LayerTanituSearchSyokuzai
'*              : ・asTMF310LayerCommonRecipeCopy
'*              : ・asTMF310LayerEditSyokuzaiKeyPress
'*              : ・afTMF310LayerChkEditSyokuzaiCd
'*              : ・asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage
'*              : ・afTMF310LayerChkNewKaisibi
'*              : ・asTMF310LayerWindowClose
'*              : ・asTMF310LayerOnclickCalender
'*              : ・asTMF310LayerConvertStrHiraKata
'*              : ・asTMF310LayerConvertStrHanZen
'*              : ・afTMF310LayerShowMessage
'*              : ・afTMF310LayerShowLayer
'*              : ・afTMF310LayerShowLayerSecond
'*              :
'*              : ・asTMF310LayerAddRow
'*              : ・asTMF310LayerdeleteRow
'*              : ・asTMF310LayerdeleteAllRow
'*              :
'*              : asTMF310LayerMeisaiRecipeSearch～afTMF310LayerShowLayerSecondは元々のTMF310からの移植関数
'*              : asTMF310LayerAddRow～asTMF310LayerdeleteAllRowは『その他食材』の操作用
'*              : 
'*              : また元々のTMF310ではjs_common.jsの「cfPreClosePopup」を直接上書きしていたが、
'*              : こちらではasTMF310LayerMeisaiRecipeSearch内で動的に上書きを行う。
'*              :
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
    //丸め共通関数(金額計算用)
    call csRoundNumber
    call cfChgStrToNum
    call cfChgNumToStr
%>

<script type="text/javascript">
<!--
    <%'検索中フラグ'%>
    var apblnTMF310LayerEditSearchSyokuzaiCtrlFlg = false;

    <% Call csFuncIsNumeric2 %>
    <% Call csFuncToHankaku %>
    
$(function(){
    if ($(document).on) {
        //メニュー情報部最大小画像押下
        $(document).on("click", "#idTMF310LayerMenuHeader", function(){
            asTMF310LayerChangeMenuHedderDisplay();
        })
        //共通レシピ情報部最大小画像押下
        $(document).on("click", "#idTMF310LayerCommonRecipeHeader", function(){
            asTMF310LayerChangeCommonRecipeHedderDisplay();
        })
        //新レシピ情報部最大小画像押下
        $(document).on("click", "#idTMF310LayerNewRecipeHeader", function(){
            asTMF310LayerChangeNewRecipeHedderDisplay();
        })
        
        //レシピ更新
        $(document).on("click", "#imgTMF310LayerRecipeSyokuzaiKoshin", function(){
            asTMF310LayerRecipeSyokuzaiKoshin();
        })
        //共通レシピ全削除ボタン押下時処理
        $(document).on("click", "#imgTMF310LayerCommonRecipeSyokuzaiAllDelete", function(){
            if(confirm("共通レシピ情報の全食材を削除しますがよろしいですか？")){
                asTMF310LayerRecipeSyokuzaiAllDelete(<%=P_CON_TMF310_LAYER_RECIPE_COMMON%>);
            }
        })
        //新レシピ全削除ボタン押下時処理
        $(document).on("click", "#imgTMF310LayerNewRecipeSyokuzaiAllDelete", function(){
            if(confirm("新レシピ情報の全食材を削除しますがよろしいですか？")){
                asTMF310LayerRecipeSyokuzaiAllDelete(<%=P_CON_TMF310_LAYER_RECIPE_NEW%>);
            }
        })
        //共通レシピを複写押下処理
        $(document).on("click", "#divTMF310LayerCommonRecipeCopy", function(){
            if(confirm("現在入力中の新レシピ情報がクリアされますが、よろしいですか？")){
                asTMF310LayerCommonRecipeCopy();
            }
        })
        
    }else{
        
        //メニュー情報部最大小画像押下
        $("#idTMF310LayerMenuHeader").live("click", function(){
            asTMF310LayerChangeMenuHedderDisplay();
        })
        //共通レシピ情報部最大小画像押下
        $("#idTMF310LayerCommonRecipeHeader").live("click", function(){
            asTMF310LayerChangeCommonRecipeHedderDisplay();
        })
        //新レシピ情報部最大小画像押下
        $("#idTMF310LayerNewRecipeHeader").live("click", function(){
            asTMF310LayerChangeNewRecipeHedderDisplay();
        })
        
        //レシピ更新
        $("#imgTMF310LayerRecipeSyokuzaiKoshin").live("click", function(){
            asTMF310LayerRecipeSyokuzaiKoshin();
        })
        //共通レシピ全削除ボタン押下時処理
        $("#imgTMF310LayerCommonRecipeSyokuzaiAllDelete").live("click", function(){
            if(confirm("共通レシピ情報の全食材を削除しますがよろしいですか？")){
                asTMF310LayerRecipeSyokuzaiAllDelete(<%=P_CON_TMF310_LAYER_RECIPE_COMMON%>);
            }
        })
        //新レシピ全削除ボタン押下時処理
        $("#imgTMF310LayerNewRecipeSyokuzaiAllDelete").live("click", function(){
            if(confirm("新レシピ情報の全食材を削除しますがよろしいですか？")){
                asTMF310LayerRecipeSyokuzaiAllDelete(<%=P_CON_TMF310_LAYER_RECIPE_NEW%>);
            }
        })
        //共通レシピを複写押下処理
        $("#divTMF310LayerCommonRecipeCopy").live("click", function(){
            if(confirm("現在入力中の新レシピ情報がクリアされますが、よろしいですか？")){
                asTMF310LayerCommonRecipeCopy();
            }
        })
    }
    //閉じる前にアラート
    <%' cfClosePopupに割り込み %>
    var funcOriginal = cfClosePopup;
    cfClosePopup = function() {
        if ($("#hidTMF310LayerInputMeisaiModify").val() != undefined){
            if ($("#hidTMF310LayerInputMeisaiModify").val() == "true") {
                if (!confirm("編集内容は破棄されますがよろしいですか？")) {
                    return false;
                }
                $("#hidTMF310LayerInputMeisaiModify").val("false");
            }
        }
        funcOriginal();
    }

})

<%
'******
'*----- 他機能からの呼び出し用関数
'******
%>
<%
'************************************************************************
'*  JS関数名    : asTMF310LayerMeisaiRecipeSearch_PreProcess
'*  機能概要    : レシピ設定画面表示処理(ajax)
'*  引数        : vParameter  : 以下の要素を持つオブジェクト
'*                  {
'*          必須    MenuCd                     :ﾒﾆｭｰCD
'*          必須    , RecipeSetteiTani         :初期表示レシピ設定単位
'*          必須    , MenuSiyoFlg              :ﾒﾆｭｰ使用ﾌﾗｸﾞ 0:業態ﾒﾆｭｰ 1:店舗ﾒﾆｭｰ 9:未定(業態/店舗 使用しないが仮)
'*          必須    , Phase                    :処理モード (「tmf310RecipeLayer_write_const.asp」の「P_CON_TMF310_LAYER_SHORI_MODE_*」参照
'*          必須    , SelGyotaiCd              :選択業態CD
'*          必須    , SelTenpo                 :選択店舗INDEX
'*          必須    , MenuPhase                :ﾚｼﾋﾟﾌｪｰｽﾞ(0:ﾒﾆｭｰﾚｼﾋﾟ 1:半製品ﾚｼﾋﾟ)
'*          必須    , HanseihinRecipeTani      :半製品レシピ単位(0:企業 1:店舗)
'*                  , LogName                  :画面ログ名称
'*                  , SyoriTime                :システム時間
'*                  , SelKigyoCd               :選択企業CD
'*                  , Kitenbi                  :基点日
'*                  , GetsudoTo                :月度
'*                  , Taisyobi                 :対象日
'*                  , GyotaiTenpoTransitionFlg :業態店舗からの遷移フラグ 0:遷移なし 1:遷移あり (店舗CDを表示順としてみるのかの判断)
'*                  , MenuMeisai_DisplayCount  :表示件数
'*                  , DebugMode                :デバッグモード
'*                  , ZeiHyojiKbn              :税表示区分
'*                  }
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asTMF310LayerMeisaiRecipeSearch_PreProcess(vParameter) {
    
    // ajaxWait画像を表示
    afAjaxWaitShow();

    //入力チェック・初期値設定
    if (!asTMF310LayerParameterCheck(vParameter)) {
        <%' ajaxWait画面非表示化 '%>
        afAjaxWaitHide();
        alert('<%cwStr(Replace(MSG_ERR026, "{0}", "レシピ設定レイヤ"))%>');
        return;
    }

    var xDataMap = {
        hidMenuCd                     : vParameter.MenuCd
        , hidMenuSiyoFlg              : vParameter.MenuSiyoFlg
        , hidPhase                    : vParameter.Phase
        , hidLogName                  : vParameter.LogName
        , hidSyoriTime                : vParameter.SyoriTime
        , hidSelKigyoCd               : vParameter.SelKigyoCd
        , hidSelGyotaiCd              : vParameter.SelGyotaiCd
        , hidSelTenpo                 : vParameter.SelTenpo
        , hidMenuPhase                : vParameter.MenuPhase
        , hidHanseihinRecipeTani      : vParameter.HanseihinRecipeTani
        , hidKitenbi                  : vParameter.Kitenbi
        , hidGetsudoTo                : vParameter.GetsudoTo
        , hidTaisyobi                 : vParameter.Taisyobi
        , hidGyotaiTenpoTransitionFlg : vParameter.GyotaiTenpoTransitionFlg
        , hidMenuMeisai_DisplayCount  : vParameter.MenuMeisai_DisplayCount
        , hidDebugMode                : vParameter.DebugMode
        , hidChkMenuGenkaKoshinFlg    : csGetCookie("chkMenuGenkaKoshinFlg")
        , hidZeiHyojiKbn              : vParameter.ZeiHyojiKbn
    }

    //正常実行時:レシピレイヤ表示
    var xFuncSuccess = (function(vMenuCd_Arg, vRecipeSetteiTani_Arg, vMenuSiyoFlg_Arg) {
        return function(data, textStatus, errorThrown) {
            $("body").append(data);
            asTMF310LayerMeisaiRecipeSearch(vMenuCd_Arg,vRecipeSetteiTani_Arg,vMenuSiyoFlg_Arg);
        };
    })(vParameter.MenuCd, vParameter.RecipeSetteiTani, vParameter.MenuSiyoFlg);

    $("#divTMF310LayerRecipeAllFrame").remove();

    <%' Ajax実行 '%>
    csAspitAjax({
        name       : "asTMF310LayerPreview"
        ,url        : "../../../food/tm/common/tmf310RecipeLayer_write_html.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : xFuncSuccess
        ,error      : function(data, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
            //レシピ設定レイヤにエラー表示
            afTMF310LayerShowMessage("<% cwStr(G_CON_RESULT_CODE_NG) %>");
        }
    });

    asTMF310LayerMeisaiRecipeSearch_CookieMsg();

}

<%
'************************************************************************
'*  JS関数名    : asTMF310LayerMeisaiRecipeSearch_CookieMsg
'*  機能概要    : クッキーの値有無チェック
'*  引数        : なし
'*  戻り値      : なし
'*  備考        : 
'*  更新履歴    : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by ishikawa
'************************************************************************
%>
function asTMF310LayerMeisaiRecipeSearch_CookieMsg() {

    if ($("#selTMF310LayerRecipeSetteiTani").val() == undefined) {        
        setTimeout(
            function(){
                asTMF310LayerMeisaiRecipeSearch_CookieMsg();
            }, 200);
    } else {
        if (csGetCookie("chkMenuGenkaKoshinFlg") == "" || 
                csGetCookie("chkMenuGenkaKoshinFlg") == "undefined" || 
                csGetCookie("chkMenuGenkaKoshinFlg") == "null") {
            alert("メニュー原価更新設定のクッキーが存在しません。\n初期値(OFF)をセットします。");
        }
    }
}

<%
'************************************************************************
'*  JS関数名    : asTMF310LayerParameterCheck
'*  機能概要    : パラメータの入力・初期値設定
'*  引数        : vParameter  : 以下の要素を持つオブジェクト
'*                  {
'*          必須    MenuCd                     :ﾒﾆｭｰCD
'*          必須    , RecipeSetteiTani         :初期表示レシピ設定単位
'*          必須    , MenuSiyoFlg              :ﾒﾆｭｰ使用ﾌﾗｸﾞ 0:業態ﾒﾆｭｰ 1:店舗ﾒﾆｭｰ 9:未定(業態/店舗 使用しないが仮)
'*          必須    , Phase                    :処理モード (「tmf310RecipeLayer_write_const.asp」の「P_CON_TMF310_LAYER_SHORI_MODE_*」参照
'*          必須    , SelGyotaiCd              :選択業態CD
'*          必須    , SelTenpo                 :選択店舗INDEX
'*          必須    , MenuPhase                :ﾚｼﾋﾟﾌｪｰｽﾞ(0:ﾒﾆｭｰﾚｼﾋﾟ 1:半製品ﾚｼﾋﾟ)
'*          必須    , HanseihinRecipeTani      :半製品レシピ単位(0:企業 1:店舗)
'*                  , LogName                  :画面ログ名称
'*                  , SyoriTime                :システム時間
'*                  , SelKigyoCd               :選択企業CD
'*                  , Kitenbi                  :基点日
'*                  , GetsudoTo                :月度
'*                  , Taisyobi                 :対象日
'*                  , GyotaiTenpoTransitionFlg :業態店舗からの遷移フラグ 0:遷移なし 1:遷移あり (店舗CDを表示順としてみるのかの判断)
'*                  , MenuMeisai_DisplayCount  :表示件数
'*                  , DebugMode                :デバッグモード
'*                  , ZeiHyojiKbn              :税表示区分
'*                  }
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>

function asTMF310LayerParameterCheck(vParameter)
{
    //必須チェック
    if(vParameter.MenuCd == undefined || vParameter.MenuCd == null){
        csConsoleLog("「MenuCd」を渡してください : asTMF310LayerMeisaiRecipeSearch_PreProcess(tmf310RecipeLayer_ajax_js.asp)");
        return;
    }
    if(vParameter.MenuSiyoFlg == undefined || vParameter.MenuSiyoFlg == null){
        csConsoleLog("「MenuSiyoFlg」を渡してください : asTMF310LayerMeisaiRecipeSearch_PreProcess(tmf310RecipeLayer_ajax_js.asp)");
        return;
    }
    if(vParameter.RecipeSetteiTani == undefined || vParameter.RecipeSetteiTani == null){
        csConsoleLog("「RecipeSetteiTani」を渡してください : asTMF310LayerMeisaiRecipeSearch_PreProcess(tmf310RecipeLayer_ajax_js.asp)");
        return;
    }
    if(vParameter.Phase == undefined || vParameter.Phase == null){
        csConsoleLog("「Phase」を渡してください : asTMF310LayerMeisaiRecipeSearch_PreProcess(tmf310RecipeLayer_ajax_js.asp)");
        return;
    }
    if(vParameter.SelGyotaiCd == undefined || vParameter.SelGyotaiCd == null){
        csConsoleLog("「SelGyotaiCd」を渡してください : asTMF310LayerMeisaiRecipeSearch_PreProcess(tmf310RecipeLayer_ajax_js.asp)");
        return;
    }
    if(vParameter.SelTenpo == undefined || vParameter.SelTenpo == null){
        csConsoleLog("「SelTenpo」を渡してください : asTMF310LayerMeisaiRecipeSearch_PreProcess(tmf310RecipeLayer_ajax_js.asp)");
        return;
    }
    if(vParameter.MenuPhase == undefined || vParameter.MenuPhase == null){
        csConsoleLog("「MenuPhase」を渡してください : asTMF310LayerMeisaiRecipeSearch_PreProcess(tmf310RecipeLayer_ajax_js.asp)");
        return;
    }
    if(vParameter.HanseihinRecipeTani == undefined || vParameter.HanseihinRecipeTani == null){
        csConsoleLog("「HanseihinRecipeTani」を渡してください : asTMF310LayerMeisaiRecipeSearch_PreProcess(tmf310RecipeLayer_ajax_js.asp)");
        return;
    }

    //入力チェック・存在しない場合、初期値設定
    
    if(vParameter.LogName == undefined || vParameter.LogName == null){
        vParameter.LogName = "<% cwStr(SESSION("PROCID")) %>";
    }
    if(vParameter.SyoriTime == undefined || vParameter.SyoriTime == null){
        xSyoriTime = "<% cwStr(cfSetDatetime()) %>";
    }
    if(vParameter.SelKigyoCd == undefined || vParameter.SelKigyoCd == null){
        vParameter.SelKigyoCd = <%cwStr(cfTryCLng(Trim(Session("wk_ComCd")), 0))%>;
    }
    if(vParameter.Kitenbi == undefined || vParameter.Kitenbi == null){
        vParameter.Kitenbi = "";
    }
    if(vParameter.GetsudoTo == undefined || vParameter.GetsudoTo == null){
        vParameter.GetsudoTo = "";
    }
    if(vParameter.Taisyobi == undefined || vParameter.Taisyobi == null){
        vParameter.Taisyobi = "<% cwStr(cfFormatDateYMD(cfSetDatetime())) %>";
    }
    if(vParameter.GyotaiTenpoTransitionFlg == undefined || vParameter.GyotaiTenpoTransitionFlg == null){
        vParameter.GyotaiTenpoTransitionFlg = <% cwStr(P_CON_TMF310_LAYER_GYOTAI_TENPO_SENI_FLG_SENI) %>;
    }
    if(vParameter.MenuMeisai_DisplayCount == undefined || vParameter.MenuMeisai_DisplayCount == null){
        vParameter.MenuMeisai_DisplayCount = <% cwStr(P_CON_TMF310_LAYER_MAX_COUNT_DEFAULT) %>;
    }    
    if(vParameter.DebugMode == undefined || vParameter.DebugMode == null){
        vParameter.DebugMode = false;
    }else{
        if (vParameter.DebugMode == true || vParameter.DebugMode.toLowerCase() == "true"){
            vParameter.DebugMode = 1;
        }else{
            vParameter.DebugMode = 0;
        }
    }
    if(vParameter.ZeiHyojiKbn == undefined || vParameter.ZeiHyojiKbn == null){
        vParameter.ZeiHyojiKbn = 0;
    }

    return true;
}


<%
'******
'*----- 内部用関数（元々のTMF310からの移植関数）
'******
%>
<%
'************************************************************************
'*  JS関数名    : asTMF310LayerMeisaiRecipeSearch
'*  機能概要    : レシピ設定画面表示処理(ajax)
'*  引数        : vMenuCd             :ﾒﾆｭｰCD
'*              : vRecipeSetteiTani   :初期表示レシピ設定単位
'*              : vMenuSiyoFlg        :ﾒﾆｭｰ使用ﾌﾗｸﾞ 0:業態ﾒﾆｭｰ 1:店舗ﾒﾆｭｰ 9:未定(業態/店舗 使用しないが仮)
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asTMF310LayerMeisaiRecipeSearch(vMenuCd,vRecipeSetteiTani,vMenuSiyoFlg) {
    
    // 一番上にScrollTopさせる
    $(window).scrollTop(0);
    $("#hidTMF310LayerMenuSiyoFlg").val(vMenuSiyoFlg);
    // 食材変更Divをクリア
    $("#idTMF310LayerRecipeChangeLayer").html('');
    $("#idTMF310LayerRecipeSetteiLayer").html('');
    $("#divTMF310LayerSyokuzaiSearchLayer").html('');
    $("#idTMF310LayerMeisaiTestLayer").html('');
    
    var xDataMap = {  hidPhase                      : <%=P_CON_TMF310_LAYER_SHORI_MODE_RECIPE_SETTEI%>
                    , hidLogName                    : "<%=agstrLogName%>"
                    , hidStrSyoriTime               : $("#hidTMF310LayerStrSyoriTime").val()
                    , hidSelKigyoCd                 : $("#hidTMF310LayerSelKigyoCd").val()
                    , hidSelGyotaiCd                : $("#hidTMF310LayerSelGyotaiCd").val()
                    , hidSelTenpoCd                 : $("#hidTMF310LayerSelTenpoCd").val()
                    , hidMenuSiyoFlg                : $("#hidTMF310LayerMenuSiyoFlg").val()
                    , hidMenuPhase                  : $("#hidTMF310LayerMenuPhase").val()
                    , hidSelMenuCd                  : vMenuCd
                    , hidDefRecipeTani              : vRecipeSetteiTani
                    , hidHanseihinRecipeTani        : $("#hidTMF310LayerHanseihinRecipeTani").val()
                    , hidKitenbi                    : $("#hidTMF310LayerKitenbi").val()
                    , hidGetsudoTo                  : $("#hidTMF310LayerGetsudoTo").val()
                    , hidTaisyobi                   : $("#hidTMF310LayerTaisyobi").val()
                    , hidGyotaiTenpoTransitionFlg   : $("#hidTMF310LayerGyotaiTenpoTransitionFlg").val()
                    , hidDebugMode                  : $("#hidTMF310LayerDebugMode").val()
                    , hidChkMenuGenkaKoshinFlg      : $("#hidChkMenuGenkaKoshinFlg").val() 
                    , hidZeiHyojiKbn                : $("#hidZeiHyojiKbn").val() 
                    }
    
    // Ajax実行
    csAspitLoad({
        selector   : "#idTMF310LayerMeisaiTestLayer"
        ,name       : "asTMF310LayerMeisaiRecipeSearch"
        ,url        : "../../../food/tm/common/tmf310RecipeLayer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理

            
            switch (responseText) {
                case 'err': // エラー
                    //レシピ設定レイヤにエラー表示
                    $("#idTMF310LayerMeisaiTestLayer").html('');
                    afTMF310LayerShowLayer("divTMF310LayerRecipeSetteiFrame");
                    asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_none':   // 他ユーザ削除
                    //レシピ設定レイヤにエラー表示
                    $("#idTMF310LayerMeisaiTestLayer").html('');
                    afTMF310LayerShowLayer("divTMF310LayerRecipeSetteiFrame");
                    asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("<%= MSG_ERR002%>");
                    break;
                default:    // 正常終了

                    //レイヤを閉じる前の関数に上書きをしておく
                    var xFuncOriginal = cfPreClosePopup;
                    var xFuncOverwrite = function() {
                        xFuncOriginal();
                        var xdivTMF310LayerRecipeSetteiFrame = document.getElementById("xdivTMF310LayerRecipeSetteiFrame");
                        if (xdivTMF310LayerRecipeSetteiFrame && xdivTMF310LayerRecipeSetteiFrame.style.display == "none") {
                            asTMF310LayerWindowClose();
                        }
                        cfPreClosePopup = xFuncOriginal;
                    };
                    cfPreClosePopup = xFuncOverwrite;

                    // 明細Divを表示化
                    afTMF310LayerShowLayer("divTMF310LayerRecipeSetteiFrame");

                    //曜日設定
                    afTMF310LayerGetYoubiRecipeSetteiDisp();
                    //各金額計算
                    asTMF310LayerMathTotalKingaku(0,1);
                    asTMF310LayerMathTotalKingaku(0,2);
                    asTMF310LayerMathTotalKingaku(2,1);
                    asTMF310LayerMathTotalKingaku(2,2);

                    //レシピ画面参照設定
                    if($("#hidTMF310LayerMenuSiyoFlg").val()==<%=P_CON_TMF310_LAYER_GYOTAIMENU%>){
                        //業態ﾒﾆｭｰ
                        $(".referenceClass").removeClass("nodisp");
            }else{
            //店舗ﾒﾆｭｰ
                    if($("#hidTMF310LayerActiveRecipeTani").val()==<%=P_CON_TMF310_LAYER_RECIPEKBN_TENPO%>){
                        //店舗設定の場合
                        $(".referenceClass").removeClass("nodisp");
                    }else{
            //業態/店舗設定の場合
                        $(".referenceClass").addClass("nodisp");
                    }
                }
                break;
            }

        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            
            // ajaxエラー
            <%If agblnDebugMode Then%>
                asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("<%= MSG_ERR001%>");
            <%End If%>

        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            
            // 検索条件入力部非表示化
            if ( typeof asSetKensakuDisplay == "function")  {
                asSetKensakuDisplay(0);
            }
            // ajaxWait画面非表示化
            afAjaxWaitHide();
            // コマンドボタンの表示制御 
            if ( typeof asCmdBtnDisplayChange == "function")  {
                asCmdBtnDisplayChange(2);
            }

        }
        });

}

<%
'************************************************************************
'*  JS関数名    : asTMF310LayerRecipeSyokuzaiKoshin
'*  機能概要    : レシピ設定更新処理(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 その他使用食材は数量0で登録可 by 吉村
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'*              : Rev 24.4.19a  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asTMF310LayerRecipeSyokuzaiKoshin() {

    //サブウィンドウ閉じる
    asTMF310LayerWindowClose();
    
    var xIdx
    var xSu
    var xSyokuzaiCdComma = "";
    var xSuryoComma = "";
    var xHattyuCtrlKbnComma = "";
    var xDelFlgComma = "";
    var xTempDelFlg = 0;
    var xDebugMode = 0;
    var xZeiHyojiKbn = 0;
    
    var xCommonSyokuzaiCdComma = "";
    var xCommonSuryoComma = "";
    var xCommonHattyuCtrlKbnComma = "";
    var xCommonDelFlgComma = "";
    var xNewSyokuzaiCdComma = "";
    var xNewSuryoComma = "";
    var xNewHattyuCtrlKbnComma = "";
    var xNewDelFlgComma = "";
    var xNewOldDisp
    var xNewOldKbn
    var xParamNm
    var xCommonRecipeTorokuryo = "";
    var xNewRecipeTorokuryo = "";

    var xActiveRecipeTani = "";
    var xMenuSiyoFlg = "";
    var xSelKigyoCd = 0
    var xSelGyotaiCd = 0;
    var xSelTenpoCd =0;
    
    var xOtherShokuzaiName = "";
    var xOtherShokuzaiCount = "";
    var xOtherShokuzaiTaniCode = "";
    
    var xCommonOtherShokuzaiName = "";
    var xCommonOtherShokuzaiCount = "";
    var xCommonOtherShokuzaiTaniCode = "";
    var xNewOtherShokuzaiName = "";
    var xNewOtherShokuzaiCount = "";
    var xNewOtherShokuzaiTaniCode = "";

    var xCommonSyokuzaiDataSonzaiFlg = 0;   //共通レシピ登録データ有無フラグ
    var xNewSyokuzaiDataSonzaiFlg = 0;      //新レシピ登録データ有無フラグ

    var xCommonOtherSyokuzaiDataSonzaiFlg = 0;  //その他食材共通レシピ登録データ有無フラグ
    var xNewOtherSyokuzaiDataSonzaiFlg = 0;     //その他食材新レシピ登録データ有無フラグ
    
    <%'半製品時%>
    var xHanseihinRecipeTani = 0;
    
    if ($("#hidTMF310LayerActiveRecipeTani").val() != undefined){
        xActiveRecipeTani = $("#hidTMF310LayerActiveRecipeTani").val();
    }
    if ($("#hidTMF310LayerMenuSiyoFlg").val() != undefined){
        xMenuSiyoFlg = $("#hidTMF310LayerMenuSiyoFlg").val();
    }
    if ($("#hidTMF310LayerSelKigyoCd").val() != undefined){
        xSelKigyoCd = $("#hidTMF310LayerSelKigyoCd").val();
    }
    if ($("#hidTMF310LayerSelGyotaiCd").val() != undefined){
        xSelGyotaiCd = $("#hidTMF310LayerSelGyotaiCd").val();
    }
    if ($("#hidTMF310LayerSelTenpoCd").val() != undefined){
        xSelTenpoCd = $("#hidTMF310LayerSelTenpoCd").val();
    }
    if ($("#hidTMF310LayerDebugMode").val() != undefined){
        xDebugMode = $("#hidTMF310LayerDebugMode").val();
    }
    if ($("#hidZeiHyojiKbn").val() != undefined){
        xZeiHyojiKbn = $("#hidZeiHyojiKbn").val();
    }
    
    for(xNewOldKbn = 0;xNewOldKbn <=2;xNewOldKbn = xNewOldKbn +2){
        
        xSyokuzaiCdComma = "";
        xSuryoComma = "";
        xHattyuCtrlKbnComma = "";
        xDelFlgComma = "";
        xOtherShokuzaiName =  "";
        xOtherShokuzaiCount =  "";
        xOtherShokuzaiTaniCode = "";
        
        if(xNewOldKbn == 0 ){
            xNewOldDisp = "Common";
        }else{
            xNewOldDisp = "New";
        }
        
        if($("#hidTMF310LayerDefRecipeTani").val()==$("#hidTMF310LayerActiveRecipeTani").val()){
            xParamNm = xNewOldDisp + "First";
        }else{
            xParamNm = xNewOldDisp + "Second";
        }
        
        xSu = $("#hidTMF310Layer" + xParamNm + "RecipeAddKaisu").val();
        
        
        for ( var xIdx = 0; xIdx < xSu; xIdx++ ){
            if($("#txtTMF310Layer" + xParamNm + "RecipeSuryo" + xIdx).val() - 0 == 0){
                //数量が0のものは削除とみなす
                xTempDelFlg = 1
            }else{
                xTempDelFlg = $("#hidTMF310Layer" + xParamNm + "RecipeDelFlg" + xIdx).val();
            }
            if(xTempDelFlg == undefined){
                //共通ﾚｼﾋﾟで削除したものを複写した時用
                xTempDelFlg = 1;
            }
            if(xSyokuzaiCdComma ==''){
                xSyokuzaiCdComma = $("#hidTMF310Layer" + xParamNm + "RecipeSyokuzaiCd" + xIdx).val()
                xSuryoComma = $("#txtTMF310Layer" + xParamNm + "RecipeSuryo" + xIdx).val()
                xHattyuCtrlKbnComma = $("#chkTMF310Layer" + xParamNm + "RecipeHattyuCtrl" + xIdx).prop("checked");
                xDelFlgComma = xTempDelFlg              
            }else{
                xSyokuzaiCdComma = xSyokuzaiCdComma + "," + $("#hidTMF310Layer" + xParamNm + "RecipeSyokuzaiCd" + xIdx).val()
                xSuryoComma = xSuryoComma + "," + $("#txtTMF310Layer" + xParamNm + "RecipeSuryo" + xIdx).val()
                xHattyuCtrlKbnComma = xHattyuCtrlKbnComma + "," + $("#chkTMF310Layer" + xParamNm + "RecipeHattyuCtrl" + xIdx).prop("checked");
                xDelFlgComma = xDelFlgComma + "," + xTempDelFlg
            }
            

            if(xTempDelFlg == 0){
                //使用数量チェック
                //削除ﾌﾗｸﾞが立っていないもののみ
                if (afTMF310LayerNumCheck(document.frmRecipeSettei.elements["txtTMF310Layer" + xParamNm + "RecipeSuryo" + xIdx], 6, 3)==false){return false;}
                
                //登録データ存在フラグ
                if(xNewOldKbn == 0 ){
                    xCommonSyokuzaiDataSonzaiFlg = 1;
                }else{
                    xNewSyokuzaiDataSonzaiFlg = 1;
                }
            }
        }
        
        var xarrOtherShokuzaiNameTemp = [];
        var xShokuzaiNameConvert = ""
        for ( var xIdx = 0; xIdx < $("#hidTMF310Layer" + xParamNm + "OtherShokuzaiNumber").val(); xIdx++ ){
            var $xObjShokuzaiName = $("#idTMF310Layer" + xParamNm + "OtherShokuzaiName_" + xIdx);
            var $xObjShokuzaiCount = $("#idTMF310Layer" + xParamNm + "OtherShokuzaiUseCount_" + xIdx);
            var $xObjShokuzaiTaniCode = $("#idTMF310Layer" + xParamNm + "OtherShokuzaiTani_" + xIdx);
            //■■その他食材・入力チェック■■
            var xOtherShokuzaiNameValue = $xObjShokuzaiName.val();
            var xOtherShokuzaiCountValue = $xObjShokuzaiCount.val();
            if (!xOtherShokuzaiNameValue && !xOtherShokuzaiCountValue) {
                //名称も数量も未入力の項目は登録対象外
                continue;
            }
            if ($("#hidTMF310Layer" + xParamNm + "ReceiptDeleteFlg_" + xIdx).val() == "1") {
                //削除済みは登録対象外
                continue;
            }
            
            //食材名称重複チェック
            if (xOtherShokuzaiNameValue != ""){
                xShokuzaiNameConvert = xOtherShokuzaiNameValue;
                xShokuzaiNameConvert = asTMF310LayerConvertStrHiraKata(xShokuzaiNameConvert);
                xShokuzaiNameConvert = asTMF310LayerConvertStrHanZen(xShokuzaiNameConvert);
                
                if ($.inArray(xShokuzaiNameConvert, xarrOtherShokuzaiNameTemp) >= 0){
                    alert(MSG_ERR016.replace("{0}", "【その他食材名称】"));
                    $xObjShokuzaiName.focus();
                    return false;
                }
                
            }else{
                alert(MSG_ERR001_1.replace("{0}", "【その他食材名称】"));
                $xObjShokuzaiName.focus();
                return false;
            }
            
            //その他食材名称桁数チェック
            if (!cfValidateZenkakuLength_jQueryObj($xObjShokuzaiName, 50)) {
                $xObjShokuzaiName.focus();
                return false;
            }
            if (xOtherShokuzaiCountValue != "") {
                //その他食材数量桁数チェック
                if (afTMF310LayerNumCheck(document.frmRecipeSettei.elements["idTMF310Layer" + xParamNm + "OtherShokuzaiUseCount_" + xIdx], 6, 3) == false){
                    $xObjShokuzaiCount.focus();
                    return false;
                }
            }
            
            //値格納
            if (!xOtherShokuzaiCountValue) {
                //その他食材の場合、数量無しは削除でなく０登録
                xOtherShokuzaiCountValue = "0";
            }
            if (xOtherShokuzaiName == ""){
                xOtherShokuzaiName =  xOtherShokuzaiNameValue;
                xOtherShokuzaiCount =  xOtherShokuzaiCountValue;
                xOtherShokuzaiTaniCode = $xObjShokuzaiTaniCode.val();
            }else{
                xOtherShokuzaiName = xOtherShokuzaiName + "~|~" + xOtherShokuzaiNameValue;
                xOtherShokuzaiCount = xOtherShokuzaiCount + "~|~" + xOtherShokuzaiCountValue;
                xOtherShokuzaiTaniCode = xOtherShokuzaiTaniCode + "~|~" + $xObjShokuzaiTaniCode.val();
            }
            xarrOtherShokuzaiNameTemp.push(xShokuzaiNameConvert); //重複チェック用
        }

        if(xNewOldKbn == 0 ){
            xCommonSyokuzaiCdComma = xSyokuzaiCdComma
            xCommonSuryoComma = xSuryoComma
            xCommonHattyuCtrlKbnComma = xHattyuCtrlKbnComma
            xCommonDelFlgComma = xDelFlgComma
            xCommonRecipeTorokuryo = $("#hidTMF310LayerCommonRecipeTorokuryo").val()
            
            //その他食材
            xCommonOtherShokuzaiName = xOtherShokuzaiName
            xCommonOtherShokuzaiCount = xOtherShokuzaiCount
            xCommonOtherShokuzaiTaniCode = xOtherShokuzaiTaniCode
        }else{
            xNewSyokuzaiCdComma = xSyokuzaiCdComma
            xNewSuryoComma = xSuryoComma
            xNewHattyuCtrlKbnComma = xHattyuCtrlKbnComma
            xNewDelFlgComma = xDelFlgComma
            xNewRecipeTorokuryo = $("#hidTMF310LayerNewRecipeTorokuryo").val()

            //その他食材
            xNewOtherShokuzaiName = xOtherShokuzaiName
            xNewOtherShokuzaiCount = xOtherShokuzaiCount
            xNewOtherShokuzaiTaniCode = xOtherShokuzaiTaniCode
        }
        if ($("#hidMenuPhase").val() == <%cwStr(P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN)%>){
            <%'ﾚｼﾋﾟ登録量チェック%>
            if (afTMF310LayerNumCheck(document.frmRecipeSettei.elements["hidTMF310Layer" + xNewOldDisp + "RecipeTorokuryo"], 6, 3)==false){return false;}
            if (document.frmRecipeSettei.elements["hidTMF310Layer" + xNewOldDisp + "RecipeTorokuryo"].value == 0){
                alert("レシピ登録量に\n0 は登録できません。");
                document.frmRecipeSettei.elements["hidTMF310Layer" + xNewOldDisp + "RecipeTorokuryo"].focus()
                return false;
            }
        }
    }
    //共通レシピ設定なし、新レシピ設定ありの場合NG
    if((xCommonSyokuzaiDataSonzaiFlg == 0) && (xNewSyokuzaiDataSonzaiFlg == 1)){
        alert("共通レシピを設定してください。");
        return false;
    }
    if(xNewSyokuzaiDataSonzaiFlg == 1) {
        //新開始日チェック
        if(afTMF310LayerChkNewKaisibi() == false){return false;};
    }
    // レシピ設定画面以外からの呼出時、アラート表示しないようにする
    if (xZeiHyojiKbn == 1 || xZeiHyojiKbn == 2){
        if($("input[name=chkMenuGenkaKoshinFlg]:checked").val()) {
            if ($("#hidMenuPhase").val() == <%cwStr(P_CON_TMF310_LAYER_SHORI_MODE_MENU)%>) {
                alert("『共通レシピ情報』と『新レシピ情報』の「合計金額」が\n「メニュー情報」の「原価」と「新原価」にそれぞれ反映されます");
            }else{
                alert("『共通レシピ情報』と『新レシピ情報』の「合計金額」が\n「半製品情報」の「原価」と「新原価」にそれぞれ反映されます");
            }
        }    
    }
    if(!confirm("更新してもよろしいですか？")){
        return false;
    }
    
    //業態ﾒﾆｭｰかつ業態/店舗のレシピ設定単位の場合、原価更新を行うかどうかのフラグをチェックなしとする
    var xChkMenuGenkaKoshinFlg  
    if($("#hidTMF310LayerMenuPhase").val() == <%=P_CON_TMF310_LAYER_GYOTAIMENU%> && xActiveRecipeTani == <%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO%> && $("#hidTMF310LayerDefRecipeTani").val() == <%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAI%>){
        xChkMenuGenkaKoshinFlg = "false";
    }else{
        xChkMenuGenkaKoshinFlg = $("#chkTMF310LayerMenuGenkaKoshinFlg").prop("checked");
    }
    //原価更新チェックボックス値の保持
    if ($("input[name=chkMenuGenkaKoshinFlg]:checked").val() != undefined) {
        csSetCookie("chkMenuGenkaKoshinFlg", $("input[name=chkMenuGenkaKoshinFlg]:checked").val());
    } else {
        csSetCookie("chkMenuGenkaKoshinFlg", "false");
    }    
    
// 一番上にScrollTopさせる
$(window).scrollTop(0);
// ajaxWait画像を表示
afAjaxWaitShow()
    
    // Ajax実行

var xDataMap = {  hidPhase                          : <%=P_CON_TMF310_LAYER_SHORI_MODE_RECIPE_UPDATE%>
                , hidLogName                        : "<%=agstrLogName%>"
                , hidStrSyoriTime                   : $("#hidTMF310LayerStrSyoriTime").val()
                , hidSelKigyoCd                     : xSelKigyoCd
                , hidSelGyotaiCd                    : xSelGyotaiCd
                , hidSelTenpoCd                     : xSelTenpoCd
                , hidMenuPhase                      : $("#hidTMF310LayerMenuPhase").val()
                , hidSelMenuCd                      : $("#hidTMF310LayerSelMenuCd").val()
                , hidActiveRecipeTani               : xActiveRecipeTani
                , hidMenuSiyoFlg                    : xMenuSiyoFlg
                , hidCommonRecipeSyokuzaiCdComma    : xCommonSyokuzaiCdComma
                , hidCommonRecipeSuryoComma         : xCommonSuryoComma
                , hidCommonRecipeHattyuCtrlKbnComma : xCommonHattyuCtrlKbnComma
                , hidCommonRecipeDelFlgComma        : xCommonDelFlgComma
                , hidNewRecipeSyokuzaiCdComma       : xNewSyokuzaiCdComma
                , hidNewRecipeSuryoComma            : xNewSuryoComma
                , hidNewRecipeHattyuCtrlKbnComma    : xNewHattyuCtrlKbnComma
                , hidNewRecipeDelFlgComma           : xNewDelFlgComma
                , selNewStartYear                   : $("#selTMF310LayerNewStartYear").val()            
                , selNewStartMonth                  : $("#selTMF310LayerNewStartMonth").val()           
                , selNewStartDay                    : $("#selTMF310LayerNewStartDay").val()
                , hidHanseihinRecipeTani            : $("#hidTMF310LayerHanseihinRecipeTani").val()
                , hidCommonRecipeTorokuryo          : xCommonRecipeTorokuryo
                , hidNewRecipeTorokuryo             : xNewRecipeTorokuryo
                , chkMenuGenkaKoshinFlg             : xChkMenuGenkaKoshinFlg
                , hidGyotaiTenpoTransitionFlg       : $("#hidTMF310LayerGyotaiTenpoTransitionFlg").val()
                , hidCommonOtherShokuzaiName        : afAjaxSearch_EscapeSJIS(xCommonOtherShokuzaiName)
                , hidCommonOtherShokuzaiCount       : afAjaxSearch_EscapeSJIS(xCommonOtherShokuzaiCount)
                , hidCommonOtherShokuzaiTaniCode    : afAjaxSearch_EscapeSJIS(xCommonOtherShokuzaiTaniCode)
                , hidNewOtherShokuzaiName           : afAjaxSearch_EscapeSJIS(xNewOtherShokuzaiName)
                , hidNewOtherShokuzaiCount          : afAjaxSearch_EscapeSJIS(xNewOtherShokuzaiCount)
                , hidNewOtherShokuzaiTaniCode       : afAjaxSearch_EscapeSJIS(xNewOtherShokuzaiTaniCode)
                , hidDebugMode                      : xDebugMode
                , hidZeiHyojiKbn                    : xZeiHyojiKbn
    }
    
    csAspitLoad({
        selector   : "#divTMF310LayerMenuRecipeMeisai"
        ,name       : "asTMF310LayerRecipeSyokuzaiKoshin"
        ,url        : "../../../food/tm/common/tmf310RecipeLayer_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            
            switch (responseText) {
                case 'err': // エラー
                    asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("<%= MSG_ERR001%>");
                    break;
                case 'err_log': // 原価更新ﾛｸﾞF更新失敗
                    asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("処理がタイムアウトになりました。<br><br>レシピデータは登録されましたが、メニューの原価更新処理が完了していません。<br>再度、原価更新処理を実行してください。");
                    break;
                case 'err_bat': // バッチ起動失敗
                    asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("処理が失敗しました。<br><br>レシピデータは登録されましたが、メニューの原価更新処理が完了していません。<br>再度、原価更新処理を実行してください。");
                    break;
                default:    // 正常終了
                    // 明細Divを表示化
                    if (xChkMenuGenkaKoshinFlg && xChkMenuGenkaKoshinFlg !== "false") {
                        asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("レシピデータの更新が完了しました。<br><br>原価更新中です。<br>更新対象のメニュー数によっては時間を要す場合があります。<br>※画面を閉じても原価更新処理は続行されます。");
                    } else {
                        asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("<%= MSG_INF003%>");
                    }
                    
                    // 税表示区分
                    $("#hidZeiHyojiKbn").val(xZeiHyojiKbn);
                    if ($("#hidTMF310LayerMenuPhase").val() == <%cwStr(P_CON_TMF310_LAYER_SHORI_MODE_MENU)%>){
                        //asMeisaiSearchAjax(<%=P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_TANITU%>,1);
                        if ( typeof afMeisaiProcess == "function")  {
                            //レシピ更新後、明細ワーク更新対象のメニューCDセット
                            $("#hidWkUpdMenuCd").val($("#hidTMF310LayerSelMenuCd").val());
                            //WK更新フラグ
                            $("#hidWkUpdAfterUpdFlg").val(1);
                
                            <%'明細部ﾘﾛｰﾄﾞ処理%>
                            var xDispMaxCnt = $("#selMenuMeisai_DisplayCount").val();
                            var xPage = $("#selMenuMeisai_Page").val();
                            $("#hidPageHoukou").val(1);
                            $("#hidRecNum").val(xDispMaxCnt * (xPage - 2));
                            afMeisaiProcess(<%=P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_TRANSITION_TANITU%>);
                        }
                    
                    }else{
                        if ( typeof afMeisaiHanseihinProcess == "function")  {
                            //レシピ更新後、明細ワーク更新対象のメニューCDセット
                            $("#hidWkUpdMenuCd").val($("#hidTMF310LayerSelMenuCd").val());

                            //WK更新フラグ
                            $("#hidWkUpdAfterUpdFlg").val(1);
                
                            <%'明細部ﾘﾛｰﾄﾞ処理%>
                            var xDispMaxCnt = $("#selMenuMeisai_DisplayCount").val();
                            var xPage = $("#selMenuMeisai_Page").val();
                            $("#hidPageHoukou").val(1);
                            $("#hidRecNum").val(xDispMaxCnt * (xPage - 2));
                            afMeisaiHanseihinProcess(<%=P_CON_TMF310_LAYER_SHORI_MODE_MEISAI_TRANSITION_TANITU%>);
                        }
                    }
                break;
            }
        }

        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            
            // ajaxエラー
            asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("<%= MSG_ERR001%>");
            <%If agblnDebugMode Then%>
            // エラー内容をHTML表示
            $("#divTMF310LayerMeisai").html(responseText);
            $("#divTMF310LayerMeisai").show();
            <%End If%>
        }

        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理            

            // 一番上にScrollTopさせる
            $(window).scrollTop(0);
            // ajaxWait画面非表示化
            afAjaxWaitHide();
            // コマンドボタンの表示制御 
            if ( typeof asCmdBtnDisplayChange == "function")  {
                asCmdBtnDisplayChange(2);
            }

        }
    });
}


<%
'************************************************************************
'*  JS関数名    : asTMF310LayerMathKingaku
'*  機能概要    : 金額を計算（ｶﾛﾘｰ計算も）
'*  引数        : xIdx 行
'*              : vNewOldKbn : 共通、新区分 0:共通 2:新
'*              : vFirstSecondKbn : 第一、第二区分(例:第一 業態/店舗 第二 業態など) 1:第一 2:第二
'*  備考        : 金額＝使用数量 * 調理倍率コミ単価 * 100/(100-廃棄率)
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerMathKingaku(xIdx,vNewOldKbn,vFirstSecondKbn){

    var xNewOldDisp
    var xParamNm

    if(vNewOldKbn == 0 ){
        xNewOldDisp = "Common";
    }else{
        xNewOldDisp = "New";
    }
    if(vFirstSecondKbn == 1){
        xParamNm = xNewOldDisp + "First";
    }else{
        xParamNm = xNewOldDisp + "Second";
    }
    var xSuryo, xTanka, xHaikiRate, xCalory;
    if (afTMF310LayerNumCheck(document.frmRecipeSettei.elements["txtTMF310Layer" + xParamNm + "RecipeSuryo" + xIdx], 6, 3)==false){
        xSuryo      = 0;
        xTanka      = 0;
        xHaikiRate  = 0;
        xCalory     = 0;
    }else{  
        xSuryo      = $("#txtTMF310Layer" + xParamNm + "RecipeSuryo" + xIdx).val() -0;
        xTanka      = $("#hidTMF310Layer" + xParamNm + "RecipeTanka" + xIdx).val() -0;
        xHaikiRate  = $("#hidTMF310Layer" + xParamNm + "RecipeHaikiRate" + xIdx).val() -0;
        xCalory     = $("#hidTMF310Layer" + xParamNm + "RecipeCalory" + xIdx).val() -0;
    }
    var xKingaku   = (xHaikiRate == 100) ? 0 : xSuryo * xTanka * 100 / (100 - (xHaikiRate == 100 ? 0 : xHaikiRate));
    var xSumCalory = xSuryo * xCalory;
    
    var xKingakuMarume   = csRoundNumber(xKingaku * 100, 1, 1)/100;
    var xSumCaloryMarume = csRoundNumber(xSumCalory * 100, 1, 1)/100;
    
    $("#spanTMF310Layer" + xParamNm + "RecipeKingaku" + xIdx).html(cfChgNumToStr(xKingakuMarume.toFixed(2)));
    $("#spanTMF310Layer" + xParamNm + "RecipeSumCalory" + xIdx).html(cfChgNumToStr(xSumCaloryMarume.toFixed(2)));
    if(xSuryo==''){
        $("#hidTMF310Layer" + xParamNm + "RecipeKingaku" + xIdx).val('');
        $("#hidTMF310Layer" + xParamNm + "RecipeSumCalory" + xIdx).val('');
    }else{
        $("#hidTMF310Layer" + xParamNm + "RecipeKingaku" + xIdx).val(xKingaku);
        $("#hidTMF310Layer" + xParamNm + "RecipeSumCalory" + xIdx).val(xSumCalory);
    }
    asTMF310LayerMathTotalKingaku(vNewOldKbn,vFirstSecondKbn);
}
<%
'************************************************************************
'*  JS関数名    : asTMF310LayerMathTotalKingaku
'*  機能概要    : 合計金額を計算（ｶﾛﾘｰ計算も）
'*  引数        : vNewOldKbn : 共通、新区分 0:共通 2:新
'*              : vFirstSecondKbn : 第一、第二区分(例:第一 業態/店舗 第二 業態など) 1:第一 2:第二
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerMathTotalKingaku(vNewOldKbn,vFirstSecondKbn){

    var xNewOldDisp
    var xParamNm
    var xTorokuryoGenka

    if(vNewOldKbn == 0 ){
        xNewOldDisp = "Common";
    }else{
        xNewOldDisp = "New";
    }
    
    if(vFirstSecondKbn == 1){
        xParamNm = xNewOldDisp + "First";
    }else{
        xParamNm = xNewOldDisp + "Second";
    }
    
    var xRecipeAddKaisu = $("#hidTMF310Layer" + xParamNm + "RecipeAddKaisu").val() -0;
    var xIdx
    var xTotalKingaku = 0
    var xTotalCalory  = 0;
    var xTempKingaku  = 0;
    var xTempCalory   = 0;
    for ( var xIdx = 0; xIdx < xRecipeAddKaisu; xIdx++ ){
        if($("#hidTMF310Layer" + xParamNm + "RecipeDelFlg" + xIdx).val() -0 == 0){
            xTempKingaku = $("#hidTMF310Layer" + xParamNm + "RecipeKingaku" + xIdx).val() -0;
            xTempCalory  = $("#hidTMF310Layer" + xParamNm + "RecipeSumCalory" + xIdx).val() -0;
            xTotalKingaku = xTotalKingaku + xTempKingaku;
            xTotalCalory = xTotalCalory + xTempCalory;
        }
    }
    
    xTotalKingaku = (csRoundNumber(xTotalKingaku * 100, 1, 1)/100);
    xTotalCalory  = (csRoundNumber(xTotalCalory * 100, 1, 1)/100);
    
    $("#spanTMF310Layer" + xParamNm + "RecipeTotalKingaku").html(cfChgNumToStr(xTotalKingaku.toFixed(2)));
    $("#idTMF310Layer" + xParamNm + "RecipeTotalKingaku").val(xTotalKingaku);
    $("#spanTMF310Layer" + xParamNm + "RecipeTotalCalory").html(cfChgNumToStr(xTotalCalory.toFixed(2)));
    $("#idTMF310Layer" + xParamNm + "RecipeTotalCalory").val(xTotalCalory);

    if(vFirstSecondKbn == 1){
        if($("#hidTMF310LayerMenuPhase").val() -0 == 1){
        //半製品レシピの場合、登録量部計算
            var xTorokuryo = 1;
            xTorokuryoGenka = '';
            
            if($("#hidTMF310Layer" + xNewOldDisp + "RecipeTorokuryo").val()!=''){
                $("#hidTMF310Layer" + xNewOldDisp + "RecipeTorokuryo").val() == 0;
            }
            if (afTMF310LayerNumCheck(document.frmRecipeSettei.elements["hidTMF310Layer" + xNewOldDisp + "RecipeTorokuryo"], 6, 3)==false){
                xTorokuryo = 0;
            }else{
                xTorokuryo = $("#hidTMF310Layer" + xNewOldDisp + "RecipeTorokuryo").val() -0;
            }
            if(xTorokuryo == 0){
                xTorokuryoGenka = 0;
            }else{
                xTorokuryoGenka = csRoundNumber(((xTotalKingaku -0) / (xTorokuryo -0)) * 100, 1, 1)/100;
            }

            $("#spanTMF310Layer" + xNewOldDisp + "RecipeTorokuryoGenka").html(cfChgNumToStr(xTorokuryoGenka.toFixed(2)));
        }
    }
}

<%
'************************************************************************
'*  JS関数名    : afTMF310LayerNumCheck
'*  機能概要    : 数値ﾁｪｯｸ
'*  引数        : vObject     : チェック項目
'*              : vKeta       : 整数桁数
'*              : vSyosuKeta  : 小数桁数
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
function afTMF310LayerNumCheck(vObject , vKeta, vSyosuKeta){
    
    //入力が無い場合、0をｾｯﾄ
    if (vObject.value == ''){vObject.value = 0;}
    //全角→半角へ
    csFuncToHankaku(vObject);
    //ｶﾝﾏ編集からｶﾝﾏをはずす
    if (cfChgStrToNum(vObject.value)==null){
        alert("正しい数値を入力してください。");
        vObject.value = 0;
        if(vObject.disabled == false){
            vObject.focus();
        }
        return false;
    }
    vObject.value = cfChgStrToNum(vObject.value);
    //数値ﾁｪｯｸ
    if (csFuncIsNumeric2(vObject , vKeta , vSyosuKeta)==false){
        vObject.value = 0;
        return false;
    }
    //正数ﾁｪｯｸ
    if (afTMF310LayerPluschk(vObject)==false){
        vObject.value = 0;
        return false;
    }
    
    return true;
}

<%
'************************************************************************
'*  JS関数名    : afTMF310LayerPluschk
'*  機能概要    : ﾏｲﾅｽﾁｪｯｸ
'*  引数        : vObject     : チェック項目
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
function afTMF310LayerPluschk(vObject){

    if(vObject.value < 0){
        alert("0以上を入力して下さい。");
        vObject.value = 0;
        if(vObject.disabled == false){
            vObject.focus();
        }
        return false;
    }
    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asTMF310LayerChangeMenuHedderDisplay
'*  機能概要    : ﾒﾆｭｰﾍｯﾀﾞｰ開閉ﾎﾞﾀﾝｸﾘｯｸ処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerChangeMenuHedderDisplay(){
    if (document.getElementById('divTMF310LayerMenuInfo').style.display == 'none'){
        //表示させる
        asTMF310LayerSetHedderDisplay(1);
    }else{
        //非表示にする
        asTMF310LayerSetHedderDisplay(0);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asTMF310LayerChangeCommonRecipeHedderDisplay
'*  機能概要    : 共通ﾚｼﾋﾟﾍｯﾀﾞｰ開閉ﾎﾞﾀﾝｸﾘｯｸ処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerChangeCommonRecipeHedderDisplay(){
    if (document.getElementById('divTMF310LayerCommonRecipe').style.display == 'none'){
        //表示させる
        asTMF310LayerSetHedderDisplay(3);
    }else{
        //非表示にする
        asTMF310LayerSetHedderDisplay(2);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asTMF310LayerChangeNewRecipeHedderDisplay
'*  機能概要    : 新ﾚｼﾋﾟﾍｯﾀﾞｰ開閉ﾎﾞﾀﾝｸﾘｯｸ処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerChangeNewRecipeHedderDisplay(){
    if (document.getElementById('divTMF310LayerNewRecipe').style.display == 'none'){
        //表示させる
        asTMF310LayerSetHedderDisplay(5);
    }else{
        //非表示にする
        asTMF310LayerSetHedderDisplay(4);
    }
}
<%'
'************************************************************************
'*  JS関数名    : asTMF310LayerSetHedderDisplay
'*  機能概要    : 明細部ﾒｯﾀﾞｰ表示･非表示切替
'*  引数        : vFlg : ﾍｯﾀﾞ表示ﾌﾗｸﾞ
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerSetHedderDisplay(vFlg){
    switch(vFlg){
        case 0:
            $("#divTMF310LayerMenuInfo").hide();
            //画像はOPENの画像に
            $("#idTMF310LayerMenuHeader").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
            break;
        case 1:
            $("#divTMF310LayerMenuInfo").show();
            //画像はOPENの画像に
            $("#idTMF310LayerMenuHeader").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
            break;
        case 2:
            $("#divTMF310LayerCommonRecipe").hide();
            //画像はOPENの画像に
            $("#idTMF310LayerCommonRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
            break;
        case 3:
            $("#divTMF310LayerCommonRecipe").show();
            //画像はOPENの画像に
            $("#idTMF310LayerCommonRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
            break;
        case 4:
            $("#divTMF310LayerNewRecipe").hide();
            //画像はOPENの画像に
            $("#idTMF310LayerNewRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MAXIMIZE_BLACK%>");
            break;
        case 5:
            $("#divTMF310LayerNewRecipe").show();
            //画像はOPENの画像に
            $("#idTMF310LayerNewRecipeHeader").attr("src","<%=G_CON_IMG_BTN_MINIMIZE_BLACK%>");
            break;
    }
}

<%
'************************************************************************
'*  JS関数名    : afTMF310LayerGetYoubiRecipeSetteiDisp
'*  機能概要    : 対象日曜日名表示
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afTMF310LayerGetYoubiRecipeSetteiDisp(){

    <% csGetDayname "document.frmRecipeSettei.selTMF310LayerNewStartYear", _
    "document.frmRecipeSettei.selTMF310LayerNewStartMonth", _
    "document.frmRecipeSettei.selTMF310LayerNewStartDay","YoubiTMF310LayerRecipeSettei" %>
    }

<%
'************************************************************************
'*  JS関数名    : asRecipeDispChangeSetteiTani
'*  機能概要    : レシピ設定画面 設定単位変更時
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerRecipeDispChangeSetteiTani() {
    //設定単位に因る First画面 Second画面の表示入替
    if (document.getElementById("divTMF310LayerCommonSecondRecipe").style.display == "none") {
        $("#divTMF310LayerCommonFirstRecipe").css("display", "none");
        $("#divTMF310LayerCommonSecondRecipe").css("display", "block");
        $("#divTMF310LayerNewFirstRecipe").css("display", "none");
        $("#divTMF310LayerNewSecondRecipe").css("display", "block");
        $("#hidTMF310LayerActiveFirstSecondKbn").val(2);
        
        //その他共通食材
        $("#tblTMF310LayerCommonFirstReceiptOtherShokuzai").css("display", "none");
        $("#tblTMF310LayerCommonSecondReceiptOtherShokuzai").css("display", "block");
        $("#imgTMF310LayerCommonFirstReceiptAddRow").css("display", "none");
        $("#imgTMF310LayerCommonSecondReceiptAddRow").css("display", "block");

        //その他新食材
        $("#tblTMF310LayerNewFirstReceiptOtherShokuzai").css("display", "none");
        $("#tblTMF310LayerNewSecondReceiptOtherShokuzai").css("display", "block");
        $("#imgTMF310LayerNewFirstReceiptAddRow").css("display", "none");
        $("#imgTMF310LayerNewSecondReceiptAddRow").css("display", "block");
    }else{
        $("#divTMF310LayerCommonFirstRecipe").css("display", "block");
        $("#divTMF310LayerCommonSecondRecipe").css("display", "none");
        $("#divTMF310LayerNewFirstRecipe").css("display", "block");
        $("#divTMF310LayerNewSecondRecipe").css("display", "none");
        $("#hidTMF310LayerActiveFirstSecondKbn").val(1);
        
        //その他共通食材
        $("#tblTMF310LayerCommonFirstReceiptOtherShokuzai").css("display", "block");
        $("#tblTMF310LayerCommonSecondReceiptOtherShokuzai").css("display", "none");
        $("#imgTMF310LayerCommonFirstReceiptAddRow").css("display", "block");
        $("#imgTMF310LayerCommonSecondReceiptAddRow").css("display", "none");

        //その他新食材
        $("#tblTMF310LayerNewFirstReceiptOtherShokuzai").css("display", "block");
        $("#tblTMF310LayerNewSecondReceiptOtherShokuzai").css("display", "none");
        $("#imgTMF310LayerNewFirstReceiptAddRow").css("display", "block");
        $("#imgTMF310LayerNewSecondReceiptAddRow").css("display", "none");
    }
    //参照設定
    if($("#hidTMF310LayerMenuSiyoFlg").val()==<%=P_CON_TMF310_LAYER_GYOTAIMENU%>){
        //業態メニュー
        if($("#hidTMF310LayerActiveRecipeTani").val()==<%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAI%>){
            //業態/店舗設定の場合
            $("#hidTMF310LayerActiveRecipeTani").val(<%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO%>);
            if($("#hidTMF310LayerDefRecipeTani").val() == <%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAI%>){
                $("#divTMF310LayerChkMenuGenkaKoshinFlg").css("display", "none");
            }
        }else{
            //業態設定の場合
            $("#hidTMF310LayerActiveRecipeTani").val(<%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAI%>);
            if($("#hidTMF310LayerDefRecipeTani").val() == <%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAI%>){
                $("#divTMF310LayerChkMenuGenkaKoshinFlg").css("display", "block");
            }
        }
    }else{
        //店舗メニュー
        if($("#hidTMF310LayerActiveRecipeTani").val()==<%=P_CON_TMF310_LAYER_RECIPEKBN_TENPO%>){
            //店舗設定の場合
            $("#hidTMF310LayerActiveRecipeTani").val(<%=P_CON_TMF310_LAYER_RECIPEKBN_GYOTAITENPO%>);
            $(".referenceClass").addClass("nodisp");
        }else{
            //業態/店舗設定の場合
            $("#hidTMF310LayerActiveRecipeTani").val(<%=P_CON_TMF310_LAYER_RECIPEKBN_TENPO%>);
            $(".referenceClass").removeClass("nodisp");
        }
    }
}

<%
'************************************************************************
'*  JS関数名    : asOpenSyokuzaiSubWin
'*  機能概要    : 食材検索ウィンドウ起動
'*  引数        : vNewOldKbn            : 共通、新区分 0:共通 2:新
'*              : vActiveFirstSecondKbn : アクティブ状態の第一、第二区分(例:第一 業態/店舗 第二 業態など) 1:第一 2:第二
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : RRev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
//企業食材検索ｳｨﾝﾄﾞｳオープン
function asTMF310LayerOpenSyokuzaiSubWin(vNewOldKbn,vActiveFirstSecondKbn){
    asTMF310LayerWindowClose();
    
    var url 
    url = '../../../food/tm/common/tmf310RecipeLayer_shokuzai_pop.asp'
    url = url + '?hidPhase=1';
    url = url + '&hidLogName=<%=agstrLogName%>';
    url = url + '&hidHyojiKbn=<%=P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_RECIPE%>';
    url = url + '&hidSelKigyoCd= ' + $("#hidTMF310LayerSelKigyoCd").val()
    url = url + '&hidSelGyotaiCd= ' + $("#hidTMF310LayerSelGyotaiCd").val()
    url = url + '&hidSelTenpoCd= ' + $("#hidTMF310LayerSelTenpoCd").val()
    url = url + '&hidNewOldKbn=' + vNewOldKbn;
    url = url + '&hidFirstSecondKbn=' + vActiveFirstSecondKbn
    url = url + '&hidMenuSiyoFlg=' + $("#hidTMF310LayerMenuSiyoFlg").val()
    url = url + '&hidTaisyobi=' + $("#hidTMF310LayerTaisyobi").val()
    url = url + '&selKensu=' + $("#selTMF310LayerMenuMeisai_DisplayCount").val();
    url = url + '&hidStrSyoriTime=' + $("#hidTMF310LayerStrSyoriTime").val();
    url = url + '&hidDebugMode=' + $("#hidTMF310LayerDebugMode").val();
    url = url + '&hidZeiHyojiKbn=' + $("#hidZeiHyojiKbn").val();
    url = url + '&hidNewReserveDay=' + $("#selTMF310LayerNewStartYear").val() + "/" + $("#selTMF310LayerNewStartMonth").val() + "/" + $("#selTMF310LayerNewStartDay").val();

    var option

    option = 'width=830,height=650,'
    option = option + 'toolbar=no,menubar=no,scrollbar=yes,'
    option = option + 'status=no,location=no,resizable=yes'

    subTMF310LayerWin = window.open(url,'subWindow',option)
    subTMF310LayerWin.focus();
}
<%
'************************************************************************
'*  JS関数名    : asTMF310LayerDelSyokuzai
'*  機能概要    : レシピ食材表示を削除
'*  引数        : vIdx            : 削除行
'*              : vNewOldKbn      : 共通、新区分 0:共通 2:新
'*              : vFirstSecondKbn : 第一、第二区分(例:第一 業態/店舗 第二 業態など) 1:第一 2:第二
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerDelSyokuzai(vIdx,vNewOldKbn,vFirstSecondKbn){

    var xNewOldDisp
    var xParamNm

    if(vNewOldKbn == 0 ){
        xNewOldDisp = "Common";
    }else{
        xNewOldDisp = "New";
    }
    
    if(vFirstSecondKbn == 1){
        xParamNm = xNewOldDisp + "First";
    }else{
        xParamNm = xNewOldDisp + "Second";
    }
    $("#divTMF310Layer" + xParamNm + "RecipeData" + vIdx).hide();
    $("#divTMF310Layer" + xParamNm + "RecipeData" + vIdx).html("");
    $("#hidTMF310Layer" + xParamNm + "RecipeDelFlg" + vIdx).val(1);
    
    $('#hidTMF310LayerInputMeisaiModify').val('true');
    
    asTMF310LayerMathTotalKingaku(vNewOldKbn,vFirstSecondKbn);
}

<%
'************************************************************************
'*  JS関数名    : asRecipeSyokuzaiAllDelete
'*  機能概要    : レシピ食材表示を全削除
'*              : vNewOldKbn      : 共通、新区分 0:共通 2:新
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerRecipeSyokuzaiAllDelete(vNewOldKbn){
    var xFirstSecondKbn
    var xNewOldDisp
    var xParamNm

    if(vNewOldKbn == 0 ){
        xNewOldDisp = "Common";
    }else{
        xNewOldDisp = "New";
    }


    if($("#hidTMF310LayerDefRecipeTani").val()==$("#hidTMF310LayerActiveRecipeTani").val()){
        xFirstSecondKbn=1;
        xParamNm = xNewOldDisp + "First";
    }else{
        xFirstSecondKbn=2;
        xParamNm = xNewOldDisp + "Second";
    }
    var xSu
    var xIdx
    xSu = $("#hidTMF310Layer" + xParamNm + "RecipeAddKaisu").val();
    
    for ( var xIdx = 0; xIdx < xSu; xIdx++ ){
        $("#divTMF310Layer" + xParamNm + "RecipeData" + xIdx).hide();
        $("#divTMF310Layer" + xParamNm + "RecipeData" + xIdx).html("");
        $("#hidTMF310Layer" + xParamNm + "RecipeDelFlg" + xIdx).val(1);
    }
    
    $('#hidTMF310LayerInputMeisaiModify').val('true');
    
    asTMF310LayerMathTotalKingaku(vNewOldKbn,xFirstSecondKbn);
}

<%
'************************************************************************
'*  JS関数名    : asTMF310LayerTanituSearchSyokuzai
'*  機能概要    : 単一食材検索 レシピ設定画面(ajax)
'*  引数        : vNewOldKbn      : 共通、新区分 0:共通 2:新
'*              : vFirstSecondKbn : 第一、第二区分(例:第一 業態/店舗 第二 業態など) 1:第一 2:第二
'*              : vSyokuzaiCd     : 食材コード
'*              : vNewReserveDay  : 新予約日
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 Enter連打対策機能の改善 by 吉村
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asTMF310LayerTanituSearchSyokuzai(vNewOldKbn, vFirstSecondKbn, vSyokuzaiCd, vNewReserveDay){
    $("#hidTMF310LayerHyojiKbn" ).val(<%=P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_RECIPE%>);
    // ajaxWait画像を表示
    afAjaxWaitShow()
    var xDataMap =
            { hidPhase                      : <%=P_CON_TMF310_LAYER_SYOKUZAI_POP_MODE_TANITU_SEARCH%>
            , hidLogName                    : "<%=agstrLogName%>"
            , hidHyojiKbn                   : <%=P_CON_TMF310_LAYER_SYOKUZAI_POP_HYOJIKBN_RECIPE%>
            , hidSelKigyoCd                 : $("#hidTMF310LayerSelKigyoCd" ).val()
            , hidSelGyotaiCd                : $("#hidTMF310LayerSelGyotaiCd" ).val()
            , hidSelTenpoCd                 : $("#hidTMF310LayerSelTenpoCd" ).val()
            , hidNewOldKbn                  : vNewOldKbn
            , hidFirstSecondKbn             : vFirstSecondKbn
            , hidMenuSiyoFlg                : $("#hidTMF310LayerMenuSiyoFlg" ).val()
            , hidTaisyobi                   : $("#hidTMF310LayerTaisyobi" ).val()
            , hidEditSyokuzaiCd             : vSyokuzaiCd
            , hidMenuPhase                  : $("#hidTMF310LayerMenuPhase" ).val()
            , hidHanseihinRecipeTani        : $("#hidTMF310LayerHanseihinRecipeTani" ).val()
            , hidGyotaiTenpoTransitionFlg   : $("#hidTMF310LayerGyotaiTenpoTransitionFlg").val()
            , hidDebugMode                  : $("#hidTMF310LayerDebugMode").val()
            , hidZeiHyojiKbn                : $("#hidZeiHyojiKbn").val()
            , hidNewReserveDay              : vNewReserveDay
            }

    csAspitLoad({
        selector   : "#divTMF310LayerTanituSyokuzaiSearch"
        ,name       : "asTMF310LayerTanituSearchSyokuzai"
        ,url        : "../../../food/tm/common/tmf310RecipeLayer_shokuzai_search_ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理            
            switch (responseText) {
                case 'err': // エラー
                    asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("<%= MSG_ERR001%>");
                    break;
                case 'data_none':   // 検索データ無し
                    alert("入力した食材は存在しません。\n検索ボタンを押して再度食材検索を行ってください。");
                    break;
                default:    // 正常終了
                    break;
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            // ajaxエラー
            asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage("<%= MSG_ERR001%>");
            <%If agblnDebugMode Then%>
            // エラー内容をHTML表示
            $("#divTMF310LayerTanituSyokuzaiSearch").html(responseText);
            $("#divTMF310LayerTanituSyokuzaiSearch").show();
            <%End If%>
        }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            // ajaxWait画面非表示化
            afAjaxWaitHide();
            <%'１秒後に検索中フラグをクリアする（※このajax処理の後にもさらにajax処理が続くためとりあえずの対応）'%>
            setTimeout(function() {apblnTMF310LayerEditSearchSyokuzaiCtrlFlg = false;}, 1000);
        }
    });
}

<%
'************************************************************************
'*  JS関数名    : asTMF310LayerCommonRecipeCopy
'*  機能概要    : 共通レシピをコピーして新レシピに反映
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerCommonRecipeCopy(){

    var xFirstSecondKbn = $("#hidTMF310LayerActiveFirstSecondKbn").val()
    var xFirstSecondNm
    
    if(xFirstSecondKbn == 1){
        xFirstSecondNm = "First";
    }else{
        xFirstSecondNm = "Second";
    }
    
    var xKaisu = $("#hidTMF310LayerCommon" + xFirstSecondNm + "RecipeAddKaisu").val() -0;   
    var xHtml = "";
    
    $("#divTMF310LayerNew" + xFirstSecondNm + "RecipeMeisai").html(xHtml);

    var xParamNm = "New" + xFirstSecondNm;
    var xAddHtml = "";
    var xCount = 0;

    for ( var xIdx = 0; xIdx < xKaisu; xIdx++ ){
        if(($("#hidTMF310LayerCommon" + xFirstSecondNm + "RecipeDelFlg" + xIdx).val() == 0)&&($("#hidTMF310LayerCommon" + xFirstSecondNm + "RecipeSyokuzaiDelFlg" + xIdx).val() != 1)){
            //選択食材行追加
            xAddHtml = xAddHtml + asTMF310LayerAddSyokuzaiRow(1,1,2,xFirstSecondKbn,xIdx,xParamNm,xIdx);
        }
        xCount = xCount + 1;
    }
    
    $("#hidTMF310LayerNew" + xFirstSecondNm + "RecipeAddKaisu").val(xCount);
    
    $("#divTMF310Layer" + xParamNm + "RecipeMeisai").html(xAddHtml);
    
    if($("#hidTMF310LayerMenuPhase").val() -0 == <%=P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN%>){
        //半製品レシピの場合、レシピ登録量も複写
        $("#hidTMF310LayerNewRecipeTorokuryo").val($("#hidTMF310LayerCommonRecipeTorokuryo").val());
    }
    
    $('#hidTMF310LayerInputMeisaiModify').val('true');
    
    for ( var xIdx = 0; xIdx < xKaisu; xIdx++ ){
        asTMF310LayerMathKingaku(xIdx, 2, xFirstSecondKbn);
    }

    //その他食材複写
    //その他新食材・全行削除
    var xRowNum = 0;
    asTMF310LayerdeleteAllRow(xFirstSecondKbn);
    for ( var xIdx = 0; xIdx < $("#hidTMF310LayerCommon" + xFirstSecondNm + "OtherShokuzaiNumber").val(); xIdx++ ){
        //削除されていない行を抽出
        if ($("#hidTMF310LayerCommon" + xFirstSecondNm + "ReceiptDeleteFlg_" + xIdx).val() == 0){
            //その他新食材に行追加
            asTMF310LayerAddRow("tblTMF310LayerNew" + xFirstSecondNm + "ReceiptOtherShokuzai", <%cwStr(P_CON_TMF310_LAYER_RECIPE_NEW)%>, xFirstSecondKbn);

            //追加行数取得
            xRowNum = $("#hidTMF310LayerNew" + xFirstSecondNm + "OtherShokuzaiNumber").val() - 1;

            //複写処理
            $("#idTMF310LayerNew" + xFirstSecondNm + "OtherShokuzaiName_" + xRowNum).val($("#idTMF310LayerCommon" + xFirstSecondNm + "OtherShokuzaiName_" + xIdx).val())
            $("#idTMF310LayerNew" + xFirstSecondNm + "OtherShokuzaiUseCount_" + xRowNum).val($("#idTMF310LayerCommon" + xFirstSecondNm + "OtherShokuzaiUseCount_" + xIdx).val())
            $("#idTMF310LayerNew" + xFirstSecondNm + "OtherShokuzaiTani_" + xRowNum).val($("#idTMF310LayerCommon" + xFirstSecondNm + "OtherShokuzaiTani_" + xIdx).val())

        }
    }
}
<%
'************************************************************************
'*  JS関数名    : asTMF310LayerEditSyokuzaiKeyPress
'*  機能概要    : 単一食材検索入力部Enter押下時処理
'*  引数        : vcode           : 押下ボタンコード（13がEnterキー押下）
'*              : vNewOldKbn      : 共通、新区分 0:共通 2:新
'*              : vFirstSecondKbn : 第一、第二区分(例:第一 業態/店舗 第二 業態など) 1:第一 2:第二
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'*              : Rev 17.1.11 Enter連打対策機能の改善 by 吉村
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'************************************************************************
%>
function asTMF310LayerEditSyokuzaiKeyPress(vcode,vNewOldKbn,vFirstSecondKbn){

    if(13 == vcode) {
        if (apblnTMF310LayerEditSearchSyokuzaiCtrlFlg) {
            <%'処理中'%>
            return;
        }
        apblnTMF310LayerEditSearchSyokuzaiCtrlFlg = true;
        if (!afTMF310LayerChkEditSyokuzaiCd(vNewOldKbn,vFirstSecondKbn)) {
            apblnTMF310LayerEditSearchSyokuzaiCtrlFlg = false;
            return;
        };
        
        var xNewOldDisp = (vNewOldKbn == 0 ? "Common" : "New");
        var xParamNm = xNewOldDisp + (vFirstSecondKbn == 1 ? "First" : "Second");
        var xSyokuzaiCd = $("#hidTMF310Layer" + xParamNm + "SearchSyokuzaiCd").val();
        <%'半製品の場合は、自半製品をレシピ設定できないようにする'%>
        <% If apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_HANSEIHIN Then %>
        if($("#hidTMF310LayerSelMenuCd" ).val() == xSyokuzaiCd){
            alert("レシピ設定を行う半製品を\n食材としてレシピに設定することはできません。");
            apblnTMF310LayerEditSearchSyokuzaiCtrlFlg = false;
            return;
        }
        <% End If %>

        let xNewReserveDay = $("#selTMF310LayerNewStartYear").val() + "/" + $("#selTMF310LayerNewStartMonth").val() + "/" + $("#selTMF310LayerNewStartDay").val();
        <%'単一食材検索呼び出し（※完了時に「apblnTMF310LayerEditSearchSyokuzaiCtrlFlg = false」）'%>
        asTMF310LayerTanituSearchSyokuzai(vNewOldKbn, vFirstSecondKbn, xSyokuzaiCd, xNewReserveDay)
    }
}   
<%
'************************************************************************
'*  JS関数名    : afTMF310LayerChkEditSyokuzaiCd
'*  機能概要    : 食材コード入力チェック
'*  引数        : vNewOldKbn      : 共通、新区分 0:共通 2:新
'*              : vFirstSecondKbn : 第一、第二区分(例:第一 業態/店舗 第二 業態など) 1:第一 2:第二
'*  戻り値      : true: ＯＫ、false:ＮＧ
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afTMF310LayerChkEditSyokuzaiCd(vNewOldKbn,vFirstSecondKbn){
    
    var xNewOldDisp
    var xParamNm

    if(vNewOldKbn == 0 ){
        xNewOldDisp = "Common";
    }else{
        xNewOldDisp = "New";
    }
    
    if(vFirstSecondKbn == 1){
        xParamNm = xNewOldDisp + "First";
    }else{
        xParamNm = xNewOldDisp + "Second";
    }
    

    //食材コード入力部空文字の場合処理終了
    if($("#hidTMF310Layer" + xParamNm + "SearchSyokuzaiCd").val() == ''){
        return false;
    }
    
    //食材コード文字チェック
    cfValidateSQL_ById("hidTMF310Layer" + xParamNm + "SearchSyokuzaiCd");
    cfConvertToHankaku_ById("hidTMF310Layer" + xParamNm + "SearchSyokuzaiCd");
    if (!cfValidateHankakuLength_ById("hidTMF310Layer" + xParamNm + "SearchSyokuzaiCd", 14)) {
        return false;
    }
    
    //食材コード入力済みチェック
    
    var xKaisu = ($("#hidTMF310Layer" + xParamNm + "RecipeAddKaisu").val() -0);
    var xSelZumiSyokuzaiCdComma = "";
    
    for ( var xIdx = 0; xIdx < xKaisu; xIdx++ ){
        if($("#hidTMF310Layer" + xParamNm + "SearchSyokuzaiCd").val() == $("#hidTMF310Layer" + xParamNm + "RecipeSyokuzaiCd" + xIdx).val()){
            alert("すでに設定されています。");
            return false;
        }
    }
    
    return true;
}
<%'
'************************************************************************
'*  JS関数名    : asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage
'*  機能概要    : メッセージ表示
'*  引数        : message : メッセージ内容
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerRecipeSetteiLayer_ShowDisplayMessage(message){
    $("#divTMF310LayerMenuRecipeMeisai").html('');
    $("#idTMF310LayerRacipeSetteiLayer_DisplayMessage").html(message);
    $("#divTMF310LayerRacipeSetteiLayer_DisplayMessage").show();
}

<%
'************************************************************************
'*  JS関数名    : afTMF310LayerChkNewKaisibi
'*  機能概要    : 新開始日チェック
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afTMF310LayerChkNewKaisibi(){
    var xNewKaisibiYear;
    var xNewKaisibi;
    //新開始日 年入力チェック
    xNewKaisibiYear = $("#selTMF310LayerNewStartYear").val();
    if(xNewKaisibiYear == ''){
        alert("新開始日を入力して下さい。");
        $("#selTMF310LayerNewStartYear").get()[0].focus();
        return false;
    }
    //全角→半角へ
    csFuncToHankaku($("#selTMF310LayerNewStartYear").get()[0]);
    //数値ﾁｪｯｸ
    if (csFuncIsNumeric2($("#selTMF310LayerNewStartYear").get()[0] , 4 , 0)==false){
        $("#selTMF310LayerNewStartYear").get()[0].focus();
        return false;
    }
    
    
    <%if apTMF310LayerintRecipePhase = P_CON_TMF310_LAYER_SHORI_MODE_MENU then%>
        //新開始日 年セット
        xNewKaisibi = $("#selTMF310LayerNewStartYear").val();
    //新開始日 月のフォーマット
    if ($("#selTMF310LayerNewStartMonth").val().length == 1){
        xNewKaisibi = xNewKaisibi + "0" + $("#selTMF310LayerNewStartMonth").val();
    }else{
        xNewKaisibi = "" + xNewKaisibi + $("#selTMF310LayerNewStartMonth").val();
    }
    //新開始日 日のフォーマット
    if ($("#selTMF310LayerNewStartDay").val().length == 1){
        xNewKaisibi = xNewKaisibi + "0" + $("#selTMF310LayerNewStartDay").val();
    }else{
        xNewKaisibi = "" + xNewKaisibi + $("#selTMF310LayerNewStartDay").val();
    }
    
    //システム日付より180日間チェック
    if (eval(xNewKaisibi) > eval($("#hidTMF310LayerYoyakubiEndDay").val())){
        alert("新開始日はシステム日付から１８０日の間で設定して下さい。");
        $("#selTMF310LayerNewStartYear").get()[0].focus();
        return false;
    }
    //予約日チェック
    if (eval(xNewKaisibi) <= eval($("#hidTMF310LayerKaisibi").val())){
        alert("新開始日にメニューの予約日以前の日付が設定されています。");
        $("#selTMF310LayerNewStartYear").get()[0].focus();
        return false;
    }
    //終了日チェック
    if (eval(xNewKaisibi) > eval($("#hidTMF310LayerSyuryobi").val())){
        alert("新開始日にメニューの終了日以降の日付が設定されています。");
        $("#selTMF310LayerNewStartYear").get()[0].focus();
        return false;
    }
    <%end if%>
}

var subTMF310LayerWin;
<%
'************************************************************************
'*  JS関数名    : asTMF310LayerWindowClose
'*  機能概要    : 食材検索ウィンドウ閉じる
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerWindowClose()
{
    if (subTMF310LayerWin!=null){
        subTMF310LayerWin.close();
    }
}
<%
'************************************************************************
'*  JS関数名    : asTMF310LayerOnclickCalender
'*  機能概要    : カレンダークリック時イベント
'*  引数        : vStartYear  : 指定範囲日付(始まりの年)
'*              : vEndYear    : 指定範囲日付(終わりの年)
'*              : vTop        : Topからの表示位置
'*              : vLeft       : Leftからの表示位置
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerOnclickCalender(vStartYear, vEndYear, vTop, vLeft) {
    csSetCalender('selTMF310LayerNewStartYear','selTMF310LayerNewStartMonth','selTMF310LayerNewStartDay','新開始日','',afTMF310LayerGetYoubiRecipeSetteiDisp,vStartYear, vEndYear,vTop, vLeft);csSetPopupSizeSecond();
}

<%
'************************************************************************
'*  JS関数名    : asTMF310LayerConvertStrHiraKata
'*  機能概要    : ひらがな⇒カタカナ変換
'*  引数        : vstr  : 文字列
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%> 
function asTMF310LayerConvertStrHiraKata(vstr) {
    return vstr.replace(/[ぁ-ん]/g, function(s) {
        return String.fromCharCode(s.charCodeAt(0) + 0x60);
    });
}

<%
'************************************************************************
'*  JS関数名    : asTMF310LayerConvertStrHanZen
'*  機能概要    : 半角ｶﾀｶﾅ⇒全角カタカナ変換
'*  引数        : vstr  : 文字列
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%> 
function asTMF310LayerConvertStrHanZen(vstr) {
    // 変換前
    var xbeforeStr = new Array('ｧ','ｨ','ｩ','ｪ','ｫ','ｬ','ｭ','ｮ','ｯ','ｰ','ｳﾞ','ｶﾞ','ｷﾞ','ｸﾞ','ｹﾞ','ｺﾞ','ｻﾞ','ｼﾞ','ｽﾞ','ｾﾞ','ｿﾞ','ﾀﾞ','ﾁﾞ','ﾂﾞ','ﾃﾞ','ﾄﾞ','ﾊﾞ','ﾋﾞ','ﾌﾞ','ﾍﾞ','ﾎﾞ','ﾊﾟ','ﾋﾟ','ﾌﾟ','ﾍﾟ','ﾎﾟ','ｱ','ｲ','ｳ','ｴ','ｵ','ｶ','ｷ','ｸ','ｹ','ｺ','ｻ','ｼ','ｽ','ｾ','ｿ','ﾀ','ﾁ','ﾂ','ﾃ','ﾄ','ﾅ','ﾆ','ﾇ','ﾈ','ﾉ','ﾊ','ﾋ','ﾌ','ﾍ','ﾎ','ﾏ','ﾐ','ﾑ','ﾒ','ﾓ','ﾔ','ﾕ','ﾖ','ﾗ','ﾘ','ﾙ','ﾚ','ﾛ','ﾜ','ｦ','ﾝ');
    // 変換後
    var xafterStr = new Array('ァ','ィ','ゥ','ェ','ォ','ャ','ュ','ョ','ッ','ー','ヴ','ガ','ギ','グ','ゲ','ゴ','ザ','ジ','ズ','ゼ','ゾ','ダ','ヂ','ヅ','デ','ド','バ','ビ','ブ','ベ','ボ','パ','ピ','プ','ペ','ポ','ア','イ','ウ','エ','オ','カ','キ','ク','ケ','コ','サ','シ','ス','セ','ソ','タ','チ','ツ','テ','ト','ナ','ニ','ヌ','ネ','ノ','ハ','ヒ','フ','ヘ','ホ','マ','ミ','ム','メ','モ','ヤ','ユ','ヨ','ラ','リ','ル','レ','ロ','ワ','ヲ','ン');


    var xfullStr = vstr;
    for(var i = 0; i < xbeforeStr.length; i++) {
        xfullStr = xfullStr.replace(new RegExp(xbeforeStr[i], 'g'), xafterStr[i]);
    }
    return xfullStr;

}
 
<%'
'************************************************************************
'*  JS関数名    : afTMF310LayerShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : xMsg : メッセージ内容
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afTMF310LayerShowMessage(xMsg) {
    $("#spanJyokenMessage").html(xMsg);
    $("#idCommonMessageBlock").show();
    // ajaxWait画像を非表示に
    afAjaxWaitHide();
}

<%
'************************************************************************
'*  JS関数名    : afTMF310LayerShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afTMF310LayerShowLayer(xLayerId) {
    cfOpenPopup(xLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}
<%
'************************************************************************
'*  JS関数名    : afTMF310LayerShowLayerSecond
'*  機能概要    : Secondレイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function afTMF310LayerShowLayerSecond(xLayerId) {
    cfOpenPopupSecond(xLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}



<%
'******
'*----- 内部用関数（その他食材の操作用）
'******
%>
<%
'************************************************************************
'*  JS関数名    : asTMF310LayerAddRow
'*  機能概要    : その他食材の行追加
'*  引数        : vTblName        : 対象テーブル名称
'*              : vNewOldKbn : 共通、新区分 0:共通 2:新
'*              : vFirstSecondKbn : 第一、第二区分(例:第一 業態/店舗 第二 業態など) 1:第一 2:第二
'*  備考        : 無し
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerAddRow(vTblName, vNewOldKbn, vFirstSecondKbn){
    var table = document.getElementById(vTblName);
    var xSelectHtml = $("#hidTMF310LayerMTaniSelectHtml").val();

    var xNewOldDisp
    var xParamNm

    if(vNewOldKbn == 0 ){
        xNewOldDisp = "Common";
    }else{
        xNewOldDisp = "New";
    }
    if(vFirstSecondKbn == 1){
        xParamNm = xNewOldDisp + "First";
    }else{
        xParamNm = xNewOldDisp + "Second";
    }

    //行数ｶｳﾝﾄ
    var rows = table.rows.length; // 行数

    //行追加
    var row = table.insertRow(-1);
    var xRowNum = $("#hidTMF310Layer" + xParamNm + "OtherShokuzaiNumber").val();

    //行ID変更
    row.id='idTMF310Layer' + xParamNm + 'OtherShokuzai_' + xRowNum;
    $("#hidTMF310Layer" + xParamNm + "OtherShokuzaiNumber").val(parseInt(xRowNum) + parseInt(1));

    //列追加
    var cell1 = row.insertCell(-1);
    var cell2 = row.insertCell(-1);
    var cell3 = row.insertCell(-1);
    var cell4 = row.insertCell(-1);
    // ボタン用 HTML
    var xbutton = '<img src="<%cwStr(G_CON_IMG_BTN_SUB_DELETE2)%>" id="imgTMF310Layer' + xParamNm + 'ReceiptDeleteRow_'+ xRowNum + '" class="img_button img_right referenceClass" onclick="asTMF310LayerdeleteRow('+ xRowNum +', '+vNewOldKbn+','+ vFirstSecondKbn+');">\n';
    xbutton = xbutton + '<input type="hidden" id="hidTMF310Layer' + xParamNm + 'ReceiptDeleteFlg_'+ xRowNum + '" value="0" />'

    // セルの内容入力
    cell1.style.width='40%';
    cell2.style.width='10%';
    cell3.style.width='10%';
    cell4.style.width='40%';
    cell1.innerHTML = '<input type="text" style="width:300px;" id="idTMF310Layer' + xParamNm + 'OtherShokuzaiName_'+ xRowNum + '" maxlength="50" />'
    cell2.innerHTML = '<input type="text" style="width:70px;" id="idTMF310Layer' + xParamNm + 'OtherShokuzaiUseCount_'+ xRowNum + '" class="txtNum10" maxlength="10" />'
    cell3.innerHTML = String(xSelectHtml).replace('ForReplaceIdTMF310Layer', 'idTMF310Layer' + xParamNm + 'OtherShokuzaiTani_' + xRowNum); //[M_単位]単位セレクトボックス
    cell4.innerHTML = xbutton;
    
    $('#hidTMF310LayerInputMeisaiModify').val('true');

}

<%
'************************************************************************
'*  JS関数名    : asTMF310LayerdeleteRow
'*  機能概要    : その他食材の行削除
'*  引数        : vNum            :削除行
'*              : vNewOldKbn : 共通、新区分 0:共通 2:新
'*              : vFirstSecondKbn : 第一、第二区分(例:第一 業態/店舗 第二 業態など) 1:第一 2:第二
'*  備考        : 処理は非表示
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerdeleteRow(vNum, vNewOldKbn, vFirstSecondKbn) {

    var xNewOldDisp
    var xParamNm

    if(vNewOldKbn == 0 ){
        xNewOldDisp = "Common";
    }else{
        xNewOldDisp = "New";
    }
    if(vFirstSecondKbn == 1){
        xParamNm = xNewOldDisp + "First";
    }else{
        xParamNm = xNewOldDisp + "Second";
    }

    //行非表示
    $("#idTMF310Layer" + xParamNm + "OtherShokuzai_" + vNum).hide();
    //更新対象にしないため
    $("#idTMF310Layer" + xParamNm + "OtherShokuzaiUseCount_" + vNum).val(0);
    $("#hidTMF310Layer" + xParamNm + "ReceiptDeleteFlg_" + vNum).val(1);

    $('#hidTMF310LayerInputMeisaiModify').val('true');
}

<%
'************************************************************************
'*  JS関数名    : asTMF310LayerdeleteAllRow
'*  機能概要    : その他食材の全行削除
'*  引数        : vFirstSecondKbn : 第一、第二区分(例:第一 業態/店舗 第二 業態など) 1:第一 2:第二
'*  備考        : 処理は非表示
'*  更新履歴    : Rev 17.1.11 新規作成 by 力久
'************************************************************************
%>
function asTMF310LayerdeleteAllRow(vFirstSecondKbn) {
    
    var xParamNm = ""
    if(vFirstSecondKbn == 1){
        xParamNm = "First";
    }else{
        xParamNm = "Second";
    }

    for ( var xIdx = 0; xIdx < $("#hidTMF310LayerNew" + xParamNm + "OtherShokuzaiNumber").val(); xIdx++ ){
        asTMF310LayerdeleteRow(xIdx,<%cwStr(P_CON_TMF310_LAYER_RECIPE_NEW)%>, vFirstSecondKbn);
    }

}


// -->
</script>
<%
    '選択食材行追加関数の読み込み
    Call asTMF310LayerCreateJavascriptHtml_asAddSyokuzaiRow()
end sub
%>
