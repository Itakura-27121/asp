<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : kensaku_js.asp
'*  機能概要    : 検索画面のJavaScript
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*  更新履歴    : Rev 15.6.11 店舗ﾛｸﾞｲﾝ時に発注分類セレクトが動かなくなるバグの修正 by 藤本
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 川上
'*              : Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by 鷺山
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************


Sub asCreateJavascriptHtml_Kensaku()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Kensaku() 
'*  機能概要    : 検索画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
    
    '-----------------------------------------------------------------------------------
    ' 検索画面用Javascript生成VBScriptの呼出
    ' (セレクトボックス・検索レイヤ用JavaScript等、必要な関数を追加・削除してください)
    ' (レイヤで使う検索レイヤもここで定義します)
    '-----------------------------------------------------------------------------------
    If apintFcMode = G_CON_FC_MODE_SEE Or apintFcMode = G_CON_FC_MODE_SER Then
        '企業セレクトを使用・検索レイヤを使用
        Call csIncludeKigyoSelectHeader_Param("lngKigyo", apblnConst_DebugMode)
        Call csIncludeKigyoSearchHeader_Param(False, apblnConst_DebugMode)
    End If
    If Not(apblnIsTenpo) Then
        '店舗セレクト・検索レイヤを使用
        Call csIncludeTenpoSelectHeader_Param("intTenpo", apblnConst_DebugMode)
        Call csIncludeTenpoSearchHeader_Param(True, apblnConst_DebugMode)
    End If
    
    '部門セレクト・検索レイヤを使用
    If( apintBumonListExistFlg = 1 )Then
	    Call csIncludeBumonSelectHeader_Param("intBumon", apblnConst_DebugMode)
	    Call csIncludeBumonSearchHeader_Param(False, apblnConst_DebugMode)
	End If
    
    '発注分類セレクト・検索レイヤを使用
    Call csIncludeHacchuBunrui_tg_SelectHeader_Param("lngHacchuBunrui", apblnConst_DebugMode)
    Call csIncludeHacchuBunrui_tg_SearchHeader_Param(False, apblnConst_DebugMode)
    
    '食材大分類セレクト・検索レイヤを使用
    Call csIncludeShokuzaiDaiBunruiSelectHeader_Param("intDaiBunrui", apblnConst_DebugMode)
    Call csIncludeDaiBunruiSearchHeader_Param(False, apblnConst_DebugMode)
    
    '食材中分類セレクト・検索レイヤを使用
    Call csIncludeShokuzaiChuBunruiSelectHeader_Param("intChuBunrui", apblnConst_DebugMode)
    Call csIncludeChuBunruiSearchHeader_Param(False, apblnConst_DebugMode)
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
var apTanaoroshiDate;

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
    apKensakuParameter.addCookieDef("intDisplayCount");
    apKensakuParameter.addCookieDef("intHyojijun");
    apKensakuParameter.addCookieDef("intShuturyokuTanni");
    apKensakuParameter.addCookieDef("intJittanaHyojiKubun");
    apKensakuParameter.addCookieDef("intJittanaMinyuryokuHyojiKubun");
    apMeisaiParameter = cfCreateParameterObj();
    <%'DateObj取得'%>
    apTanaoroshiDate = cfCreateDateObj("dateTanaoroshiDate", "棚卸実施日", null ,<% cwStr(P_CON_MIN_YEAR) %>,<% cwStr(P_CON_MAX_YEAR) %>);
    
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
            
            <%'検索実行 '%>
            asMeisaiSearch();
            break;
        case "imgBtnSearchLayer":    <%' 『検索条件開閉ボタン』（ボタン） '%>
            asChangeKensakuDisplay();
            break;
        case "imgTanaoroshiDate_Calender":   <%' 『棚卸実施日』（カレンダー） '%>
        	apTanaoroshiDate.showCalendar();
        	break;
        case "imgReset":    <%' 『入力リセット』（ボタン） '%>
            if (confirm(MSG_COMF016)) {
                asInitialize(true);
            }
            break;
        case "imgCmdPreview": <%'プレビューボタン '%>
            <%'入力検索条件を検証する '%>
            if (!afValidateInput()) {
                break;
            }
            <%'帳票表示'%>
            asPreview();
            break;
        case "imgAllDataPdf": <%'全データ出力 '%>
        case "imgSelectDataPdf": <%'選択データ出力 '%>
        case "imgDataPdf":       <%'データ出力%>
            $(window).scrollTop(0);
            <%'帳票表示'%>
            asPreview_MeisaiSearch(this);
            break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });
    
    <%'店舗セレクト変更時 ( 部門-発注分類セレクト連動 ) %>
    $(document).on("change", "#intTenpo", function() {
		asHacchubunruiBumonRendoSetting();
	});
    
    <%'カレンダーの設定 '%>
    $("#dateTanaoroshiDate_Y, #dateTanaoroshiDate_M, #dateTanaoroshiDate_D").change(apTanaoroshiDate.setWeekName);
    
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
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.6.11 店舗ﾛｸﾞｲﾝ時に発注分類セレクトが動かなくなるバグの修正 by 藤本
'************************************************************************
%>
function asInitialize(vResetFlg) {
	var xValue;
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmKensaku.reset();
    }
    <%'クッキー値の適用 '%>
    $("#intDisplayCount").val(csLoadCookie("intDisplayCount", <% cwStr(apintDisplayCount) %>));
    $("input[name=intHyojijun]").val([csLoadCookie("intHyojijun", <% cwStr(apintHyojijun) %>)]);
    <%'出力単位については、企業ログイン(企業単位あり)と店舗ログイン(企業単位なし)で項目が違うため、分岐'%>
    xValue = csLoadCookie("intShuturyokuTanni", <% cwStr(apintShuturyokuTanni) %>)
    <% If apblnIsTenpo Then %>
    	if( csLoadCookie("intShuturyokuTanni", <% cwStr(apintShuturyokuTanni) %>) == <% cwStr(P_CON_SHUTURYOKU_TANNI_KIGYO) %> ){
    	    $("input[name=intShuturyokuTanni]").val([<% cwStr(P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI) %>]);
    	}else{
            $("input[name=intShuturyokuTanni]").val([xValue]);
        }
    <% Else %>
    	$("input[name=intShuturyokuTanni]").val([xValue]);
    <% End If %>
    
    xValue = csLoadCookie("intJittanaHyojiKubun", <% cwStr(apintJittanaHyojiKubun) %>);
    if( xValue != "" ){
    	$("input[name=intJittanaHyojiKubun]").val([xValue]);
    }
    
    xValue = csLoadCookie("intJittanaMinyuryokuHyojiKubun", <% cwStr(apintJittanaMinyuryokuHyojiKubun) %>);
    if( xValue != "" ){
        $("input[name=intJittanaMinyuryokuHyojiKubun]").val([xValue]);
    }
    
    <%'表示制御 '%>
    apTanaoroshiDate.setWeekName();
    asChangeTanaoroshiJisshibi();
    asChangeHyojijun();
    asToggleDivKensaku(true);
    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("img[name=imgCmdSearch]").show();
        $("img[name=imgCmdPreview]").show();
        $("img[name=imgPdfBase]").show();
        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
    
        
    <%'店舗ﾛｸﾞｲﾝ時は、店舗リストが無いので、発注分類リスト初期化イベントを起こす%>
    <% If apblnIsTenpo Then %>
	    asHacchubunruiBumonRendoSetting();
    <% End If %>

    <%'部門セレクト・発注分類セレクトの初期化を行う%>
    <% If( apintBumonListExistFlg = 1 )Then %>
    cfOnReset_intBumon();
    <% End If %>
    cfOnReset_lngHacchuBunrui();

}

<%
'************************************************************************
'*  JS関数名    : afValidateInput
'*  機能概要    : 入力検索条件を検証する
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
%>
function afValidateInput(){    
    <%'棚卸実施日（日付指定）：日付妥当性チェック'%>
    var $xTanaoroshiDateY = $("#dateTanaoroshiDate_Y");
    var $xTanaoroshiDateM = $("#dateTanaoroshiDate_M");
    var $xTanaoroshiDateD = $("#dateTanaoroshiDate_D");
    if ($("#selTanaoroshiDate").val() == "0") {
        if (!cfValidateIsBlank_jQueryObj($xTanaoroshiDateY, "棚卸実施日")) {
            return false;
        }
        if (!cfValidateIsBlank_jQueryObj($xTanaoroshiDateM, "棚卸実施日")) {
            return false;
        }
        if (!cfValidateIsBlank_jQueryObj($xTanaoroshiDateD, "棚卸実施日")) {
            return false;
        }
        if (!cfValidateIsDate_jQueryObj($xTanaoroshiDateY, $xTanaoroshiDateM, $xTanaoroshiDateD)) {
            return false;
        }
    }
    <%'発注分類セレクト：必須チェック(発注分類セレクト活性時の条件下のみ)'%>
    if( $("input[name=intHyojijun]:checked").val() != "<% = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU %>" ){
    	if( $("#input[name=intShuturyokuTanni]:checked").val() != "<% = P_CON_SHUTURYOKU_TANNI_KIGYO %>" ){
    		if( $("#lngHacchuBunrui").val() == null ){
    			alert("<% = Replace(MSG_ERR004,"{0}","発注分類") %>");
    			return false;
    		}
    	}
    }
    <%'出力単位：整合性チェック(店舗単位(発注分類単位)かつ実棚未入力表示区分=理論値で表示 のときエラー  )'%>
    if( $("input[name=intShuturyokuTanni]:checked").val() == "<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>" ){
    	if( $("input[name=intJittanaMinyuryokuHyojiKubun]:checked").val() == "<% = P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES %>"){
    		alert("<% = P_CON_MSG__MINYURYOKU_NO_DISP %>");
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
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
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
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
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
'*  JS関数名    : asChangeTanaoroshiJisshibi
'*  機能概要    : 棚卸実施日リストの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
%>
function asChangeTanaoroshiJisshibi() {
	var xDisabled;
    if( $("#selTanaoroshiDate").val() == "0" ){
		xDisabled = false;
		$("img[name=imgTanaoroshiDate_Calender]").show();
		$("img[name=imgTanaoroshiDate_Calender_disabled]").hide();
    }else{
		xDisabled = true;
		$("img[name=imgTanaoroshiDate_Calender]").hide();
		$("img[name=imgTanaoroshiDate_Calender_disabled]").show();
	}
    
    $("#dateTanaoroshiDate_Y").prop("disabled",xDisabled);
    $("#dateTanaoroshiDate_M").prop("disabled",xDisabled);
    $("#dateTanaoroshiDate_D").prop("disabled",xDisabled);
}

<%'
'************************************************************************
'*  JS関数名    : asChangeHyojijun
'*  機能概要    : 表示順ラジオボタンの変更時処理
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
%>
function asChangeHyojijun() {
	var xDisabled_<% = P_CON_SHUTURYOKU_TANNI_KIGYO %>;
	var xDisabled_<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>;
	var xDisabled_<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>;
	switch( $("input[name=intHyojijun]:checked").val() ){
	case "<% = P_CON_HYOJIJUN_SHOKUZAI_CODE %>":
		xDisabled_<% = P_CON_SHUTURYOKU_TANNI_KIGYO %>            = false;
		xDisabled_<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>   = false;
		xDisabled_<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>     = false;
		break;
	case "<% = P_CON_HYOJIJUN_HACCHUBUNRUI %>":
		$("input[name=intShuturyokuTanni]").val([<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>]);
		xDisabled_<% = P_CON_SHUTURYOKU_TANNI_KIGYO %>            = true;
		xDisabled_<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>   = true;
		xDisabled_<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>     = false;
		break;
	case "<% = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU %>":
		if( $("input[name=intShuturyokuTanni]:checked").val() == "<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>" ){
			$("input[name=intShuturyokuTanni]").val([<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>]);
		}
		xDisabled_<% = P_CON_SHUTURYOKU_TANNI_KIGYO %>            = false;
		xDisabled_<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>   = false;
		xDisabled_<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>     = true;
		break;
	}
	$("#intShuturyokuTanni_<% = P_CON_SHUTURYOKU_TANNI_KIGYO %>").prop("disabled",xDisabled_<% = P_CON_SHUTURYOKU_TANNI_KIGYO %>);
	$("#intShuturyokuTanni_<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>").prop("disabled",xDisabled_<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>);
	$("#intShuturyokuTanni_<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>").prop("disabled",xDisabled_<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>);
	
	//出力単位変更イベント
	asChangeShuturyokuTanni();
}


<%'
'************************************************************************
'*  JS関数名    : asChangeShuturyokuTanni
'*  機能概要    : 出力単位ラジオボタンの変更時処理(店舗～食材中分類検索部の活性・非活性)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'************************************************************************
%>
function asChangeShuturyokuTanni() {
	var xDisabled_kigyo;
	var xDisabled_tenpo;
	var xDisabled_bumon;
	var xDisabled_hacchu_bunrui;
	var xDisabled_dai_bunrui;
	var xDisabled_chu_bunrui;

	switch( $("input[name=intShuturyokuTanni]:checked").val() ){
	case "<% = P_CON_SHUTURYOKU_TANNI_KIGYO %>":
		xDisabled_kigyo         = false;
		xDisabled_tenpo         = true;
		xDisabled_bumon         = true;
		xDisabled_hacchu_bunrui = true;
		xDisabled_dai_bunrui    = true;
		xDisabled_chu_bunrui    = true;
		break;
	case "<% = P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI %>":
		xDisabled_kigyo         = false;
		xDisabled_tenpo         = false;
		xDisabled_bumon         = false;
		if( $("input[name=intHyojijun]:checked").val() == "<% = P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU %>" ){
			xDisabled_hacchu_bunrui = true;
		}else{
			xDisabled_hacchu_bunrui = false;
		}
		xDisabled_dai_bunrui    = false;
		xDisabled_chu_bunrui    = false;
		break;
	case "<% = P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU %>":
		xDisabled_kigyo         = false;
		xDisabled_tenpo         = false;
		xDisabled_bumon         = false;
		xDisabled_hacchu_bunrui = false;
		xDisabled_dai_bunrui    = false;
		xDisabled_chu_bunrui    = false;
		break;
	}
	
	//セレクトのDisableと一緒に、セレクト初期化時用ののDisableフラグ(ag_~~~_DisabledFlag)も合わせておく
	
	$("#lngKigyo").prop("disabled",xDisabled_kigyo);
	
	<% If Not(apblnIsTenpo) Then %>
		$("#intTenpo").prop("disabled",xDisabled_tenpo);
		$("#tdTenpoSearch").prop("disabled",xDisabled_tenpo);
		ag_intTenpo_DisabledFlag = xDisabled_tenpo;
	<% End If %>
	
	<% If( apintBumonListExistFlg = 1 )Then %>
		$("#intBumon").prop("disabled",xDisabled_bumon);
		$("#tdBumonSearch").prop("disabled",xDisabled_bumon);
		ag_intBumon_DisabledFlag = xDisabled_bumon;
	<% End If %>
	
	$("#lngHacchuBunrui").prop("disabled",xDisabled_hacchu_bunrui);
	$("#tdHacchuBunruiSearch").prop("disabled",xDisabled_hacchu_bunrui);
	ag_lngHacchuBunrui_DisabledFlag = xDisabled_hacchu_bunrui;
	
	$("#intDaiBunrui").prop("disabled",xDisabled_dai_bunrui);
	$("#tdDaiBunruiSearch").prop("disabled",xDisabled_dai_bunrui);
	ag_intDaiBunrui_DisabledFlag = xDisabled_dai_bunrui;
	
	$("#intChuBunrui").prop("disabled",xDisabled_chu_bunrui);
	$("#tdChuBunruiSearch").prop("disabled",xDisabled_chu_bunrui);
	ag_intChuBunrui_DisabledFlag = xDisabled_chu_bunrui;
	
}


<%
'************************************************************************
'*  JS関数名    : asHacchubunruiBumonRendoSetting
'*  機能概要    : M_発注ｺﾝﾄﾛｰﾙ.発注分類表示制御使用ﾌﾗｸﾞ_部門の項目を元に、セレクトの連動の制御を行う
'*  引数        : 無し
'*  戻り値      : true:チェックOK、false:チェックNG
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'************************************************************************
%>
function asHacchubunruiBumonRendoSetting(){

    <%'パラメータ取得 '%>
    var xDataMap = {
                        strLogName : $("#strLogName").val()
        ,     idSelect_Common_Mode : $("#idSelect_Common_Mode").val()
        ,                 lngKigyo : $("#lngKigyo").val()
        ,                 intTenpo : $("#intTenpo").val()
        , idSelect_Common_KitenDay : $("#idSelect_Common_KitenDay").val()
    }
    
    <% If( apintBumonListExistFlg = 1 )Then %>
	
    <%' Ajax実行 '%>
        csAspitAjaxJSON({
            name       : "asHacchubunruiBumonRendoSetting"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : "../tgr210/kensakuAjax_GetHacchuCtrlData.asp"
            ,data       : xDataMap
            ,success    : function(xResult, textStatus, jqXHR) { 
                switch(xResult.intResultCode){
                    case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
                        $("#intBumon_EnableNoConfig").val(xResult.intBumon_NoConfigFlg);
                        // ﾌﾗｸﾞ判定
                        if( xResult.intHacchuBunruiBumonRendoFlg == 1 ){
                            $("#intBumon").off("change");
                            $("#intBumon").on("change", function(){
                                cfLoadSelect_lngHacchuBunrui();
                            });
                            cfLoadSelect_intBumon();
                        }else{
                            $("#intBumon").off("change");
                            cfLoadSelect_intBumon();
                            cfLoadSelect_lngHacchuBunrui();
                        }
                        break;
                    case <% cwStr(G_CON_RESULT_CODE_NG_RETRY_POSSIBLE) %>:
                        <%' タイムアウト '%>
                        $("#divKensaku").hide();
                        asShowMessage("<% Response.Write MSG_ERR001 %>");
                        break;
                    case <% cwStr(G_CON_RESULT_CODE_NG) %>:
                        <%' サーバーエラー '%>
                        $("#divKensaku").hide();
                        asShowMessage("<% Response.Write MSG_ERR057 %>");
                        break;

                }
            }
        });
	<% Else %>
		cfLoadSelect_lngHacchuBunrui();
	<% End If %>
}



<%'
'************************************************************************
'*  JS関数名    : asMeisaiSearch
'*  機能概要    : 検索実行(ajax)
'*  引数        : 無し
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asMeisaiSearch() {
    <%' 明細Div・コマンドボタンを非表示 '%>
    $("#divMeisai").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に明細を表示する '%>
    var xCallBack = function (vExeKickDateTime) {
        <%' 発注セレクト内の値を全て取得する %>
        var xIdx;
        var xHacchuBunruiAllList = "";
        for( xIdx=0 ; xIdx < $("#lngHacchuBunrui").children().length ; xIdx++ ){
            if( xIdx == 0 ){
                xHacchuBunruiAllList = xHacchuBunruiAllList + $("#lngHacchuBunrui").children()[xIdx].value;
            }else{
                xHacchuBunruiAllList = xHacchuBunruiAllList + "," + $("#lngHacchuBunrui").children()[xIdx].value;
            }
        }
        <%'パラメータ取得 '%>
        var xDataMap = apKensakuParameter.getDataMap();
        xDataMap["strShuturyokuTanniMeisho"] = afAjaxSearch_EscapeSJIS($("label[for=" + $("input[name=intShuturyokuTanni]:checked").attr("id") + "]").text().trim());
        xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
        asDebugShowMap(xDataMap, "asMeisaiSearch")
        <%' 明細Divをクリア '%>
        $("#divMeisai").html("");

        <%' Ajax実行 '%>
        csAspitLoad({
            selector   : "#divMeisai"
            ,name       : "asMeisaiSearch"
            ,procid     : "<%=SESSION("PROCID")%>"
            ,url        : afIncludeAjaxShokuzai_TenpoShokuzai("asMeisaiSearch")
            ,data       : xDataMap
            ,success    : asMeisaiSearch_success
            ,error      : asMeisaiSearch_error
            ,complete   : asMeisaiSearch_complete
        });
    }

    <%' 在庫単価計算共通バッチ実行 '%>
    asKickZaikoTankaBatch(null, xCallBack);
}

function asMeisaiSearch_success(text, status) {
    switch ($("#hidMeisaiSearchResult").val() - 0) {
        case <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>:
            <%'明細Div・コマンドボタンを表示 '%>
            $("#divMeisai").show();
            $("img[name=imgCmdSearch]").show();
            $("img[name=imgCmdPreview]").show();
            <%'次のデータボタン・前のデータボタンの表示・非表示%>
            $("#imgPagePrev_MeisaiSearch").css("visibility",$("#hidVisibleBtnPrev").val());
            $("#imgPageNext_MeisaiSearch").css("visibility",$("#hidVisibleBtnNext").val());
            $("#spanKigyoMeisho").html($("#hidSelectedKigyoMeisho").val());
            <%'明細ParameterObjの初期化 '%>
            apMeisaiParameter.initialize();
            apMeisaiParameter.addFormDefById("strWorkCreateDate");
            apMeisaiParameter.addFormDefById("idSelect_Common_Mode");
            apMeisaiParameter.addFormDefById("idSelect_Common_KitenDay");
            apMeisaiParameter.addFormDefById("lngRecordCnt");
            apMeisaiParameter.addFormDefById("hidCurrentPage");
            apMeisaiParameter.addFormDefById("strSourceId");
            apMeisaiParameter.addFormDefById("hidShuturyokuTanni");
            apMeisaiParameter.addFormDefById("hidHyojijun");
            apMeisaiParameter.addFormDefById("hidJittanaMinyuryokuHyojiKubun");
            apMeisaiParameter.addFormDefById("hidBumonListExistFlg");
            apMeisaiParameter.addFormDefById("hidlngMeisaiSelListCnt");
            if( $("#lngKigyo_meisai").val() != undefined ){
                apMeisaiParameter.addFormDefById("lngKigyo_meisai");
            }
            if( $("#lngTenpo_meisai").val() != undefined ){
                apMeisaiParameter.addFormDefById("lngTenpo_meisai");
            }
            if( $("#lngBumon_meisai").val() != undefined ){
                apMeisaiParameter.addFormDefById("lngBumon_meisai");
            }
            break;
        case <% cwStr(G_CON_RESULT_CODE_NO_DATA) %>:
            <%' データ無し '%>
            asShowMessage("<% Response.Write MSG_INF007 %>");
            break;
        case <% cwStr(G_CON_RESULT_CODE_NG) %>:
            <%' サーバーエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            break;
        default:
            <%' タイムアウト '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            break;
    }

}

function asMeisaiSearch_error(text, status) {
    <%' ajaxエラー '%>
    asShowMessage("<% Response.Write MSG_ERR057 %>");
    <%If apblnConst_DebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(text);
        $("#divMeisai").show();
    <%End If%>
    <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
    asConsoleLog(text, "asMeisaiSearch");
    if (text && text.length > 1024) {
        asConsoleLog(text.substr(text.length - 1024), "asMeisaiSearch");
    }

}

function asMeisaiSearch_complete(text, status) {
    <%' 検索条件入力部非表示化・ajaxWait画面非表示化 '%>
    asToggleDivKensaku(false);
    afAjaxWaitHide();
}

<%'
'************************************************************************
'*  JS関数名    : asPreview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : 無し
'*  備考        : コマンドボタンより呼び出し
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asPreview() {
	
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    <%' 在庫単価計算共通バッチ実行（待ち合わせ）後に帳票を表示する '%>
    var xCallBack = function (vExeKickDateTime) {
        <%'帳票設定 '%>
	    $("#hidPage").val(csLoadCookie('hidPage'));
	    $("#hidDate").val(csLoadCookie('hidDate'));
	    $("#hidTime").val(csLoadCookie('hidTime'));
	    <%'パラメータ取得 '%>
	    var xDataMap = apKensakuParameter.getDataMap();
	    xDataMap["strExeKickDateTime"] = vExeKickDateTime;  <%' バッチ実行日時は在庫単価計算ワーク取得に必要 '%>
	    asDebugShowMap(xDataMap, "asPreview")
	    <%' 明細Divをクリア '%>
	    $("#divMeisai").html("");
        
	    <%' Ajax実行 '%>
        as_Ajax_Preview("asPreview", xDataMap);
    }

    <%' 在庫単価計算共通バッチ実行 '%>
    asKickZaikoTankaBatch(null, xCallBack);
}

<%'
'************************************************************************
'*  JS関数名    : asPreview_MeisaiSearch
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 明細部のデータ出力ボタンより呼び出し
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asPreview_MeisaiSearch(vObj) {
	
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    $("#strSourceId").val(vObj.name);

    <%'パラメータ取得 '%>
    var xDataMap = apMeisaiParameter.getDataMap();
    xDataMap["hidPage"] = csLoadCookie('hidPage');
    xDataMap["hidDate"] = csLoadCookie('hidDate');
    xDataMap["hidTime"] = csLoadCookie('hidTime');
    asDebugShowMap(xDataMap, "asPreview_MeisaiSearch");

    <%' Ajax実行 '%>
    as_Ajax_Preview("asPreview_MeisaiSearch", xDataMap);
}

<%'
'************************************************************************
'*  JS関数名    : as_Ajax_Preview
'*  機能概要    : 帳票出力処理(ajax)
'*  引数        : vName    : 呼び出し処理名
'*              : vDataMap : 送信データ
'*  備考        : 無し
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function as_Ajax_Preview(vName, vDataMap) {

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : vName
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : afIncludeAjaxShokuzai_TenpoShokuzai("asPreview")
        ,data       : vDataMap
        ,success    : function(xResult, textStatus, xhr) { // 正常系処理
            if (xResult.intResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                <%' 帳票表示 '%>
                var xUrl = "";
                xUrl = xUrl + "../tgr210/pop_pdf.asp";
                xUrl = xUrl + "?hidPdfFileName=" + xResult.strPdfName;
                xUrl = xUrl + "&hidPdfType=" + xResult.strPdfType;
                var xOption = ""
                xOption = xOption + "width=900,height=600,left=50,top=50";
                xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=no";
                window.open(xUrl, "", xOption)
            } else {
                <%'エラーメッセージ表示'%>
                asShowMessage(xResult.strMessage);
                asToggleDivKensaku(false);
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            asToggleDivKensaku(false);
            <%If apblnConst_DebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(xhr.responseText);
                $("#divMeisai").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr.responseText);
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
'*  JS関数名    : asReDisplay_MeisaiSearch
'*  機能概要    : 明細再表示処理（明細表示部）
'*  引数        : vObj : イベント発生元オブジェクト
'*  備考        : 無し
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'************************************************************************
%>
function asReDisplay_MeisaiSearch(vObj) {
    if (vObj != undefined) {
        $("#strSourceId").val(vObj.id);
        switch (vObj.id) {
        case "imgPagePrev_MeisaiSearch":    <%'前ページに戻る'%>
        	if( $("#hidShuturyokuTanni").val() == "<% cwStr(P_CON_SHUTURYOKU_TANNI_KIGYO) %>" ){
                $("#lngKigyo_meisai").prop("selectedIndex",$("#lngKigyo_meisai").prop("selectedIndex")-1);
            }else{
                $("#lngTenpo_meisai").prop("selectedIndex",$("#lngTenpo_meisai").prop("selectedIndex")-1);
            }
            break;
        case "imgPageNext_MeisaiSearch":    <%'次ページに進む'%>
        	if( $("#hidShuturyokuTanni").val() == "<% cwStr(P_CON_SHUTURYOKU_TANNI_KIGYO) %>" ){
                $("#lngKigyo_meisai").prop("selectedIndex",$("#lngKigyo_meisai").prop("selectedIndex")-0+1);
            }else{
                $("#lngTenpo_meisai").prop("selectedIndex",$("#lngTenpo_meisai").prop("selectedIndex")-0+1);
            }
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
    if( $("#hidShuturyokuTanni").val() == "<% cwStr(P_CON_SHUTURYOKU_TANNI_KIGYO) %>" ){
        xDataMap["intCurrentPage"] = $("#lngKigyo_meisai").prop("selectedIndex")-0+1;
    }else{
        xDataMap["intCurrentPage"] = $("#lngTenpo_meisai").prop("selectedIndex")-0+1;
    }
    asDebugShowMap(xDataMap, "asReDisplay_MeisaiSearch");
    <%' 明細の検索条件部以外をクリア '%>
    $("#divResult_MeisaiSearch").html("");
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#divResult_MeisaiSearch"
        ,name       : "asReDisplay_MeisaiSearch"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : afIncludeAjaxShokuzai_TenpoShokuzai("asReDisplay_MeisaiSearch")
        ,data       : xDataMap
        ,success    : asMeisaiSearch_success
        ,error      : asMeisaiSearch_error
        ,complete   : asMeisaiSearch_complete
    });
}


<%
'************************************************************************
'*  JS関数名    : asKickZaikoTankaBatch
'*  機能概要    : 在庫単価計算共通バッチ実行(ajax)
'*  引数        : vObj             : イベント発生元オブジェクト
'*              : vExeKickDateTime : バッチ実行日時（null指定時、バッチを実行する）
'*              : vCallBack        : コールバック関数
'*  備考        : 無し
'*  更新履歴    : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function asKickZaikoTankaBatch(vExeKickDateTime, vCallBack) {
    var xRecursiveCallMilliSeconds = 3000;

    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["blnIsKick"] = vExeKickDateTime ? 0 : 1;
    xDataMap["strExeKickDateTime"] = vExeKickDateTime;
    asDebugShowMap(xDataMap, "asKickZaikoTankaBatch");
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asKickZaikoTankaBatch"
        ,procid     : "<%=SESSION("PROCID")%>"
        ,url        : afIncludeAjaxShokuzai_TenpoShokuzai("asKickZaikoTankaBatch")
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
                        asKickZaikoTankaBatch(xResult.strExeKickDateTime, vCallBack);
                    }, xRecursiveCallMilliSeconds);
                    break;
                default:
                    <%'エラーメッセージ表示'%>
                    asShowMessage(xResult.strResultMessage);
                    asToggleDivKensaku(false);
                    <%'ajaxWait画面非表示化'%>
                    afAjaxWaitHide();
                    break;
            }
        }
        ,error      : function(xhr, textStatus, errorThrown) { // 通信タイムアウト時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR057 %>");
            asToggleDivKensaku(false);
            <%If apblnConst_DebugMode Then%>
		        <%'エラー内容を明細部に表示 '%>
		        $("#divMeisai").html(xhr.responseText);
                $("#divMeisai").show();
            <%End If%>
            <%'F12開発者ツールのコンソールにエラー内容を出力 '%>
            asConsoleLog(xhr.responseText);
            asConsoleLog(errorThrown);
        }
    });
}


<%'
'************************************************************************
'*  JS関数名    : afIncludeAjaxShokuzai_TenpoShokuzai
'*  機能概要    : 食材中間マスタ利用の新旧判断 
'*  引数        : vName : 関数名
'*  戻り値      : xSeniCode：使用するインクルードファイルurl 
'*  備考        : 無し
'*  更新履歴    : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
function afIncludeAjaxShokuzai_TenpoShokuzai(vName) {
    var xSeniCode

    if ($("input[name=intShuturyokuTanni]:checked").val() != <% = P_CON_SHUTURYOKU_TANNI_KIGYO %> && $("#intTenpo").val() != "0"){
        if (vName == "asKickZaikoTankaBatch"){
            //新共通を使用
            xSeniCode = "../tgr210/include_ajax_tenposhokuzai_kick_zaikoTankaBatch.asp";
        }else if (vName == "asPreview"){
            //新共通を使用
            xSeniCode = "../tgr210/include_ajax_tenposhokuzai_preview.asp";
        }else{
            //新共通を使用
            xSeniCode = "../tgr210/include_ajax_tenposhokuzai_meisai.asp";
        }
    }else{
        if (vName == "asKickZaikoTankaBatch"){
            //旧共通を使用
            xSeniCode = "../tgr210/include_ajax_shokuzai_kick_zaikoTankaBatch.asp";
        }else if (vName == "asPreview"){
            //旧共通を使用
            xSeniCode = "../tgr210/include_ajax_shokuzai_preview.asp";
        }else{
            //旧共通を使用
            xSeniCode = "../tgr210/include_ajax_shokuzai_meisai.asp";
        }
    }
    return xSeniCode;
}

<%'
'************************************************************************
'*  JS関数名    : asShowMessage_Insert
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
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
