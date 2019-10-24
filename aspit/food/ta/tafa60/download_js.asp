<!-- download_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: download_js.asp
'*	機能概要		: 売上データダウンロード：ダウンロード画面JavaScript
'*	備考			: 
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*          		: Rev 14.10.21 エンコーディング用Javascriptの読み込みを修正 by 末永
'*  更新履歴		: Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加（#218) by 藤本
'*                  : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'*                  : Rev 18.7.24  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************

'************************************************************************
'*	関数名			: Sub asCreateDownloadJavascript
'*	機能概要		: 売上データダウンロード画面のJavaScript定義
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*          		: Rev 14.10.21 エンコーディング用Javascriptの読み込みを修正 by 末永
'*          		: Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加（#218) by 藤本
'*                  : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'*                  : Rev 18.7.24  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
Sub asCreateDownloadJavascript()
	'JavaScriptライブラリインポート
	Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
%>
<script type="text/javascript" src="../../../food/common/javascript/underscore-1.6.0.min.js"></script>
<script type="text/javascript" src="../../../food/common/javascript/moment.min.2.5.1.js"></script>
<script type ="text/javascript">
<!--
	history.forward();
	
    // Ajaxエンコーディング用Javascriptの読み込み
    $(function(){
	    var script_tag     = document.createElement("script");
	    script_tag.type    = "text/javascript";
	    script_tag.src     = "../../../food/common_t/js_ajax_escape.js";
	    $("body").append(script_tag);
    });
//-->
</script>

<%	
	'Cookie使用
	Call csFixKeyCookie()

    If aplngFcMode = G_CON_FC_MODE_SEE Or aplngFcMode = G_CON_FC_MODE_SER Then
		'企業セレクトボックスを利用
		Call csIncludeKigyoSelectHeader_Param("idKigyoSelector", apblnDebugMode)
    End If
		
	If Not(apblnIsTenpo) Then
		'店舗セレクトボックスを利用
		Call csIncludeTenpoSelectHeader_Param("idTenpoSelector", apblnDebugMode)
			
		'地区セレクトボックスを利用
		Call csIncludeChikuSelectHeader_Param("idChikuSelector", apblnDebugMode)
			
		'業態セレクトボックスを利用
		Call csIncludeGyotaiSelectHeader_Param("idGyotaiSelector", apblnDebugMode)
    
		'分析ｸﾞﾙｰﾌﾟセレクトボックスを利用
		Call csIncludeBunsekiGroupSelectHeader_Param("idBunsekiSelector", apblnDebugMode)
	End If
		
	'メニューグループセレクトボックスを利用（Value：ﾒﾆｭｰｸﾞﾙｰﾌﾟCD4桁+ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称）
	Call csIncludeMenuGroupSelectHeader_Param("idMenuGroupSelector", apblnDebugMode)
	'メニュー部門セレクトボックスを利用（Value:ﾒﾆｭｰ部門CD4桁+ﾒﾆｭｰ部門名称）
	Call csIncludeMenuBumonSelectHeader_Param("idMenuBumonSelector", apblnDebugMode)
	'メニュー分類セレクトボックスを利用（Value:ﾒﾆｭｰ分類CD）
	Call csIncludeMenuBunrui1SelectHeader_Param("idMenuBunrui1Selector", apblnDebugMode)
	Call csIncludeMenuBunrui2SelectHeader_Param("idMenuBunrui2Selector", apblnDebugMode)

	'店舗検索レイヤーを利用
	Call csIncludeTenpoSearchHeader_Param(False, apblnDebugMode)
    '地区検索レイヤーを利用
    Call csIncludeChikuSearchHeader_Param(False, apblnDebugMode)
    '業態検索レイヤーを利用
    Call csIncludeGyotaiSearchHeader_Param(False, apblnDebugMode)
%>
<script type="text/javascript">
<!--
    history.forward();

<%
'******
'*----- 画面ロード時の初期処理
'******
%>

var apKensakuParameter;
var apTaishoDateFrom;
var apTaishoDateTo;
var apPopUpLayer;

$(function(){

    <%
    '---------------------------------------------------'
    ' パラメータ用変数初期化処理                        '
    ' （使い方はjs_common.jsを参照）                    '
    '---------------------------------------------------'
    %>
	apKensakuParameter = cfCreateParameterObj("idFrmSearch");
    <%'DateObj取得'%>
    apTaishoDateFrom = cfCreateDateObj("dateTaishoDateFrom", "対象日付(From)");
    apTaishoDateFrom.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apTaishoDateFrom.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";
    apTaishoDateTo = cfCreateDateObj("dateTaishoDateTo", "対象日付(To)");
    apTaishoDateTo.minYear = "<% cwStr(P_CON_MIN_YEAR) %>";
    apTaishoDateTo.maxYear = "<% cwStr(P_CON_MAX_YEAR) %>";

    <%
    '---------------------------------------------------'
    ' 画像ボタン押下イベントに処理をバインド            '
    '---------------------------------------------------'
    %>
    $("img.img_button").live("click", function(){
        
        <%'全画像ボタンをdisabled化 '%>
        $("img.img_button").prop("disabled", true);
        
        <%'name属性からどの画像ボタンが押下されたかを判断 '%>
        var xName = $(this).attr("name");
        switch (xName) {
            case "imgTaishoDateFrom_Calender":  <%' 『更新日付(From)』（カレンダー） '%>
                apTaishoDateFrom.showCalendar();
                break;
            case "imgTaishoDateTo_Calender":    <%' 『更新日付(To)』（カレンダー） '%>
                apTaishoDateTo.showCalendar();
                break;
            case "imgDownload":                 <%'  ダウンロードボタン(Command)'%>
                asjDownload();
                break;
            case "imgCmdDownloadExecuteHistory": <%' ダウンロード実行履歴ボタン(Command)'%>
                asOpenPopupDownloadExecuteHistory();
                break;
            case "imgReset":                    <%'  リセットボタン'%>
                asInitialize(true);
                <%' 管理者ログイン以外、参照期間再表示 ' %>
                <% If Trim(Session("ComType")) <> CON_ASPIT Then %>
                    asDispSanshoDate("selDLPattern");
                <% End If %>
                break;
        }
        
        <%'全画像ボタンのDisabled解除 '%>
        $("img.img_button").prop("disabled", false);
        
    });

    <%'DLパターン変更時処理'%>
    $("#selDLPattern").change(function(){
        asjChangeDLFileName();
        <%' 管理者ログイン以外、参照期間再表示 ' %>
        <% If Trim(Session("ComType")) <> CON_ASPIT Then %>
            asDispSanshoDate("selDLPattern");
        <% End If %>
    });

    <%'日付検索条件のラジオ変更時処理'%>
    $("input[name=rdoDateJyoken]").click(function(){
        asSetClearValue_TaishoKikan();
        asjChangeRdoDateJyoken();
    });

    <%'日付対象期間のラジオ変更時処理'%>
	$("input[name=rdoDateKikan]").click(function(){
        asjChangeRdoDateKikan();
	})
	
    <%' メニューコードのラジオボタン変更時処理'%>
    $("input[name=rdoMenu]").click(function(){
        asChangeMenuCodeShiteiMethod();
    });	

    <%'対象期間From 変更イベント (曜日ラベル再表示) '%>
    $("#dateTaishoDateFrom_Y, #dateTaishoDateFrom_M, #dateTaishoDateFrom_D").change(function(){
        apTaishoDateFrom.setWeekName();
    });	

    <%'対象期間To   変更イベント (曜日ラベル再表示) '%>
    $("#dateTaishoDateTo_Y, #dateTaishoDateTo_M, #dateTaishoDateTo_D").change(function(){
        apTaishoDateTo.setWeekName();
    });
	
    <%'表示初期化処理'%>
    asInitialize(false);

    <%
    '---------------------------------------------------'
    ' 参照期間再表示                                    '
    '---------------------------------------------------'
    %>
    <%' 管理者ログイン以外 ' %>
    <% If Trim(Session("ComType")) <> CON_ASPIT Then %>
        $("#idKigyoSelector").change(function(){
            <%' 初期表示時にイベントが動いてしまうため回避 ' %>
            if ($("#idSanshoSel").val() != "") {
                asDispSanshoDate("idKigyoSelector");
            }
        })

        <%' FCｼﾞｰ・FCｻﾞｰ・SVRログインのときのみ ' %>
        <% If (CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) = SYS_PORTAL_ID_LOGIN_KBN_SVR) Or _
              (CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) = SYS_PORTAL_ID_LOGIN_KBN_SOR) Or _
              (CLng(Right(Trim(CStr(SESSION("PROCID"))), 1)) = SYS_PORTAL_ID_LOGIN_KBN_SEE) Then %>
            $("#idChikuSelector").change(function(){
                if (afjCheckSanshoExec("idChikuSelector")) {
                    asDispSanshoDate("idChikuSelector");
                    $("#idSanshoSel").val("idChikuSelector");
                }
            })
            $("#idGyotaiSelector").change(function(){
                if (afjCheckSanshoExec("idGyotaiSelector")) {
                    asDispSanshoDate("idGyotaiSelector");
                    $("#idSanshoSel").val("idGyotaiSelector");
                }
            })
            $("#idTenpoSelector").change(function(){
                if (afjCheckSanshoExec("idTenpoSelector")) {
                    asDispSanshoDate("idTenpoSelector");
                    $("#idSanshoSel").val("idTenpoSelector");
                }
            })
            $("#idBunsekiSelector").change(function(){
                if (afjCheckSanshoExec("idBunsekiSelector")) {
                    asDispSanshoDate("idBunsekiSelector");
                    $("#idSanshoSel").val("idBunsekiSelector");
                }
            })

            <%' 検索ウインドウで選択された際、changeイベントが起こらないため、検索レイヤーのclose時のイベントで処理を行う ' %>
            cfPostClosePopup = function() {
                if (apPopUpLayer != "divDownloadExecuteHistoryLayer") {
                    if (afjCheckSanshoExec("idTenpoSelector")) {
                        asDispSanshoDate("idTenpoSelector");
                        $("#idSanshoSel").val("idTenpoSelector");
                    }
                } else {
                    apPopUpLayer = '';
                }
            };

        <% End If %>

    <% End If %>
    
    //-------------------------------------------------------
    // 参照期間再表示に伴い、カレンダのFromも変更される
    //-------------------------------------------------------
    $('#imgTaishoDateFrom_Calender').click(function(){
        csSetCalender('dateTaishoDateFrom_Y','dateTaishoDateFrom_M','dateTaishoDateFrom_D','対象日付(From)','',cfGetYoubi_From,$("#idTaCommon_MinYear_Day_From").val(),$("#idTaCommon_MaxYear_Day_From").val(),10,100);
    });
    $('#imgTaishoDateTo_Calender').click(function(){
        csSetCalender('dateTaishoDateTo_Y','dateTaishoDateTo_M','dateTaishoDateTo_D','対象日付(To)','',cfGetYoubi_To,$("#idTaCommon_MinYear_Day_To").val(),$("#idTaCommon_MaxYear_Day_To").val(),10,100);
    });    

})

<%
'******
'*----- ダウンロード条件画面のJavascript関数
'******
%>

<%
'************************************************************************
'*  JS関数名    : asShowMessage
'*  機能概要    : 指定メッセージを表示する
'*  引数        : vMessage : 指定メッセージ
'*  備考        : ajaxWait画像を非表示に
'*  更新履歴    : ----------
'************************************************************************
%>
function asShowMessage(vMessage) {
    $("#spanJyokenMessage").html(vMessage);
    $("#idCommonMessageBlock").show();
    afAjaxWaitHide();
}
<%
'************************************************************************
'*  JS関数名    : asHideMessage
'*  機能概要    : メッセージを非表示にする
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : ----------
'************************************************************************
%>
function asHideMessage() {
    $("#spanJyokenMessage").html("");
    $("#idCommonMessageBlock").hide();
}

<%
'************************************************************************
'*  JS関数名    : afAjaxWaitShow
'*  機能概要    : ajaxWait画像の表示
'*  引数        : 無し
'*  備考        : メッセージ表示部を非表示に
'*  更新履歴	: Rev 16.8.18  変数名の修正(No.16_021 売上データダウンロードの汎用項目追加（#218)) by 藤本
'************************************************************************
%>
function afAjaxWaitShow() {
    $("#imgAjaxWait").show();
    $("#idAjaxWaitBlock").width($(document).width())
                         .height($(document).height())
                         .show();
    $("#idCommonMessageBlock").hide();
}


<%
'************************************************************************
'*  JS関数名    : afAjaxWaitHide
'*  機能概要    : ajaxWait画像の非表示
'*  引数        : 無し
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  変数名の修正(No.16_021 売上データダウンロードの汎用項目追加（#218)) by 藤本
'************************************************************************
%>
function afAjaxWaitHide() {
    $("#imgAjaxWait").hide();
    $("#idAjaxWaitBlock").hide();
}

<%'
'************************************************************************
'*  JS関数名    : asInitialize
'*  機能概要    : 表示初期化処理
'*  引数        : vResetFlg : リセットフラグ
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function asInitialize(vResetFlg) {
    if (vResetFlg) {
        <%'フォームコンポーネントの初期化(セレクト共通部品も初期化) '%>
        frmJyoken.reset();
    }

    <%'クッキー値の適用 '%>
    asjLoadCookie();

    <%'表示制御'%>
    asjChangeDLFileName();
    apTaishoDateFrom.setWeekName();
    apTaishoDateTo.setWeekName();

    if (!vResetFlg) {
        <%'コマンドボタンの表示制御 '%>
        $("#imgDownload").show();
        $("#imgCmdDownloadExecuteHistory").show();

        <%'コマンド部の横幅調整 '%>
        csSetCommandWidth();
    }
}

<%
'************************************************************************
'*	Javascript関数名: asjDownload
'*	機能概要		: ダウンロードボタン押下時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*                  : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
%>
function asjDownload() {
	if (!asjValidate()) {
		return;
	}

    if( $("#hidSelected_TenpoDateCntControl").val() == "0" ){
        <% '参照期間チェックAjax起動へ '%>
        asGetSanshoKikan();
    }else{
        <% '店舗日付件数制御の相関チェック後のダウンロードAjax起動へ '%>

        <%' ajaxWait画像を表示 '%>
        afAjaxWaitShow()

        var xDataMap = apKensakuParameter.getDataMap();
        xDataMap["strLogName"] = "<% cwStr(apstrPGID) %>"
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
             name       : "afChkTenpoDateCntControl"
            ,url        : "../tafa60/download_ChkTenpoDateCnt_Ajax.asp"
            ,data       : xDataMap
            ,procid     : "<% Response.Write SESSION("PROCID") %>"
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                <%'  '%>
                if (json.strMessage) {
                    asShowMessage(json.strMessage);
                } else {
                    if( json.lngChkOKFlg == 1 ){
                        <% '参照期間チェックAjax起動へ '%>
                        asGetSanshoKikan();
                    }else{
                        alert("検索範囲が" + $("#hidSelected_TenpoDateCntControl").val() + "件を超える為、条件を絞り込んでください");
                    }
                }
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write MSG_ERR001 %>");
                <%If apblnDebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(jqXHR.responseText);
                $("#divMeisai").show();
                <%End If%>
            }
            ,complete   : function(jqXHR, textStatus) { // 共通後処理
                <%' ajaxWait画面非表示化 '%>
                afAjaxWaitHide();
            }
        });
    }

}


<%
'************************************************************************
'*	JS関数名    : asStartDownload
'*	機能概要    : ダウンロード開始ボタン押下時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function asStartDownload() {

	<%'クッキー保存 %>
	csSaveCookie("tafa60rdoArchiveType", $("input[name=rdoArchiveType]:checked").val());
	csSaveCookie("tafa60rdoDateJyoken", $("input[name=rdoDateJyoken]:checked").val());
	csSaveCookie("tafa60rdoDateKikan", $("input[name=rdoDateKikan]:checked").val());
	csSaveCookie("tafa60rdoMenu", $("input[name=rdoMenu]:checked").val());
	
	$("#idTargetKikanArea_To select, #idTargetKikanArea_To input").removeAttr("disabled");
	
    <%' パラメータ取得 '%>
    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["selDLPatternName"] = afAjaxSearch_EscapeSJIS($("#selDLPattern :selected").text());
    xDataMap["idKigyoSelectorName"] = afAjaxSearch_EscapeSJIS($("#idKigyoSelector :selected").text());
    xDataMap["MenuChusyutsuKubun"] = $("#hidDLFileKbn_" + $("#selDLPattern").val()).val()
    xDataMap["strProgramId"] = "<% cwStr(SESSION("PROCID")) %>"

    <%' 検索条件は画面から手動で取得(※日本語の文字化けに注意) '%>
    <% If Not apblnIsTenpo Then %>
        xDataMap["idGyotaiSelectorName"] = afAjaxSearch_EscapeSJIS($('#idGyotaiSelector option:selected').get(0).innerText);
        xDataMap["idChikuSelectorName"] = afAjaxSearch_EscapeSJIS($('#idChikuSelector option:selected').get(0).innerText);
        xDataMap["idBunsekiSelectorName"] = afAjaxSearch_EscapeSJIS($('#idBunsekiSelector option:selected').get(0).innerText);
        xDataMap["idTenpoSelectorName"] = afAjaxSearch_EscapeSJIS($('#idTenpoSelector option:selected').get(0).innerText);
    <% Else %>
        xDataMap["idGyotaiSelectorName"] = ""
        xDataMap["idChikuSelectorName"] =  ""
        xDataMap["idBunsekiSelectorName"] =  ""
        xDataMap["idTenpoSelectorName"] =  ""
    <% End If %>
    if( $("#hidDLFileKbn_" + $("#selDLPattern").val()).val() == "<% cwStr(P_CON_MENU_CHUSYUTSU_JOKEN_ARI) %>" ){
        xDataMap["idMenuGroupSelectorName"] = afAjaxSearch_EscapeSJIS($('#idMenuGroupSelector option:selected').get(0).innerText);
        xDataMap["idMenuBumonSelectorName"] = afAjaxSearch_EscapeSJIS($('#idMenuBumonSelector option:selected').get(0).innerText);
        xDataMap["idMenuBunrui1SelectorName"] = afAjaxSearch_EscapeSJIS($('#idMenuBunrui1Selector option:selected').get(0).innerText);
        xDataMap["idMenuBunrui2SelectorName"] = afAjaxSearch_EscapeSJIS($('#idMenuBunrui2Selector option:selected').get(0).innerText);
    }else{
        xDataMap["idMenuGroupSelectorName"] = ""
        xDataMap["idMenuBumonSelectorName"] = ""
        xDataMap["idMenuBunrui1SelectorName"] = ""
        xDataMap["idMenuBunrui2SelectorName"] = ""
    }

    csConsoleLog(xDataMap, "asStartDownload");

    <%' 先行して履歴レイヤを表示 '%>
    asOpenPopupDownloadExecuteHistory();
    
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
         name       : "asStartDownload"
        ,url        : "../tafa60/download_Execute_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% Response.Write SESSION("PROCID") %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%' 履歴レイヤを更新 '%>
            if (json.strMessage) {
                var xHtml = "<div class='forMessage' style='width:100%; text-align:center; margin-top:20px;'>" + json.strMessage + "</div>";
                $("#idDownloadExecuteHistoryMeisai").html(xHtml);
            } else {
                asOpenPopupDownloadExecuteHistory(json.strShoriId);
            }
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divMeisai").show();
            <%End If%>
        }
    });

}

<%'
'************************************************************************
'*  JS関数名    : asOpenPopupDownloadExecuteHistory
'*  機能概要    : ダウンロード実行履歴レイヤ表示(ajax)
'*  引数        : vstrShoriId : 処理ID
'*  備考        : 無し
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
%>
function asOpenPopupDownloadExecuteHistory(vstrShoriId) {
    var xstrShoriId = vstrShoriId ? vstrShoriId : "0";
    <%'レイヤを非表示化'%>
    $("#idKoumokuSelectLayer").hide();
    $("#divDownloadExecuteHistoryLayer").hide();
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()
    <%'パラメータ取得 '%>
    var xDataMap = {
        strLogName : "<% cwStr(apstrPGID) %>"
        ,strProgramId : "<% cwStr(SESSION("PROCID")) %>"
        ,intFcMode  : $("#idSelect_Common_Mode").val()
        ,strShoriId : xstrShoriId
    }
    if (xstrShoriId == "0") {
        <%' レイヤ明細Divをクリア '%>
        $("#idDownloadExecuteHistoryMeisai").html("");
    }
    <%' Ajax実行 '%>
    csAspitLoad({
        selector   : "#idDownloadExecuteHistoryMeisai"
        ,name       : "asOpenPopupDownloadExecuteHistory"
        ,url        : "../tafa60/download_History_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% Response.Write SESSION("PROCID") %>"
        ,success    : function(responseText, textStatus, jqXHR) { // 正常系処理
            <%' レイヤーを表示 '%>
            afShowLayer("divDownloadExecuteHistoryLayer");
            var xReloadShoriId = $("#hidDownloadExecuteHistoryLayer_ReloadShoriId").val();
            apPopUpLayer = "divDownloadExecuteHistoryLayer";
            if (xReloadShoriId != "0") {
                <%' 5秒後にリロード '%>
                setTimeout(function(){
                    if ($("#divDownloadExecuteHistoryLayer").css("display") == "block") {
                        asOpenPopupDownloadExecuteHistory(xReloadShoriId);
                    }
                }, 5000);
            }
        }
        ,error      : function(responseText, textStatus, jqXHR) { // Ajaxエラー時処理
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(responseText);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(responseText, textStatus, jqXHR) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            afAjaxWaitHide();
        }
});
}

<%
'************************************************************************
'*  JS関数名    : afShowLayer
'*  機能概要    : レイヤーを表示する
'*  引数        : vLayerId : レイヤーのID
'*  備考        : 
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function afShowLayer(vLayerId) {
    cfOpenPopup(vLayerId, (document.documentElement.scrollTop || document.body.scrollTop) + 30, 30);
}

<%
'************************************************************************
'*	Javascript関数名: asjLoadCookie
'*	機能概要		: 機能概要: 検索条件Cookie読込
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjLoadCookie(){

	<%'圧縮形式 %>
	$("input[name=rdoArchiveType]").val([csLoadCookie("tafa60rdoArchiveType","1")]);

		
	<%'対象期間%>	
	$("input[name=rdoDateJyoken]").val([csLoadCookie("tafa60rdoDateJyoken","4")]);	
	$("input[name=rdoDateJyoken]:checked").trigger("click");
	

	<%'期間指定%>
	$("input[name=rdoDateKikan]").val([csLoadCookie("tafa60rdoDateKikan","2")]);	
	$("input[name=rdoDateKikan]:checked").trigger("click");

	
	<%'ﾒﾆｭｰ指定%>
	$("input[name=rdoMenu]").val([csLoadCookie("tafa60rdoMenu","<%=G_CON_SHITEI_METHOD_VALUE%>")]);	
	$("input[name=rdoMenu]:checked").trigger("click");
	
}
<%
'************************************************************************
'*	Javascript関数名: asjValidate
'*	機能概要		: 入力チェック処理
'*	引数			: なし
'*	戻り値			: 正常時true、エラー時false
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjValidate() {
	var xValues;
	
	
	<%'【DLファイル名】：禁則文字チェック・長さチェック%>
	if (!cfValidateSQL(frmJyoken.txtDLFileName)) {
		return false;
	}
	if (!cfValidateBracket(frmJyoken.txtDLFileName)) {
		return false;
	}
	if (!cfValidateFileName(frmJyoken.txtDLFileName)) {
		return false;
	}
	if ($("#lblDLFileNameDefault").html() == "") {
		<%'必須チェック%>
		if (!cfValidateIsBlank(frmJyoken.txtDLFileName, "DLファイル名")) {
			return false;
		}
	}
	if (!cfValidateLength(frmJyoken.txtDLFileName, 30)) {
		return false;
	}

	switch ($("input[name=rdoDateJyoken]:checked").val()) {
	    case "<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_DATE) %>":
        <% '日を選択 '%>
	        <% '日付の妥当性チェック%>
	        if (!cfValidateIsDate_ById("dateTaishoDateFrom_Y","dateTaishoDateFrom_M","dateTaishoDateFrom_D")) {return false;}

	        if ($("input[name=rdoDateKikan]:checked").val() == "<% cwStr(P_CON_DATEKIKAN_HANNI) %>") {
	        <% '範囲指定を選択%>
	
		        <% '日付の妥当性チェック' %>
			    if (!cfValidateIsDate_ById("dateTaishoDateTo_Y","dateTaishoDateTo_M","dateTaishoDateTo_D")) {return false;}
		
		        <% '大小チェック' %>
		        if (!cfValidateDateCompare_ById("dateTaishoDateFrom_Y","dateTaishoDateFrom_M","dateTaishoDateFrom_D","dateTaishoDateTo_Y","dateTaishoDateTo_M","dateTaishoDateTo_D")) {
			        return false;
		        }
	
	        }

	        break;

	    case "<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_WEEK) %>":
        <% '週を選択 '%>

	        <% '【年(FROM)】%>
	        if (!cfValidateIsBlank_ById("dateTaishoDateFrom_Y", '対象期間From')){ return false; }

		    <% '全角文字から半角文字へ変換 %>
		    cfConvertToHankaku_ById("dateTaishoDateFrom_Y");

		    <% '最小年・最大年のチェック%>
		    if (!cfValidateYearRange_ById("dateTaishoDateFrom_Y")){ return false; }

		    <% '【週ｺｰﾄﾞ(FROM)】%>
		    if (!cfValidateIsBlank_ById("dateTaishoDateFrom_WeekCount", '週ｺｰﾄﾞFrom')){ return false; }

		    if (!cfValidateIsNumeric_ById("dateTaishoDateFrom_WeekCount")) {
			    return false;
		    }
		
		    if (Number($("#dateTaishoDateFrom_WeekCount").val()) <= 0 || Number($("#dateTaishoDateFrom_WeekCount").val()) > 53) {
			    alert("1～53週以内で指定してください");
			    $("#dateTaishoDateFrom_WeekCount").focus();
			    return false;
		    }
		
		    <% '範囲指定を選択%>
		    if ($("input[name=rdoDateKikan]:checked").val() == "<% cwStr(P_CON_DATEKIKAN_HANNI) %>") {

		        <% '【対象期間(TO)】%>
		        <% '年の入力チェック %>
		        if (!cfValidateIsBlank_ById("dateTaishoDateTo_Y", '対象期間To')){ return false; }

		        <% '全角文字から半角文字へ変換 %>
		        cfConvertToHankaku_ById("dateTaishoDateTo_Y");
	
		        <% '最小年・最大年のチェック%>
		        if (!cfValidateYearRange_ById("dateTaishoDateTo_Y")){ return false; }

			    <% '【週ｺｰﾄﾞ(TO)】%>
			    if (!cfValidateIsBlank_ById("dateTaishoDateTo_WeekCount", '週ｺｰﾄﾞTo')){ return false; }
			
			    if (!cfValidateIsNumeric_ById("dateTaishoDateTo_WeekCount")) {
				    return false;
			    }			
			
			    if (Number($("#dateTaishoDateTo_WeekCount").val()) <= 0 || Number($("#dateTaishoDateTo_WeekCount").val()) > 53) {
				    alert("1～53週以内で指定してください");
				    $("#dateTaishoDateTo_WeekCount").focus();
				    return false;
			    }			

			
			    <% '大小チェック%>
			    if (Number($("#dateTaishoDateFrom_WeekCount").val()) > Number($("#dateTaishoDateTo_WeekCount").val())) {
				    alert("週の範囲指定が誤っています");
				    $("#dateTaishoDateFrom_WeekCount").focus();
				    return false;			
			    }
		    }
	        break;
	    
	    default:

	        <% '【年(FROM)】%>
	        if (!cfValidateIsBlank_ById("dateTaishoDateFrom_Y", '対象期間From')){ return false; }

		    <% '全角文字から半角文字へ変換 %>
		    cfConvertToHankaku_ById("dateTaishoDateFrom_Y");

		    <% '最小年・最大年のチェック%>
		    if (!cfValidateYearRange_ById("dateTaishoDateFrom_Y")){ return false; }

		    <% '範囲指定を選択%>
		    if ($("input[name=rdoDateKikan]:checked").val() == "<% cwStr(P_CON_DATEKIKAN_HANNI) %>") {

		        <% '【対象期間(TO)】%>
		        <% '年の入力チェック %>
		        if (!cfValidateIsBlank_ById("dateTaishoDateTo_Y", '対象期間To')){ return false; }

		        <% '全角文字から半角文字へ変換 %>
		        cfConvertToHankaku_ById("dateTaishoDateTo_Y");
	
		        <% '最小年・最大年のチェック%>
		        if (!cfValidateYearRange_ById("dateTaishoDateTo_Y")){ return false; }

		        <% '大小チェック%>
		        if (!cfValidateDateCompare_ById("dateTaishoDateFrom_Y","dateTaishoDateFrom_M","dateTaishoDateFrom_D","dateTaishoDateTo_Y","dateTaishoDateTo_M","dateTaishoDateTo_D")) {
			        return false;
		        }

		    }

	        break;
	}	
	
	<%	If Not(apblnIsTenpo) Then %>
		<%'業態：必須チェック%>
		xValues = $("#idGyotaiSelector").val() || [];
		if (xValues.length == 0) {
			<%'業態を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "業態"));
			$("#idGyotaiSelector").focus();
			return false;
		}	
	
		<%'地区：必須チェック%>
		xValues = $("#idChikuSelector").val() || [];
		if (xValues.length == 0) {
			<%'地区を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "地区"));
			$("#idChikuSelector").focus();
			return false;
		}

		<%'分析グループ：必須チェック%>
		xValues = $("#idBunsekiSelector").val() || [];
		if (xValues.length == 0) {
			<%'分析ｸﾞﾙｰﾌﾟを選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "分析ｸﾞﾙｰﾌﾟ"));
			$("#idBunsekiSelector").focus();
			return false;
		}
		
		<%'店舗：必須チェック%>
		xValues = $("#idTenpoSelector").val() || [];
		if (xValues.length == 0) {
			<%'店舗を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "店舗"));
			$("#idTenpoSelector").focus();
			return false;
		}
	<% End If %>	

	
	<%'ﾒﾆｭｰ抽出ありの場合のみ以下の項目をチェックする%>
	if ($("#hidDLFileKbn_" + $("#selDLPattern").val()).val() == "1") {
	
	
		<%'ﾒﾆｭｰｸﾞﾙｰﾌﾟ：必須チェック%>
		xValues = $("#idMenuGroupSelector").val() || [];
		if (xValues.length == 0) {
			<%'ﾒﾆｭｰｸﾞﾙｰﾌﾟを選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "ﾒﾆｭｰｸﾞﾙｰﾌﾟ"));
			$("#idMenuGroupSelector").focus();
			return false;
		}

		<%'ﾒﾆｭｰ部門：必須チェック%>
		xValues = $("#idMenuBumonSelector").val() || [];
		if (xValues.length == 0) {
			<%'ﾒﾆｭｰ部門を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "ﾒﾆｭｰ部門"));
			$("#idMenuBumonSelector").focus();
			return false;
		}
	
		<%'ﾒﾆｭｰ分類1：必須チェック%>
		xValues = $("#idMenuBunrui1Selector").val() || [];
		if (xValues.length == 0) {
			<%'ﾒﾆｭｰ分類1を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "ﾒﾆｭｰ分類1"));
			$("#idMenuBunrui1Selector").focus();
			return false;
		}	

		<%'ﾒﾆｭｰ分類2：必須チェック%>
		xValues = $("#idMenuBunrui2Selector").val() || [];
		if (xValues.length == 0) {
			<%'ﾒﾆｭｰ分類2を選択してください%>
			alert(cfReplaceMessage(MSG_ERR001, "ﾒﾆｭｰ分類2"));
			$("#idMenuBunrui2Selector").focus();
			return false;
		}
	
		<% '【ﾒﾆｭｰｺｰﾄﾞ】%>
		if ($("input[name=rdoMenu]:checked").val() == "<%= G_CON_SHITEI_METHOD_MULTIPLE%>") {
		<% '複数指定%>
	
			// 改行ごとに配列化して各要素に対してチェックを行う
            var xTempArray = $("#txtMenuCode").val().replace(/ |　/g, "").split(/\r\n|\r|\n/);
            xTempArray = _.filter(xTempArray, function(str) {return (str != "")});

			if (xTempArray.length > <%= P_CON_MAX_JYOKEN_MULTI%>) {
				alert("<%= P_CON_MAX_JYOKEN_MULTI%>件まで指定可能です");
				$("#txtMenuCode").focus();
				return false;
			}
			
			for (var i in xTempArray) {
				if (xTempArray[i] != "") {
					$("#txtMenuCode").val( $.trim(xTempArray[i]) );
					
					//桁数チェック
					if (!cfValidateLength_ById("txtMenuCode", 20)) {
						$("#txtMenuCode").focus();
						return false;
					}
					
					//英数値チェック(かつ必須チェック)
					if (!cfValidateIsSyokuzaiCd_ById('txtMenuCode','ﾒﾆｭｰｺｰﾄﾞ',true)){
						$("#txtMenuCode").focus();
						return false;
					}

				} else {
					xTempArray.splice(i, 1);
				}
			}
			
			xTempArray = _.unique(xTempArray);
            $("#txtMenuCode").val(xTempArray.join("\n"));
	
		} else {
		<% '複数指定以外 %>
			//英数値チェック
			if ( cfValidateIsSyokuzaiCd_ById('txtMenuCode_From','ﾒﾆｭｰｺｰﾄﾞFrom',true)==false ){return false;}
	
	
			if ($("input[name=rdoMenu]:checked").val() == "<%= G_CON_SHITEI_METHOD_RANGE%>") {
			//範囲指定
				//英数値チェック
				if ( cfValidateIsSyokuzaiCd_ById('txtMenuCode_To','ﾒﾆｭｰｺｰﾄﾞTo',true)==false ){return false;}
			
				// 大小比較チェック
				if (!cfValidateNumCompare_ById('txtMenuCode_From', 'txtMenuCode_To')) {return false;}	
			
			}
	
		}

		<%'【ﾒﾆｭｰ名称】%>
		//名称SQLチェック
		cfValidateSQL_ById('txtName');
	
		//桁数チェック
		if (cfValidateZenkakuLength_ById('txtName', 50)==false){return false;}
		
	}	
	
	return true;
}

<%
'************************************************************************
'*	Javascript関数名: asjChangeDLFileName
'*	機能概要		: DLパターン変更時処理
'*	引数			: なし
'*	備考			:
'*	更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asjChangeDLFileName() {

	<%'DLファイル名ラベル表示%>
	var xDLFileName = $("#hidDLFileName_" + $("#selDLPattern").val()).val();
	if (xDLFileName != "") {
		$("#lblDLFileNameDefault").html("(" + xDLFileName + ")");
	} else {
		$("#lblDLFileNameDefault").html("");
	}
	
	$("#hidSelected_TenpoDateCntControl").val($("#hidTenpoDateCntControl_" + $("#selDLPattern").val()).val());
	
	<%'ﾒﾆｭｰ抽出条件表示・非表示(区分 0:メニュー抽出なし/1:メニュー抽出あり)%>
	var xDLFileKbn = $("#hidDLFileKbn_" + $("#selDLPattern").val()).val();

	if (xDLFileKbn == "0") {
		$("#idTargetMenu").hide();
	}else{
		$("#idTargetMenu").show();
	}
	
}

<%
'************************************************************************
'*	JS関数名    : asjChangeRdoDateJyoken
'*	機能概要    : 対象期間の日付指定区分の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function asjChangeRdoDateJyoken() {

	var xDateJyoken = $("input[name=rdoDateJyoken]:checked").val();
	
	switch (xDateJyoken) {
	case "<% = P_CON_DATEKIKAN_DATEKUBUN_NENDO %>":   <%' 対象期間 日付指定区分(年度) '%>
		// 年選択のみ表示
		$("#lblTaishoDateFrom_Y").text("年度");
		$("#spanTaishoDateFrom_M").hide();
		$("#spanTaishoDateFrom_WeekCount").hide();
		$("#spanTaishoDateFrom_D").hide();

		// 年選択のみ表示
		$("#lblTaishoDateTo_Y").html("年度");
		$("#spanTaishoDateTo_M").hide();
		$("#spanTaishoDateTo_WeekCount").hide();
		$("#spanTaishoDateTo_D").hide();

		// ラベル表示設定
		$("#lblDateKikan_<% cwStr(P_CON_DATEKIKAN_TANJITSU) %>").html("単年度指定");

        //年度初期値をセット
		asSetDefaultValue_TaishoKikan();
		break;
	case "<% = P_CON_DATEKIKAN_DATEKUBUN_GATSUDO %>": <%' 対象期間 日付指定区分(月度) '%>
		$("#lblTaishoDateFrom_Y").text("年");
		$("#spanTaishoDateFrom_M").show();
		$("#lblTaishoDateFrom_M").html("月度");
		$("#spanTaishoDateFrom_WeekCount").hide();
		$("#spanTaishoDateFrom_D").hide();

		$("#lblTaishoDateTo_Y").text("年");
		$("#spanTaishoDateTo_M").show();
		$("#lblTaishoDateTo_M").html("月度");
		$("#spanTaishoDateTo_WeekCount").hide();
		$("#spanTaishoDateTo_D").hide();

		// ラベル表示設定
		$("#lblDateKikan_<% cwStr(P_CON_DATEKIKAN_TANJITSU) %>").html("単月度指定");

        //月度初期値をセット
		asSetDefaultValue_TaishoKikan();
		break;
	case "<% = P_CON_DATEKIKAN_DATEKUBUN_WEEK %>":    <%' 対象期間 日付指定区分(週) '%>
		// 年月選択を表示
		$("#lblTaishoDateFrom_Y").html("年度");
		$("#spanTaishoDateFrom_M").hide();
		$("#spanTaishoDateFrom_WeekCount").show();
		$("#spanTaishoDateFrom_D").hide();

		// 年月選択を表示
		$("#lblTaishoDateTo_Y").html("年度");
		$("#spanTaishoDateTo_M").hide();
		$("#spanTaishoDateTo_WeekCount").show();
		$("#spanTaishoDateTo_D").hide();
				
		// ラベル表示設定
		$("#lblDateKikan_<% cwStr(P_CON_DATEKIKAN_TANJITSU) %>").html("単週指定");

  		$("#dateTaishoDateFrom_Y").val($("#hidTaishoDateFrom_DefaultGatsudo").val().substr(0,4));
		$("#dateTaishoDateFrom_M").val($("#hidTaishoDateFrom_DefaultGatsudo").val().substr(5,2));
		$("#dateTaishoDateTo_Y").val($("#hidTaishoDateTo_DefaultGatsudo").val().substr(0,4));
		$("#dateTaishoDateTo_M").val($("#hidTaishoDateTo_DefaultGatsudo").val().substr(5,2));
        // 週開始日・終了日の再セットを行う
		asSetDefaultValue_TaishoKikan();
		afLoadWeek();
				
		break;
	case "<% = P_CON_DATEKIKAN_DATEKUBUN_DATE %>":    <%' 対象期間 日付指定区分(日) '%>
		
		// 年月日選択を表示
		$("#lblTaishoDateFrom_Y").html("年");
		$("#spanTaishoDateFrom_M").show();
		$("#lblTaishoDateFrom_M").html("月");
		$("#spanTaishoDateFrom_WeekCount").hide();
		$("#spanTaishoDateFrom_D").show();
		// 開始日の曜日セット
		//afGetYoubi_From();

		// 年月日選択を表示
		$("#lblTaishoDateTo_Y").html("年");
		$("#spanTaishoDateTo_M").show();
		$("#lblTaishoDateTo_M").html("月");
		$("#spanTaishoDateTo_WeekCount").hide();
		$("#spanTaishoDateTo_D").show();
		// 終了日の曜日セット
		//afGetYoubi_To();

		// ラベル表示設定
		$("#lblDateKikan_<% cwStr(P_CON_DATEKIKAN_TANJITSU) %>").html("単日指定");
        
        //日付初期値をセット
		asSetDefaultValue_TaishoKikan();

		break;
	}
}
<%
'************************************************************************
'*	JS関数名    : asSetDefaultValue_TaishoKikan
'*	機能概要    : 対象期間のオプション再作成・初期値をhidden値をもとにセット
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'*              : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
%>
function asSetDefaultValue_TaishoKikan(){
    var xDateJyoken = $("input[name=rdoDateJyoken]:checked").val();
    var xMin;
    var xMax = "<% cwStr(P_CON_MAX_YEAR) %>";
	
	switch (xDateJyoken) {
	    case "<% = P_CON_DATEKIKAN_DATEKUBUN_NENDO %>":   <%' 対象期間 日付指定区分(年度) '%>
        xMin = $("#idMinYear_Nendo").val();
	    asSetYearOption(xMin, xMax);
        //年度初期値をセット
		$("#dateTaishoDateFrom_Y").val($("#hidTaishoDateFrom_DefaultNendo").val());
		$("#dateTaishoDateTo_Y").val($("#hidTaishoDateTo_DefaultNendo").val());
		break;
	case "<% = P_CON_DATEKIKAN_DATEKUBUN_GATSUDO %>": <%' 対象期間 日付指定区分(月度) '%>
        xMin = $("#idMinYear_Gatsudo").val();
	    asSetYearOption(xMin, xMax);
	    //月度初期値をセット
	    $("#dateTaishoDateFrom_Y").val($("#hidTaishoDateFrom_DefaultGatsudo").val().substr(0,4));
		$("#dateTaishoDateFrom_M").val($("#hidTaishoDateFrom_DefaultGatsudo").val().substr(5,2));
		$("#dateTaishoDateTo_Y").val($("#hidTaishoDateTo_DefaultGatsudo").val().substr(0,4));
		$("#dateTaishoDateTo_M").val($("#hidTaishoDateTo_DefaultGatsudo").val().substr(5,2));
		break;
	case "<% = P_CON_DATEKIKAN_DATEKUBUN_WEEK %>":    <%' 対象期間 日付指定区分(週) '%>
        xMin = $("#idMinYear_Week").val();
	    asSetYearOption(xMin, xMax);
	    //週初期値をセット
	    $("#dateTaishoDateFrom_Y").val($("#hidTaishoDateFrom_DefaultNendo").val().substr(0,4));
		$("#dateTaishoDateFrom_WeekCount").val($("#hidTaishoDateFrom_DefaultSyuCd").val().substr(4,2)-0);
		$("#dateTaishoDateTo_Y").val($("#hidTaishoDateTo_DefaultNendo").val().substr(0,4));
		$("#dateTaishoDateTo_WeekCount").val($("#hidTaishoDateTo_DefaultSyuCd").val().substr(4,2)-0);
		break;
	case "<% = P_CON_DATEKIKAN_DATEKUBUN_DATE %>":    <%' 対象期間 日付指定区分(日) '%>
        xMin = $("#idMinYear_Day").val();
	    asSetYearOption(xMin, xMax);
	    //日付初期値をセット
	    $("#dateTaishoDateFrom_Y").val($("#hidTaishoDateFrom_DefaultDay").val().substr(0,4));
		$("#dateTaishoDateFrom_M").val($("#hidTaishoDateFrom_DefaultDay").val().substr(5,2));
		$("#dateTaishoDateFrom_D").val($("#hidTaishoDateFrom_DefaultDay").val().substr(8,2));
		$("#dateTaishoDateTo_Y").val($("#hidTaishoDateTo_DefaultDay").val().substr(0,4));
		$("#dateTaishoDateTo_M").val($("#hidTaishoDateTo_DefaultDay").val().substr(5,2));
		$("#dateTaishoDateTo_D").val($("#hidTaishoDateTo_DefaultDay").val().substr(8,2));
        //カレンダの更新
		apTaishoDateFrom.minYear = xMin;
		apTaishoDateFrom.maxYear = xMax;
		apTaishoDateTo.minYear = xMin;
		apTaishoDateTo.maxYear = xMax;
		apTaishoDateFrom.setWeekName();
		apTaishoDateTo.setWeekName();
		break;
	}

    <%' "～"の表示制御 '%>
	asjDispControl_TaishoDate_Tilde();
}


<%
'************************************************************************
'*	JS関数名    : asjChangeRdoDateKikan
'*	機能概要    : 対象期間の範囲指定区分の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function asjChangeRdoDateKikan() {

    switch ($("input[name=rdoDateKikan]:checked").val()) {
        case "<% cwStr(P_CON_DATEKIKAN_TANJITSU) %>": // 単
            $("*[name=dateTaishoDateTo]").attr("disabled", true);
            $("#imgTaishoDateTo_Calender").hide();
            $("#imgTaishoDateTo_Calender_Disable").show();
            break;
        case "<% cwStr(P_CON_DATEKIKAN_HANNI) %>": // 範囲
            $("*[name=dateTaishoDateTo]").removeAttr("disabled");
            $("#imgTaishoDateTo_Calender").show();
            $("#imgTaishoDateTo_Calender_Disable").hide();
            break;
    }

    <%' 対象期間区分が"週"であった場合は、週範囲ラベルの再計算&再表示処理を行う '%>
	if ($("input[name=rdoDateJyoken]:checked").val() == "<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_WEEK) %>") {
	    afLoadWeek();
	}else{

	}

    <%' "～"の表示制御 '%>
	asjDispControl_TaishoDate_Tilde();
}

<%
'************************************************************************
'*	JS関数名    : asjDispControl_TaishoDate_Tilde
'*	機能概要    : 対象期間の「～」ラベルの表示制御
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function asjDispControl_TaishoDate_Tilde(){
	if( $("input[name=rdoDateJyoken]:checked").val() == "<% cwStr(P_CON_DATEKIKAN_DATEKUBUN_WEEK) %>" ||
                     $("input[name=rdoDateKikan]:checked").val() == "<% cwStr(P_CON_DATEKIKAN_HANNI) %>") {
		$("#lblTaishoDate_Tilde").show();  // 範囲指定または週を選択
	}else{
	    $("#lblTaishoDate_Tilde").hide();  // 単日指定
	}
}

<%
'************************************************************************
'*	JS関数名    : afLoadWeek
'*	機能概要    : 週CD変更時、開始日付or終了日付を再表示する
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.22  新規作成 by 佐藤
'*  更新履歴	: Rev 16.8.18  No.16_021 売上データダウンロードの汎用項目追加（#218) by 藤本
'************************************************************************
%>
function afLoadWeek(){
var xLoadFrom
var xLoadTo
var xVal
var xDateWeekLast
var weekdaysShort = ["(日)","(月)","(火)","(水)","(木)","(金)","(土)"]

	xLoadFrom = "#lblTaishoDateFrom_WeekFirstDate"
	xLoadTo   = "#lblTaishoDateTo_WeekLastDate"

	<%'週CDFrom チェック'%>
	xVal = $("#dateTaishoDateFrom_WeekCount").val()
	
    <%'指定できる範囲の数値以外であれば計算不能のためfalseで終了'%>
	if (!(xVal > 0  && xVal < 54)) {
		$(xLoadFrom).text('');
		$(xLoadTo).text('');
		return false;		
	}
		
    <%'週CDTo  チェック(範囲指定の場合のみ)'%>
	if ($("input[name=rdoDateKikan]:checked").val() == <% cwStr(P_CON_DATEKIKAN_HANNI) %>) {
		xVal = $("#dateTaishoDateTo_WeekCount").val()


        <%'指定できる範囲の数値以外であれば計算不能のためfalseで終了'%>
		if (!(xVal > 0  && xVal < 54)) {
		    $(xLoadFrom).text('');
		    $(xLoadTo).text('');
			return false;		
		}		
	}

    var xDateWeekFirst = afGetWeekFirstDate($("#dateTaishoDateFrom_Y").val()
                                           ,<% cwStr(apintNendoFlg) %>
                                           ,$("#dateTaishoDateFrom_WeekCount").val()
                                           ,"<% cwStr(apstrShonichi) %>"
                                           ,<% cwStr(apintShoyobi-1) %>)

    var xTempDate = new Date(xDateWeekFirst);
    $("#hidTaishoDateFrom_WeekFirstDate").val(xDateWeekFirst);
    $("#lblTaishoDateFrom_WeekFirstDate").text(xDateWeekFirst.substr(0,4) + "年"
                                             + xDateWeekFirst.substr(5,2) + "月" 
                                             + xDateWeekFirst.substr(8,2) + "日" 
                                             + weekdaysShort[xTempDate.getDay()]);

    if( $("input[name=rdoDateKikan]:checked").val() == "<% cwStr(P_CON_DATEKIKAN_TANJITSU) %>" ){
        <%'単日指定であれば、Fromから週最終日を算出する'%>
        xDateWeekLast = afGetWeekLastDate($("#dateTaishoDateFrom_Y").val()
                                         ,<% cwStr(apintNendoFlg) %>
                                         ,$("#dateTaishoDateFrom_WeekCount").val()
                                         ,"<% cwStr(apstrShonichi) %>"
                                         ,<% cwStr(apintShoyobi-1) %>)
    }else{
        <%'範囲指定であれば、Toから週最終日を算出する'%>
        xDateWeekLast = afGetWeekLastDate($("#dateTaishoDateTo_Y").val()
                                         ,<% cwStr(apintNendoFlg) %>
                                         ,$("#dateTaishoDateTo_WeekCount").val()
                                         ,"<% cwStr(apstrShonichi) %>"
                                         ,<% cwStr(apintShoyobi-1) %>)
    }

    var xTempDate = new Date(xDateWeekLast);
    $("#hidTaishoDateTo_WeekLastDate").val(xDateWeekLast);
    $("#lblTaishoDateTo_WeekLastDate").text(xDateWeekLast.substr(0,4) + "年" 
                                          + xDateWeekLast.substr(5,2) + "月"
                                          + xDateWeekLast.substr(8,2) + "日" 
                                          + weekdaysShort[xTempDate.getDay()]);
	
}


<%
'************************************************************************
'*	JS関数名    : afGetWeekLastDate
'*	機能概要    : 対象年度週よりその週の最終日を返す
'*	引数        : vNendo       : 年度(yyyy)
'*	引数        : vNendoFlg    : 年度ﾌﾗｸﾞ(M_企業.年度ﾌﾗｸﾞ)
'*	            : vWeekCnt     : 第n週
'*	            : vSyuShonichi : 週初日(M_企業.週初日)(mm/dd)
'*	            : vSyuShoyobi  : 週初曜日(M_企業.週初曜日-1)(n)
'*	戻り値      : 週最終日(yyyy/mm/dd)
'*	備考        : ※週初曜日-1は、JavaScriptの週の定数がVBの週定数より1ずつ少ないため
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function afGetWeekLastDate(vNendo,vNendoFlg,vWeekCnt,vSyuShonichi,vSyuShoyobi){
    var xLastDate = afGetWeekFirstDate(vNendo,vNendoFlg,vWeekCnt,vSyuShonichi,vSyuShoyobi);
    return cfDateAdd('d',6,xLastDate).substr(0,10)
}

<%
'************************************************************************
'*	JS関数名    : afGetWeekFirstDate
'*	機能概要    : 対象年度週よりその週の初日を返す
'*	引数        : vNendo       : 年度(yyyy)
'*	引数        : vNendoFlg    : 年度ﾌﾗｸﾞ(M_企業.年度ﾌﾗｸﾞ)
'*	            : vWeekCnt     : 第n週
'*	            : vSyuShonichi : 週初日(M_企業.週初日)(mm/dd)
'*	            : vSyuShoyobi  : 週初曜日(M_企業.週初曜日-1)(n)
'*	戻り値      : 週初日(yyyy/mm/dd)
'*	備考        : ※週初曜日-1は、JavaScriptの週の定数がVBの週定数より1ずつ少ないため
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function afGetWeekFirstDate(vNendo,vNendoFlg,vWeekCnt,vSyuShonichi,vSyuShoyobi){
        
    if( vSyuShonichi != "01/01" ){
        vNendo = vNendo - vNendoFlg
    }
    //年度初週初日---------------------------
    var xNendoSyuFirstDay = new Date(vNendo + "/" + vSyuShonichi) ;
    var xSyushonichi_Sabun = xNendoSyuFirstDay.getDay() - vSyuShoyobi

    switch(true){
        case xSyushonichi_Sabun > 0:
            xNendoSyuFirstDay.setDate(xNendoSyuFirstDay.getDate() - xSyushonichi_Sabun);
            break;
        case xSyushonichi_Sabun < 0:
            xNendoSyuFirstDay.setDate(xNendoSyuFirstDay.getDate() - (7 - ( vSyuShoyobi - xNendoSyuFirstDay.getDay())));
            break;
    }
    var xTaishoSyuFirstDay = new Date(xNendoSyuFirstDay);
    xTaishoSyuFirstDay.setDate(xTaishoSyuFirstDay.getDate() + (vWeekCnt-1) * 7);
    
    return xTaishoSyuFirstDay.getFullYear() + "/" + ("0" + (xTaishoSyuFirstDay.getMonth()+1)).slice(-2) + "/" + ("0" + xTaishoSyuFirstDay.getDate()).slice(-2);
}

<%
'************************************************************************
'*	JS関数名    : asChangeMenuCodeShiteiMethod
'*	機能概要    : ﾒﾆｭｰコード・指定方法の変更時処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.7.22  新規作成 by 佐藤
'************************************************************************
%>
function asChangeMenuCodeShiteiMethod() {


	var xMenuCodeShiteiMethod = $("input[name=rdoMenu]:checked").val();
	
	switch (xMenuCodeShiteiMethod) {
	
	//【値指定】【前方一致】
	case "<% = G_CON_SHITEI_METHOD_VALUE %>":
	case "<% = G_CON_SHITEI_METHOD_PREFIX_SEARCH %>":

		$("#txtMenuCode_To").attr("disabled", "disabled");
		$("#txtMenuCode_To").addClass("txtDisabled");
	
		$("#txtMenuCode_From").show();
		$("#txtMenuCode").hide();
		
		
		break;
		
	//【範囲指定】
	case "<% = G_CON_SHITEI_METHOD_RANGE %>": 

		$("#txtMenuCode_To").removeAttr("disabled");
		$("#txtMenuCode_To").removeClass("txtDisabled");

		$("#txtMenuCode_From").show();
		$("#txtMenuCode").hide();
		break;
		
	//【複数指定】
	case "<% = G_CON_SHITEI_METHOD_MULTIPLE %>": 

		$("#txtMenuCode_To").attr("disabled", "disabled");
		$("#txtMenuCode_To").addClass("txtDisabled");

		$("#txtMenuCode_From").hide();
		$("#txtMenuCode").show();
		
		break;
	}
}

<%'
'************************************************************************
'*  JS関数名    : asDownloadFile_DownloadExecuteHistoryLayer
'*  機能概要    : ダウンロード実行履歴レイヤでのダウンロード処理
'*  引数        : vstrShoriId : 処理ID
'*  備考        : 無し
'*  更新履歴	: Rev 16.8.18  新規作成 by 藤本
'************************************************************************
%>
function asDownloadFile_DownloadExecuteHistoryLayer(vstrShoriId) {
    frmDownload_DownloadExecuteHistoryLayer.strShoriId.value = vstrShoriId;
    frmDownload_DownloadExecuteHistoryLayer.submit();
}


<%'
'************************************************************************
'*  JS関数名    : afjCheckSanshoExec
'*  機能概要    : 参照期間取得を行うかのチェック
'*  引数        : vstrShoriId : 処理ID
'*  備考        : 無し
'*  更新履歴	: Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 新規作成 by 江崎
'************************************************************************
%>
function afjCheckSanshoExec(vIdSel) {

    <%' 企業が選択されている場合と企業セレクタが存在しない場合は処理を行わない ' %>
    if (!(($("#idKigyoSelector").val()  == undefined) || ($("#idKigyoSelector").val() == "0"))) {
        return false;
    }
    if (vIdSel != "") {    
        <%' 対象セレクタが選択されていない場合は処理を行わない ' %>
        if ($("#" + vIdSel).val() == null) {
            return false;
        }
    }

    <%' セレクトボックスで選択した値が前選択した値と同じだったら、処理を行わない ' %>
    if ($("#idSanshoSel").val() == $("#" + vIdSel).val()) {
        return false;
    }

    return true;
}

<%'
'************************************************************************
'*  JS関数名    : asDispSanshoDate
'*  機能概要    : 参照日付取得処理(ajax)
'*  引数        : vstrSelId : 選択SelectId
'*  備考        : FCｼﾞｰ、ｻﾞｰ、SVRのときのみ(管理者を除く)
'*  更新履歴    : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
%>
function asDispSanshoDate(vstrSelId) {
    var xDataMap;
    var xSelData;
    var xValue;
    var xEditDate;

    <%' ajaxWait画像を表示 '%>
    $("#Ajax_divWait").show();

    <%' 参照日付表示エリアをクリア '%>
    $("#idSanshoArea").html("");

    <%' セレクトボックスにて選択していた値を隠し項目に入れておく(複数起動チェック用) '%>
    <%' (同じ値が入っていた場合は処理を行わないようにするため。) '%>
    $("#idSanshoSel").val($("#" + vstrSelId).val());

    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["strLogName"] = "<% cwStr(apstrPGID) %>"

    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "asDispSanshoDate"
        ,url        : "../tafa60/sanshoAjax_disp.asp"
        ,data       : xDataMap
        ,procid     : "<% Response.Write SESSION("PROCID") %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%' 履歴レイヤを更新 '%>
            if (json.strSanshoString) {
                $("#idSanshoArea").html(json.strSanshoString);
            }
            var xDateJyoken = $("input[name=rdoDateJyoken]:checked").val();
            var xSanshoNendo = json.strSanshoNendo;
            var xSanshoGatudo = json.strSanshoGatudo;
            var xSanshoDay = json.strSanshoDay;
            switch (xDateJyoken) {
                case "<% = P_CON_DATEKIKAN_DATEKUBUN_NENDO %>":   <%' 対象期間 日付指定区分(年度) '%>
                    <%' 年度初期値をセット '%>
                    $("#hidTaishoDateFrom_DefaultNendo").val($("#dateTaishoDateFrom_Y").val());
                    $("#hidTaishoDateTo_DefaultNendo").val($("#dateTaishoDateTo_Y").val());
                    break;
                case "<% = P_CON_DATEKIKAN_DATEKUBUN_GATSUDO %>": <%' 対象期間 日付指定区分(月度) '%>
                    <%' 月度初期値をセット '%>
                    xEditDate = $("#dateTaishoDateFrom_Y").val() + '/' + $("#dateTaishoDateFrom_M").val();
                    $("#hidTaishoDateFrom_DefaultGatsudo").val(xEditDate);
                    xEditDate = $("#dateTaishoDateTo_Y").val() + '/' + $("#dateTaishoDateTo_M").val();
                    $("#hidTaishoDateTo_DefaultGatsudo").val(xEditDate);
                    break;
                case "<% = P_CON_DATEKIKAN_DATEKUBUN_WEEK %>":    <%' 対象期間 日付指定区分(週) '%>
                    <%' 週初期値をセット '%>
                    $("#hidTaishoDateFrom_DefaultNendo").val($("#dateTaishoDateFrom_Y").val());
                    xEditDate = $("#dateTaishoDateFrom_Y").val() + $("#dateTaishoDateFrom_WeekCount").val();
                    $("#hidTaishoDateFrom_DefaultSyuCd").val(xEditDate);
                    $("#hidTaishoDateTo_DefaultNendo").val($("#dateTaishoDateTo_Y").val());
                    xEditDate = $("#dateTaishoDateTo_Y").val() + $("#dateTaishoDateTo_WeekCount").val();
                    $("#hidTaishoDateTo_DefaultSyuCd").val(xEditDate);
                    break;
                case "<% = P_CON_DATEKIKAN_DATEKUBUN_DATE %>":    <%' 対象期間 日付指定区分(日) '%>
                    <%' 日付初期値をセット '%>
                    xEditDate = $("#dateTaishoDateFrom_Y").val() + '/' + $("#dateTaishoDateFrom_M").val() + '/' + $("#dateTaishoDateFrom_D").val();
                    $("#hidTaishoDateFrom_DefaultDay").val(xEditDate);
                    xEditDate = $("#dateTaishoDateTo_Y").val() + '/' + $("#dateTaishoDateTo_M").val() + '/' + $("#dateTaishoDateTo_D").val();
                    $("#hidTaishoDateTo_DefaultDay").val(xEditDate);
                    break;
            }

            <%' 年度・月度・日の最小年をセット '%>
            $("#idMinYear_Nendo").val(xSanshoNendo.substring(0, 4));
            $("#idMinYear_Gatsudo").val(xSanshoGatudo.substring(0, 4));
            $("#idMinYear_Day").val(xSanshoDay.substring(0, 4));

            <%' 対象期間の再作成・初期値をhidden値をもとにセット '%>
            asSetDefaultValue_TaishoKikan();
        }
        ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
            <%' ajaxWait画面非表示化 '%>
            $("#Ajax_divWait").hide();
            <%' ajaxエラー '%>
            asShowMessage("<% Response.Write MSG_ERR001 %>");
            <%If apblnDebugMode Then%>
            <%'エラー内容を明細部に表示 '%>
            $("#divMeisai").html(jqXHR.responseText);
            $("#divMeisai").show();
            <%End If%>
            }
        ,complete   : function(jqXHR, textStatus) { // 共通後処理
            <%' ajaxWait画面非表示化 '%>
            $("#Ajax_divWait").hide();
        }
    });

}

<%'
'************************************************************************
'*  JS関数名    : asSetYearOption
'*  機能概要    : 対象年のSelectBox再作成
'*  引数        : vMin : 最小値
'*	            : vMax : 最大値
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
%>
function asSetYearOption(vMin, vMax) {

    <%' 管理者ログイン以外、セレクトボックス再作成 ' %>
    <% If Trim(Session("ComType")) <> CON_ASPIT Then %>

        // OPTION文字列の作成
        var xOption = [];
        for (i=vMin; i<=vMax; i++) {
            xOption.push("<option value='" + i + "'>" + i + "</option>");
        }
        // 作成した文字列の返却
        $("#dateTaishoDateFrom_Y").html(xOption.join(""));
        $("#dateTaishoDateTo_Y").html(xOption.join(""));

    <% End If %>

}
<%'
'************************************************************************
'*  JS関数名    : asGetSanshoKikan
'*  機能概要    : ダウンロード実行前、参照期間のチェックを行う
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
%>
function asGetSanshoKikan(){

    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow()

    var xDataMap = apKensakuParameter.getDataMap();
    xDataMap["strLogName"] = "<% cwStr(apstrPGID) %>"
    <%' Ajax実行 '%>
    csAspitAjaxJSON({
        name       : "afChkSanshoKikan"
        ,url        : "../tafa60/download_ChkSanshoKikan_Ajax.asp"
        ,data       : xDataMap
        ,procid     : "<% Response.Write SESSION("PROCID") %>"
        ,success    : function(json, textStatus, jqXHR) { // 正常系処理
            <%'  '%>
            if (json.strMessage) {
                <%' レイヤーを表示 '%>
                afShowLayer("divDownloadExecuteHistoryLayer");
                var xHtml = "<div class='forMessage' style='width:100%; text-align:center; margin-top:20px;'>" + json.strMessage + "</div>";
                $("#idDownloadExecuteHistoryMeisai").html(xHtml);
                apPopUpLayer = "divDownloadExecuteHistoryLayer";
                $("#idSanshoSel").val("");
            } else {
                <% 'ダウンロード実行処理へ '%>
                asStartDownload();
            }
        }
    ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
        <%' ajaxエラー '%>
        asShowMessage("<% Response.Write MSG_ERR001 %>");
        <%If apblnDebugMode Then%>
        <%'エラー内容を明細部に表示 '%>
        $("#divMeisai").html(jqXHR.responseText);
        $("#divMeisai").show();
        <%End If%>
        }
    ,complete   : function(jqXHR, textStatus) { // 共通後処理
        <%' ajaxWait画面非表示化 '%>
        afAjaxWaitHide();
    }
    });
}
<%
'************************************************************************
'*	JS関数名    : asSetClearValue_TaishoKikan
'*	機能概要    : 対象期間を起動時の状態に戻す
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴	: Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'************************************************************************
%>
function asSetClearValue_TaishoKikan(){
    var xDateJyoken = $("input[name=rdoDateJyoken]:checked").val();
	
    switch (xDateJyoken) {
        case "<% = P_CON_DATEKIKAN_DATEKUBUN_NENDO %>":   <%' 対象期間 日付指定区分(年度) '%>
            $("#hidTaishoDateFrom_DefaultNendo").val($("#hidTaishoDateFrom_ClearNendo").val());
            $("#hidTaishoDateTo_DefaultNendo").val($("#hidTaishoDateTo_ClearNendo").val());
            break;
        case "<% = P_CON_DATEKIKAN_DATEKUBUN_GATSUDO %>": <%' 対象期間 日付指定区分(月度) '%>
            $("#hidTaishoDateFrom_DefaultGatsudo").val($("#hidTaishoDateFrom_ClearGatsudo").val());
            $("#hidTaishoDateTo_DefaultGatsudo").val($("#hidTaishoDateTo_ClearGatsudo").val());
            break;
        case "<% = P_CON_DATEKIKAN_DATEKUBUN_WEEK %>":    <%' 対象期間 日付指定区分(週) '%>
            $("#hidTaishoDateFrom_DefaultNendo").val($("#hidTaishoDateFrom_DefaultNendo").val());
            $("#hidTaishoDateFrom_DefaultSyuCd").val($("#hidTaishoDateFrom_ClearSyuCd").val());
            $("#hidTaishoDateTo_DefaultNendo").val($("#hidTaishoDateTo_ClearNendo").val());
            $("#hidTaishoDateTo_DefaultSyuCd").val($("#hidTaishoDateTo_ClearSyuCd").val());
            break;
        case "<% = P_CON_DATEKIKAN_DATEKUBUN_DATE %>":    <%' 対象期間 日付指定区分(日) '%>
            $("#hidTaishoDateFrom_DefaultDay").val($("#hidTaishoDateFrom_ClearDay").val());
            $("#hidTaishoDateTo_DefaultDay").val($("#hidTaishoDateTo_ClearDay").val());
            break;
    }
}

//-->
</script>
<%
End Sub 
%>