<!-- Rev 25.4.2 vbs_html.asp -->
<%
'************************************************************************
'*  ファイル名  : vbs_html.asp
'*  機能概要    : 共通HTML関数
'*  備考        : 
'*  更新履歴    : Rev 11.5.11  新規作成 by 鈴木
'*              : Rev 13.9.9   デバッグモード向け改修 by 吉村
'*              : Rev 13.10.29 項目説明用DIVを追加 by 吉村
'*              : Rev 14.4.14  新しいjQueryライブラリに対応 by 吉村
'*              : Rev 14.5.15  定数を移動 by 吉村
'*              : Rev 14.7.4   Includeを関数化し、呼び出し回数を削減 by 山村
'*              : Rev 14.7.7   ajax化に伴い、vbs_html_description.aspのINCLUDE自体を廃止 by 吉村
'*              : Rev 15.3.6   モバイルデバイス向けに数値入力表示CSSを追加 by 吉村
'*              : Rev 15.3.26  Cookieの単一キー対応（FixKey）関連関数追加 by 八太
'*              : Rev 15.5.27  Enterボタン追加 by 安田
'*              : Rev 15.6.22  デバイス判定対応 by 樋野
'*              : Rev 15.11.24 js_check.jsにcfValidateSelected追加 by 吉村
'*              : Rev 16.3.16  js_common.jsにcfEqMSIE8or9or10追加などレイヤ拝啓サイズ調整対応 by 吉村
'*              : Rev 16.3.25  js_input_number_ie5.jsの新規追加 by 吉村
'*              : Rev 16.7.6   ＋/－ボタンを－ボタンに修正 by 末永
'*              : Rev 16.9.6   No.16_028 スマホ一発発注　他 簡単ログオン時の「メニューに戻る」URL修正 by 吉村
'*              : Rev 16.11.2  No.16_028 スマホ一発発注　他 簡単ログオン時の「メニューに戻る」画像修正・簡単ログオンリンク画面からの遷移時はヘルプ非表示 by 吉村
'*              : Rev 16.11.18 js_common.jsにおける関数csAspitAjaxJSON内のtypoバグ修正 by 吉村
'*              : Rev 16.12.19 js_common.jsにファイルアップロード部品「cfCreateUploaderObj」追加 by 吉村
'*              : Rev 16.12.27 csCommonCommandButtonBySpecificInfoを追加 by 吉村
'*              : Rev 17.1.19  js_check.jsにテキスト行数チェック関数追加 by 吉村
'*              : Rev 17.1.26  No.16_055 iOS10対応(js_input_number.jsの閉じるボタンの押下時処理およびEnterボタンのタッチ時処理について修正 by 藤本
'*              : Rev 17.2.1   ヘルプ画像ファイルの存在チェックによる表示制御追加 by 力久
'*              : Rev 17.2.27  js_common.jsに端数計算処理関数追加 by 吉村
'*              : Rev 17.3.28  js_common.jsの端数計算処理関数でdecimal.jsを使うように修正（誤差対策） by 吉村
'*              : Rev 17.3.29  案件No.16_074による銀行・銀行支店セレクト追加対応 by 吉村
'*              :              ・<div id="idPopupBackgroundWrapperThird">を追加
'*              :              ・JavaScript関数「cfOpenPopupAtLevel」、「cfClosePopupAtLevel」を追加
'*              : Rev 17.4.17  js_common.jsのcsSetPopupSizeで１段目・２段目・３段目全て同じサイズに調整するように修正 by 吉村
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】js_message.jsへメッセージ追加 by 吉村
'*              : Rev 17.5.11  js_check.jsの関数に項目名が渡せるように修正。またメッセージに「。」を追加 by 吉村
'*              : Rev 17.8.22  No.17_039 【タイムアウト・内部エラー改善】仕入実績DL 検索レイヤ(deferred版)用<div>を追加 by 吉村
'*              : Rev 17.10.5  No.17_050 商品データ照会専用エラー画面対応 by 松尾
'*              : Rev 18.1.16  【保守対応】JavaScript関数「cfValidateIsHankaku_ById」の引数渡しミスを修正 by 末永
'*              : Rev 18.7.5   【ASPIT要望】『ヘルプ』ボタンの画像変更（『ヘルプ』→『マニュアル』）対応（help-2713） by 末永
'*              : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*              : Rev 20.2.5   No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 20.8.17  No.33 【インテック様案件】メニュー刷新に伴うリダイレクト処理追加（s-982） by 鈴木
'*              : Rev 21.3.19  【保守対応】No.236 ダブルタップによる拡大無効対応(help-6513) by tamura
'*              : Rev 21.10.27 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-3 by 吉村
'*              : Rev 21.11.5  【保守対応】No.236 ダブルタップによる拡大無効対応(help-6513) by 吉村
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21&29 by 吉村
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161)  by 川上
'*              : Rev 23.4.26  V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 吉村
'*              : Rev 24.8.2  V2A9-856 iOS17・Android13対応（s-1248）by 高栁
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'*              : Rev 24.9.13  V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 吉村
'*              : Rev 25.4.2   V2A9-1095 チャットボット、Fullstarのユーザー名連携の改修 （s-1358） by 吉村
'*              : Rev 25.7.1   V2A9-1095 チャットボット、Fullstarのユーザー名連携の改修 （s-1358） by 吉村
'************************************************************************

'jQueryのバージョン指定用定数(vbs_const.aspから移動)
	Const G_CON_VERSION4JQUERY_OLD			 = 0	'既存の古いバージョン（jquery-1.5.1）
	Const G_CON_VERSION4JQUERY_IE8_PREVIOUS	 = 1	'IE8以前をサポートするバージョン（jquery-1.11.0）
	Const G_CON_VERSION4JQUERY_IE9_ORLATER	 = 2	'IE9以降のバージョンバージョン（jquery-2.1.0）
	
'Cookieの使用方法定義
	Const G_CON_COOKIE_DEVIDE		= 0        '分割キータイプ（キー削減前版）
	Const G_CON_COOKIE_FIXKEY		= 1        '固定キータイプ（キー削減対応版）
	Dim agCookieType
	agCookieType = G_CON_COOKIE_DEVIDE

Sub csIncludeCommonCssHtmlHeader()
'************************************************************************
'*  関数名      : Sub csIncludeCommonCssHtmlHeader()
'*  機能概要    : 共通CSSインクルードを行うHTMLヘッダ文を作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.5.11  新規作成 by 鈴木
'*              : Rev 12.1.26  電話番号自動化の無効 by 西野
'*              : Rev 15.3.6   モバイルデバイス向けに数値入力表示CSSを追加 by 吉村
'************************************************************************
%>

<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<meta name="format-detection" content="telephone=no">
<link rel="StyleSheet" type="text/css" href="<% = COMMON_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = COMMON_SEARCH_CSS %>">
<%  If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Or cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
<link rel="StyleSheet" type="text/css" href="<% = INPUT_NUMBER_CSS %>">
<%  End If
End Sub

'************************************************************************
'* ★csIncludeCommonJavaScript系関数の使い分けについて
'* 
'* 以下の４つの関数は説明の通り使い分けること
'* ・csIncludeCommonJavaScriptHtml
'*                     ：ドキュメントモード「Edge」＆Cookieキー削減なし版
'* ・csIncludeCommonJavaScriptHtml_FixkeyCookie
'*                     ：ドキュメントモード「Edge」＆Cookieキー削減対応版
'* ・csIncludeCommonJavascriptHtmlHeader
'*                     ：ドキュメントモード「IE=5」＆Cookieキー削減なし版
'* ・csIncludeCommonJavascriptHtmlHeader_FixkeyCookie
'*                     ：ドキュメントモード「IE=5」＆Cookieキー削減対応版
'* ★上記４つはどれか１つだけを呼び出すこと。
'************************************************************************

Sub csIncludeCommonJavaScriptHtml()
'************************************************************************
'*  関数名      : Sub csIncludeCommonJavaScriptHtml
'*  機能概要    : 共通Javascriptインクルードを行うHTML文を作成
'*  引数        : 無し
'*  備考        : ドキュメントモード「Edge」＆Cookieキー削減なし版
'*              : 詳細は「★csIncludeCommonJavaScript系関数の使い分けについて」を参照
'*              : 注）IE8以前：jQuery 1.11.0
'*              :     IE9以降：jQuery 2.1.0
'*  更新履歴    : Rev 14.4.14  新規作成 by 吉村
'************************************************************************
	Dim xUserAgent
	Dim xVersionForJQuery

	xUserAgent = Request.ServerVariables("HTTP_USER_AGENT")
	'Response.Write "<!--HTTP_USER_AGENT [" & Request.ServerVariables("HTTP_USER_AGENT") & "] -->"
	If InStr(xUserAgent, "MSIE 6.0") > 0 Then
		xVersionForJQuery = G_CON_VERSION4JQUERY_IE8_PREVIOUS
	ElseIf InStr(xUserAgent, "MSIE 7.0") > 0 And InStr(xUserAgent, "Trident/7.0") = 0 Then
		xVersionForJQuery = G_CON_VERSION4JQUERY_IE8_PREVIOUS
	ElseIf InStr(xUserAgent, "MSIE 8.0") > 0 Then
		xVersionForJQuery = G_CON_VERSION4JQUERY_IE8_PREVIOUS
	Else
		xVersionForJQuery = G_CON_VERSION4JQUERY_IE9_ORLATER
	End If
	
	Call csIncludeCommonJavaScriptHtml_Main(True, xVersionForJQuery)
End Sub

Sub csIncludeCommonJavaScriptHtml_FixkeyCookie()
'************************************************************************
'*  関数名      : Sub csIncludeCommonJavaScriptHtml_FixkeyCookie
'*  機能概要    : 共通Javascriptインクルードを行うHTML文を作成（Cookie削減対応版）
'*  引数        : 無し
'*  備考        : ドキュメントモード「Edge」＆Cookieキー削減対応版
'*              : 詳細は「★csIncludeCommonJavaScript系関数の使い分けについて」を参照
'*  更新履歴    : Rev 15.3.26  Cookieの単一キー対応（FixKey）新規作成 by 八太
'************************************************************************
	Dim xUserAgent
	Dim xVersionForJQuery
	
	agCookieType = G_CON_COOKIE_FIXKEY
	
	Call csIncludeCommonJavaScriptHtml()
	
End Sub

Sub csIncludeCommonJavascriptHtmlHeader()
'************************************************************************
'*  関数名      : Sub csIncludeCommonJavascriptHtmlHeader()
'*  機能概要    : 共通Javascriptインクルードを行うHTMLヘッダ文を作成
'*  引数        : 無し
'*  備考        : ドキュメントモード「IE=5」＆Cookieキー削減なし版
'*              : 詳細は「★csIncludeCommonJavaScript系関数の使い分けについて」を参照
'*              : js_check.js、js_common.js、js_message.jsの後ろに付加した
'*              : yyyyMMddHHmmはキャッシュ対策。
'*              : 該当JSファイルを更新した場合は修正すること。
'*  更新履歴    : Rev 11.5.11  新規作成 by 鈴木
'*              : Rev 12.2.28  Androidの場合に長押しによる画像保存を禁止 by 鈴木
'*              : Rev 12.3.23  js_common.jsから初期処理を移動 by 吉村
'*              : Rev 15.3.6   モバイルデバイス向けに数値入力表示JSを追加 by 吉村
'*              : Rev 15.11.9  項目説明のレイヤ出現位置不具合を修正
'*              : Rev 16.11.18 typoバグ修正 by 吉村
'*              : Rev 17.10.5  No.17_050 商品データ照会専用エラー画面対応 by 松尾
'*              : Rev 18.1.16  【保守対応】JavaScript関数「cfValidateIsHankaku_ById」の引数渡しミスを修正 by 末永
'*              : Rev 20.2.5   No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************

	Call csIncludeCommonJavascriptHtmlHeaderMain(True)
End Sub

Sub csIncludeCommonJavascriptHtmlHeader_FixkeyCookie()
'************************************************************************
'*  関数名      : Sub csIncludeCommonJavascriptHtmlHeader_FixkeyCookie()
'*  機能概要    : 共通Javascriptインクルードを行うHTMLヘッダ文を作成（Cookie削減対応版）
'*  引数        : 無し
'*  備考        : ドキュメントモード「IE=5」＆Cookieキー削減対応版
'*              : 詳細は「★csIncludeCommonJavaScript系関数の使い分けについて」を参照
'*  更新履歴    : Rev 15.3.26  Cookieの単一キー対応（FixKey）新規作成 by 八太
'************************************************************************
	agCookieType = G_CON_COOKIE_FIXKEY
	Call csIncludeCommonJavascriptHtmlHeader()
End Sub


'************************************************************************
'*  関数名		: Sub csIncludeCommonJavascriptHtmlHeader_ForOld()
'*  機能概要	: 互換用
'************************************************************************
Sub csIncludeCommonJavascriptHtmlHeader_ForOld()
	Call csIncludeCommonJavascriptHtmlHeaderMain(False)
End Sub
'************************************************************************
'*  関数名		: Sub csIncludeCommonJavascriptHtmlHeaderMain()
'*  機能概要	: 共通部分
'************************************************************************
Sub csIncludeCommonJavascriptHtmlHeaderMain(ByVal vCommonT)
	Call csIncludeCommonJavaScriptHtml_Main(vCommonT, G_CON_VERSION4JQUERY_OLD)
End Sub

'************************************************************************
'*  関数名		: Sub csIncludeCommonJavaScriptHtml_Main()
'*  機能概要	: 共通部分
'************************************************************************
Sub csIncludeCommonJavaScriptHtml_Main(ByVal vCommonT, ByVal vVersionForJQuery)
    Call csIncludeCommonJavaScriptHtml_MainByProcId(vCommonT, vVersionForJQuery, SESSION("PROCID"))
End Sub

Sub csIncludeCommonJavaScriptHtml_MainByProcId(ByVal vCommonT, ByVal vVersionForJQuery, ByVal vProcId)
'************************************************************************
'*  関数名      : Sub csIncludeCommonJavaScriptHtml_MainByProcId()
'*  機能概要    : 共通部分
'*  引数        : ByVal vCommonT          : True:通常、False:互換用
'*              : ByVal vVersionForJQuery : 利用jQuery判断＆「IE=5」「IE=Edge」用
'*              : ByVal vProcId           : プログラムID
'************************************************************************
    Dim useChatbot
    Dim useFullstar
    Dim chatbotId
    Dim fullstarId
    Dim userTypeName
    useChatbot = False
    useFullstar = False
    chatbotId = ""
    fullstarId = ""
    Select Case SESSION("ComType")
    Case CON_ASPIT
        userTypeName = "システム管理者"
    Case CON_SIIRE
        userTypeName = "仕入先"
    Case CON_HONBU
        userTypeName = "企業本部"
    Case CON_TENPO
        userTypeName = "企業店舗"
    Case CON_SV
        userTypeName = "ＳＶＲ"
    Case CON_MAKERKBN
        userTypeName = "メーカー"
    Case CON_SEIKYU_ONLY
        userTypeName = "請求のみ利用"
    End Select
    Call csGetUseServices(vProcId, useChatbot, useFullstar, chatbotId, fullstarId)
%>
<% Select Case vVersionForJQuery %>
<% Case G_CON_VERSION4JQUERY_IE8_PREVIOUS %>
<script type="text/javascript" src="../../../food/common/javascript/jquery-1.11.0.min.js"></script>
<script type="text/javascript" src="../../../food/common/javascript/underscore-1.6.0.min.js"></script>
<script type="text/javascript" src="../../../food/common/javascript/underscore.string-2.3.0.min.js"></script>
<script type="text/javascript" src="../../../food/common/javascript/moment.min.2.5.1.js"></script>
<% Case G_CON_VERSION4JQUERY_IE9_ORLATER %>
<script type="text/javascript" src="../../../food/common/javascript/jquery-2.1.0.min.js"></script>
<script type="text/javascript" src="../../../food/common/javascript/underscore-1.6.0.min.js"></script>
<script type="text/javascript" src="../../../food/common/javascript/underscore.string-2.3.0.min.js"></script>
<script type="text/javascript" src="../../../food/common/javascript/moment.min.2.5.1.js"></script>
<% Case Else %>
<script type="text/javascript" src="../../../food/common/javascript/jquery.js?201211151530"></script>
<% End Select %>
<script type="text/javascript" src="../../../food/common/javascript/decimal-7.1.1.min.js"></script>
<script type="text/javascript" src="../../../food/common/javascript/check.js"></script>
<script type="text/javascript" src="https://view.fullstar10.com/js/review.js"></script>
<%	If vCommonT Then %>
<script type="text/javascript" src="<% = CALENDER_JS %>"></script>
<%	End If %>
<%  If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Or cfEqDeviceType(G_CON_DEVICE_TABLET) Then %>
<%      If vVersionForJQuery = G_CON_VERSION4JQUERY_OLD Then %>
<script type="text/javascript" src="../../../food/common_t/js_input_number_ie5.js?20240802a"></script>
<%      Else %>
<script type="text/javascript" src="../../../food/common_t/js_input_number.js?20170208a"></script>
<%      End If %>
<%  End If %>
<script type="text/javascript" src="../../../food/common_t/js_check.js?20230309b"></script>
<script type="text/javascript" src="../../../food/common_t/js_common.js?Rev=<%= COMMON_T_JS_REVISION %>"></script>
<%  If agCookieType = G_CON_COOKIE_FIXKEY Then %>
<script type="text/javascript" src="../../../food/common_t/js_common_Cookie.js"></script>
<%  End If %>
<script type="text/javascript" src="../../../food/common_t/js_message.js?20170424a"></script>
<script type="text/javascript" language="JavaScript">
<!--

<%	If vCommonT Then %>
agHelpURL = "<% = cfGetHelpURLByProcId(vProcId) %>";
<%	End If %>

agintDeviceType = "<% = Session("DeviceNumber") %>"-0;

$(function(){
	<%' フレームサイズ調整 '%>
	if ($("*[name=fraCategory]", parent.document).size() != 0) {
		if (top.fraCategory.afInitialDisplay != undefined) {
			top.fraCategory.afInitialDisplay();
		}
	}
	<%' ポップアップ背景押下時処理 '%>
	$(".PopupBackgroundWrapper").click(function(){
	    cfClosePopup();
	})
	<%' ポップアップ閉じるオブジェクト押下時処理 '%>
	$(".PopupCloser").click(function(){
	    cfClosePopup();
	})
	<%' 二重目のポップアップ背景押下時処理 '%>
	$(".PopupBackgroundWrapperSecond").click(function(){
	    cfClosePopupSecond();
	})
	<%' 二重目のポップアップ閉じるオブジェクト押下時処理 '%>
	$(".PopupCloserSecond").click(function(){
	    cfClosePopupSecond();
	})
	<%' 三番目のポップアップ背景押下時処理 '%>
	$("#idPopupBackgroundWrapperThird").click(function(){
	    cfClosePopupThird();
	})
<%	If vCommonT Then %>
	<%' ヘルプボタン押下時処理 '%>
	$("#imgHelp").click(function(){
		csjHelp();
	});
	<%' PDF設定ボタン押下時処理 '%>
	$("#imgPdfBase").click(function(){
		csMakePdfDisplay();
		csGetPdfCookie();
	});
<%	End If %>
	<%' ｳｨﾝﾄﾞｳｻｲｽﾞ変更時処理（iOS4以下のiPhoneでは呼ばない） '%>
	<%
	Dim agCallableCsSetPopupSize
		agCallableCsSetPopupSize = True
		If cfEqDeviceType(G_CON_DEVICE_IPHONE) Then
			If InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "OS 3") Then
				agCallableCsSetPopupSize = False
			End If
			If InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "OS 4") Then
				agCallableCsSetPopupSize = False
			End If
		End If
	If agCallableCsSetPopupSize Then %>
	$( window ).resize(function(){
		csSetPopupSize();
	});
	<% End If %>
	<%' ｺﾏﾝﾄﾞ部Widthの設定処理 '%>
	csSetCommandWidth();
	<%' Ajax待機中画像の位置設定処理 '%>
	csSetPositionAjaxWaitImage();
	
	<%' 入力リセットボタン押下時の共通メッセージ '%>
	$("#imgResetCommon").bind("click", function() {if (confirm("検索条件をリセットしてよろしいですか？" ) == true) {afReset();}});
	
    <%'タブレット、スマホでダブルタップによる拡大を禁止。（PHP版 aspit_Food.js 同様。ASP版では強制的に禁止とする。）'%>
    if (!cfEqDeviceType(G_CON_DEVICE_PC)){
        var cLastTouchEnd = 0;
        if (document.documentElement.addEventListener) {
            document.documentElement.addEventListener('touchend', function (event) {
                var cTouchNow = (new Date()).getTime();
                if (cTouchNow - cLastTouchEnd <= 500) {
                    event.preventDefault();
                }
                cLastTouchEnd = cTouchNow;
            }, false);
        }
    }
<%  If useChatbot Then %>
    let CHATBOT_ID = "<% = chatbotId %>";let CHATBOT_LG_ID = "<% = SESSION("ComType") %>_<% = userTypeName %>_<% = SESSION("ComCD") %>_<% = SESSION("ComName") %>_<% = SESSION("LogonId") %>_<% = SESSION("UserName") %>";
    (function (c, n, s) {
        if (c[n] === void 0) {
            c["ULObject"] = n;
            c[n] = c[n] || function () {
                (c[n].q = c[n].q || []).push(arguments);
            };
            c[n].l = 1 * new Date();
            var e = document.createElement("script");
            e.async = 1;
            e.src = s + "/chatbot.js";
            var t = document.getElementsByTagName("script")[0];
            t.parentNode.insertBefore(e, t);
        }
    })(window, "ul_widget", "https://support-widget.userlocal.jp");
    ul_widget("init", {"id": CHATBOT_ID, "lg_id": CHATBOT_LG_ID});
<%  End If %>
<%  If useFullstar Then %>
    let FULLSTAR_ID = "<% = fullstarId %>";
    let FULLSTAR_USER_UUID = "<% = SESSION("ComCD") %>_<% = SESSION("LogonId") %>";
    let FULLSTAR_COMPANY_NAME = "<% = SESSION("ComCD") %>_<% = SESSION("ComName") %>";
    let FULLSTAR_USER_NAME = "<% = SESSION("LogonId") %>";
    let FULLSTAR_USER_EMAIL = "dummy@example.com";
    let FULLSTAR_PLAN_NAME = "plan";
    let FULLSTAR_TAG = "<% = SESSION("ComType") %>_<% = userTypeName %>";
    fs.clear();fs.show(FULLSTAR_ID, FULLSTAR_USER_UUID, { company_name: FULLSTAR_COMPANY_NAME, user_name: FULLSTAR_USER_NAME, user_email: FULLSTAR_USER_EMAIL, plan_name: FULLSTAR_PLAN_NAME, tags: "" });fs.tracking();fs.survey();fs.guide();fs.checklist();fs.tooltip();
<%  End If %>
})
//-->
</script>
<%
End Sub

Sub csGetUseServices(ByVal vProcId, ByRef rUseChatbot, ByRef rUseFullstar, ByRef rChatbotId, ByRef rFullstarId)
'************************************************************************
'*  関数名      : Sub csGetUseServices
'*  機能概要    : サービスが使用可能か否かの取得処理
'*  引数        : ByVal vProcId  [MNT_画面別サービス利用可否].[ProgramId]
'*              : ByRef rUseChatbot  チャットボットが使用可能か否か
'*              : ByRef rUseFullstar Fullstarが使用可能か否か
'*              : ByRef rChatbotId   チャットボットのID
'*              : ByRef rFullstarId  FullstarのID
'*  備考        :
'*              : Rev 24.9.13  V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 吉村
'************************************************************************
    Dim xobjConn
On Error Resume Next
    If vProcId > "" Then
        If LCase(Left(vProcId, 1)) = "g" Then
            'g*系は対象外
            Exit Sub
        End If
        '・DB接続
        Set xobjConn = CreateObject("ADODB.Connection")
        xobjConn.Provider = "SQLOLEDB"
        xobjConn.ConnectionString = DB_CONNECTSTRING_MSSQL
        xobjConn.Open
        If err <> 0 Then
            'DB接続失敗
            Exit Sub
        End If
        Call csGetUseService(xobjConn, vProcId, 1, rUseChatbot, rChatbotId)
        Call csGetUseService(xobjConn, vProcId, 2, rUseFullstar, rFullstarId)
        '・DB接続解放
        xobjConn.Close
        Set xobjConn = Nothing
    End If
End Sub

Sub csGetUseService(ByVal vobjConn, ByVal vProcId, ByVal vService, ByRef rFlag, ByRef rId)
'************************************************************************
'*  関数名      : Sub csGetUseService
'*  機能概要    : 指定サービスが使用可能か否か判定するための存在チェック処理
'*  引数        : ByVal vobjConn DB接続オブジェクト
'*              : ByVal vProcId  [MNT_画面別サービス利用可否].[ProgramId]
'*              : ByVal vService [MNT_画面別サービス利用可否].[サービス区分]（※1:チャットボット、2:Fullstar）
'*              : ByRef rFlag    指定サービスが使用可能か否か
'*              : ByRef rId      指定サービスのID
'*  備考        :
'*              : Rev 24.9.13  V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 吉村
'************************************************************************
    Dim xSql
    Dim xobjCommand
    Dim xobjParameter
    Dim xobjRS
    xSql = "SELECT [利用可否],[サービスID] FROM [MNT_画面別サービス利用可否] WITH(NOLOCK) WHERE [ProgramId] = ? AND [利用者区分] = ? AND [サービス区分] = ?"
    Set xobjCommand = CreateObject("ADODB.Command")
    Set xobjCommand.activeconnection = vobjConn
    xobjCommand.CommandText = xSql
    xobjCommand.CommandType = 1 'adCmdText
    xobjCommand.Prepared = True
    Set xobjParameter = xobjCommand.CreateParameter("Param1", 200, 1, 6, vProcId)
    xobjCommand.Parameters.Append xobjParameter
    Set xobjParameter = xobjCommand.CreateParameter("Param2", 3, 1, 4, SESSION("WK_ComType"))
    xobjCommand.Parameters.Append xobjParameter
    Set xobjParameter = xobjCommand.CreateParameter("Param3", 3, 1, 4, vService)
    xobjCommand.Parameters.Append xobjParameter
    Set xobjRS = xobjCommand.Execute
    If err <> 0 Then
        'DBエラー
        Exit Sub
    End If
    If xobjRS.EOF Then
        'データ無し
        rFlag = False
        rId = ""
    Else
        'データあり
        rFlag = CBool(xobjRS(0))
        rId = Trim(CStr(xobjRS(1)))
    End If
    Set xobjRS = Nothing
    Set xobjParameter = Nothing
    Set xobjCommand = Nothing
End Sub

Sub csCommonDivHtml()
'************************************************************************
'*  関数名      : Sub csCommonDivHtml()
'*  機能概要    : 共通Divを書き出すHTML文を作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.5.11  新規作成 by 鈴木
'*              : Rev 13.10.29 項目説明用DIVを追加 by 吉村
'*              : Rev 15.3.6   モバイルデバイス向けに数値入力表示DIVを追加 by 吉村
'*              : Rev 21.10.27 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-3 by 吉村
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
%>
<%'ポップアップ表示時操作ブロック%>
<div id="idPopupBackgroundWrapper" class="PopupBackgroundWrapper">&nbsp;
</div>

<%'カレンダー表示%>
<div id="divCalender" class="PopupWrapper" style="width:350px; top:0px; left:0px; background-color:white;">
</div>
<%'数値入力表示%>
<div id="divInputNumber" class="PopupWrapper" style="top:0px; left:0px;">
<% Call csCommonDivHtmlInputNumber() %>
</div>

<%'PDF設定画面%>
<div id="divPDF" class="PopupWrapper" style="width:95%; max-width: 800px; top:80px; left:10px; padding:10px; background-color:white;">
</div>

<%'検索レイヤ(deferred版)用%>
<div id="divLayerWrapper1" class="divLayerWrapper"></div>
<div id="divLayerWrapper2" class="divLayerWrapper"></div>
<div id="divLayerWrapper3" class="divLayerWrapper"></div>
<%
End Sub


Sub csCommonDivHtmlSecond()
'************************************************************************
'*  関数名      : Sub csCommonDivHtmlSecond()
'*  機能概要    : 共通Div(二重目)を書き出すHTML文を作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.9.9   新規作成 by 神田
'*              : Rev 13.10.29 項目説明用DIVを追加 by 吉村
'*              : Rev 15.3.6   モバイルデバイス向けに数値入力表示DIVを追加 by 吉村
'*              : Rev 17.3.29  案件No.16_074による銀行・銀行支店セレクト追加対応・idPopupBackgroundWrapperThirdを追加 by 吉村
'*              : Rev 21.10.27 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-3 by 吉村
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
%>
<%'ポップアップ表示時操作ブロック%>
<div id="idPopupBackgroundWrapper" class="PopupBackgroundWrapper">&nbsp;
</div>
<%'ポップアップ表示時操作ブロック%>
<div id="idPopupBackgroundWrapperSecond" class="PopupBackgroundWrapperSecond">&nbsp;
</div>
<%'ポップアップ表示時操作ブロック%>
<div id="idPopupBackgroundWrapperThird" class="PopupBackgroundWrapperThird">&nbsp;
</div>

<%'カレンダー表示%>
<div id="divCalender" class="PopupWrapperSecond" style="width:350px; top:0px; left:0px; background-color:white;">
</div>
<%'数値入力表示%>
<div id="divInputNumber" class="PopupWrapperSecond" style="top:0px; left:0px;">
<% Call csCommonDivHtmlInputNumber() %>
</div>

<%'PDF設定画面%>
<div id="divPDF" class="PopupWrapper" style="width:95%; max-width: 800px; top:80px; left:10px; padding:10px; background-color:white;">
</div>

<%'検索レイヤ(deferred版)用%>
<div id="divLayerWrapper1" class="divLayerWrapper"></div>
<div id="divLayerWrapper2" class="divLayerWrapper"></div>
<div id="divLayerWrapper3" class="divLayerWrapper"></div>
<%
End Sub


Sub csCommonDivHtml_NoFrame()
'************************************************************************
'*  関数名      : Sub csCommonDivHtml_NoFrame()
'*  機能概要    : 共通Divを書き出すHTML文を作成(フレーム無し画面向け)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.5.11  新規作成 by 鈴木
'*              : Rev 13.10.29 項目説明用DIVを追加 by 吉村
'*              : Rev 15.3.6   モバイルデバイス向けに数値入力表示DIVを追加 by 吉村
'************************************************************************
%>
<%'ポップアップ表示時操作ブロック ※divだとwidth100%で少しはみ出るのを回避%>
<table id="idPopupBackgroundWrapper" class="PopupBackgroundWrapper">&nbsp;
<tr><td></td></tr>
</table>

<%'カレンダー表示%>
<div id="divCalender" class="PopupWrapper" style="width:95%; top:0px; left:0px; background-color:white;">
</div>
<%'数値入力表示%>
<div id="divInputNumber" class="PopupWrapper" style="top:0px; left:0px;">
<% Call csCommonDivHtmlInputNumber() %>
</div>

<%'検索レイヤ(deferred版)用%>
<div id="divLayerWrapper1" class="divLayerWrapper"></div>
<div id="divLayerWrapper2" class="divLayerWrapper"></div>
<div id="divLayerWrapper3" class="divLayerWrapper"></div>
<%
End Sub


Sub csCommonDivHtmlSecond_NoFrame()
'************************************************************************
'*  関数名      : Sub csCommonDivHtmlSecond_NoFrame()
'*  機能概要    : 共通Div(二重目)を書き出すHTML文を作成(フレーム無し画面向け)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.9.9   新規作成 by 神田
'*              : Rev 13.10.29 項目説明用DIVを追加 by 吉村
'*              : Rev 15.3.6   モバイルデバイス向けに数値入力表示DIVを追加 by 吉村
'*              : Rev 17.3.29  案件No.16_074による銀行・銀行支店セレクト追加対応・idPopupBackgroundWrapperThirdを追加 by 吉村
'************************************************************************
%>
<%'ポップアップ表示時操作ブロック ※divだとwidth100%で少しはみ出るのを回避%>
<table id="idPopupBackgroundWrapper" class="PopupBackgroundWrapper">&nbsp;
<tr><td></td></tr>
</table>

<%'ポップアップ表示時操作ブロック ※divだとwidth100%で少しはみ出るのを回避%>
<table id="idPopupBackgroundWrapperSecond" class="PopupBackgroundWrapperSecond">&nbsp;
<tr><td></td></tr>
</table>

<%'ポップアップ表示時操作ブロック ※divだとwidth100%で少しはみ出るのを回避%>
<table id="idPopupBackgroundWrapperThird" class="PopupBackgroundWrapperThird">
<tr><td></td></tr>
</table>

<%'カレンダー表示%>
<div id="divCalender" class="PopupWrapperSecond" style="width:95%; top:0px; left:0px; background-color:white;">
</div>
<%'数値入力表示%>
<div id="divInputNumber" class="PopupWrapperSecond" style="top:0px; left:0px;">
<% Call csCommonDivHtmlInputNumber() %>
</div>

<%'検索レイヤ(deferred版)用%>
<div id="divLayerWrapper1" class="divLayerWrapper"></div>
<div id="divLayerWrapper2" class="divLayerWrapper"></div>
<div id="divLayerWrapper3" class="divLayerWrapper"></div>
<%
End Sub


Sub csCommonDivHtmlInputNumber()
'************************************************************************
'*  関数名      : Sub csCommonDivHtmlInputNumber()
'*  機能概要    : 数値入力表示のHTMLを作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.3.6   新規作成 by 吉村
'*              : Rev 15.5.27  Enterボタン追加 by 安田
'*              : Rev 16.7.6   ＋/－ボタンを－ボタンに修正 by 末永
'************************************************************************
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Or cfEqDeviceType(G_CON_DEVICE_TABLET) Then
%>
<div id="inputNumber_Panel">
 <div class="clearfix">
  <div id="inputNumber_NameLabel"></div>
  <div id="inputNumber_btnClose">×</div>
 </div>
 <div class="clearfix">
  <div id="inputNumber_DisplayField">0</div>
 </div>
 <div class="clearfix">
  <div class="inputButton" id="inputNumber_btnClear">c</div>
  <div class="inputButton" id="inputNumber_btnMinus">－</div>
 </div>
 <div class="clearfix">
  <div class="inputButton numberButton" id="inputNumber_btnNumber_7">7</div>
  <div class="inputButton numberButton" id="inputNumber_btnNumber_8">8</div>
  <div class="inputButton numberButton" id="inputNumber_btnNumber_9">9</div>
 </div>
 <div class="clearfix">
  <div class="inputButton numberButton" id="inputNumber_btnNumber_4">4</div>
  <div class="inputButton numberButton" id="inputNumber_btnNumber_5">5</div>
  <div class="inputButton numberButton" id="inputNumber_btnNumber_6">6</div>
 </div>
 <table>
   <tr>
     <td>
       <div class="clearfix">
        <div class="inputButton numberButton" id="inputNumber_btnNumber_1">1</div>
        <div class="inputButton numberButton" id="inputNumber_btnNumber_2">2</div>
        <div class="inputButton numberButton" id="inputNumber_btnNumber_3">3</div>
       </div>
     </td>
     <td rowspan="2">
       <img id="inputNumber_btnEnter" src="<%= G_CON_IMG_BTN_KAKUTEI_OF_INPUTNUMBER%>">
     </td>
   </tr>
   <tr>
     <td>
       <div class="clearfix">
        <div class="inputButton" id="inputNumber_btnNumber_0">0</div>
        <div class="inputButton numberButton" id="inputNumber_btnDot">.</div>
       </div>
     </td>
   </tr>
 </table>
</div>
<%
    End If
End Sub


Sub csCommonCommandButton(ByVal vExeName, ByVal vStartMode, ByVal vSystemId)
'************************************************************************
'*  関数名      : Sub csCommonCommandButton()
'*  機能概要    : 共通コマンドボタン（戻る・閉じる・ヘルプ）を書き出すHTML文を作成
'*  引数        : vExeName:プログラム名称（終了確認用）
'*              : vStartMode:最初の画面遷移時の”Request("hidStartMode")”の値
'*              : vSystemId:ｼｽﾃﾑID（vbs_const.aspの定数）
'*  備考        : こちらは一般画面用。
'*              : Sessionが使えないtbf230等はcsCommonCommandButtonByProcIdを使うように改修。
'*  更新履歴    : Rev 11.5.13  新規作成 by 吉村
'*              : Rev 11.8.12  スマートフォンの場合、ヘルプボタン非表示
'*              : Rev 15.6.22  デバイス判定対応 csCommonCommandButtonByProcIdを呼ぶように修正 by 吉村
'************************************************************************
    Call csCommonCommandButtonByProcId(vExeName, vStartMode, vSystemId, SESSION("PROCID"))
End Sub

Sub csCommonCommandButtonByProcId(ByVal vExeName, ByVal vStartMode, ByVal vSystemId, ByVal vProcId)
'************************************************************************
'*  関数名      : Sub csCommonCommandButtonByProcId()
'*  機能概要    : 共通コマンドボタン（戻る・閉じる・ヘルプ）を書き出すHTML文を作成
'*  引数        : vExeName:プログラム名称（終了確認用）
'*              : vStartMode:最初の画面遷移時の”Request("hidStartMode")”の値
'*              : vSystemId:ｼｽﾃﾑID（vbs_const.aspの定数）
'*              : ByVal vProcId : プログラムID
'*  備考        : 
'*  更新履歴    : Rev 15.6.22  デバイス判定対応 新規作成 by 吉村
'*              : Rev 16.9.6   No.16_028 スマホ一発発注　他 簡単ログオン時の「メニューに戻る」URL修正 by 吉村
'*              : Rev 16.11.2  No.16_028 スマホ一発発注　他 簡単ログオン時の「メニューに戻る」画像修正・簡単ログオンリンク画面からの遷移時はヘルプ非表示 by 吉村
'*              : Rev 16.12.27 No.16_059 レシピPJ(調理工程表) 処理全体を「csCommonCommandButtonBySpecificInfo」に移行 by 吉村
'************************************************************************
    Dim xSpecificInfo
    Set xSpecificInfo = New SpecificInfo
    xSpecificInfo.strId             = vProcId       '固有ID
    xSpecificInfo.lngSystemPortalId = vSystemId     'ポータルシステムID
    xSpecificInfo.strTitleBrowser   = vExeName      'ブラウザのタイトルバーに表示されるタイトル
    xSpecificInfo.blnCompatibleBackToMenu = True    '既存互換のメニューに戻る処理を利用する
    Call csCommonCommandButtonBySpecificInfo(vStartMode, xSpecificInfo)
    Set xSpecificInfo = Nothing
End Sub


Sub csCommonCommandButtonBySpecificInfo(ByVal vStartMode, ByVal vSpecificInfo)
'************************************************************************
'*  関数名      : Sub csCommonCommandButtonBySpecificInfo()
'*  機能概要    : 共通コマンドボタン（戻る・閉じる・ヘルプ）を書き出すHTML文を作成
'*  引数        : ByVal vStartMode    : 最初の画面遷移時の”Request("hidStartMode")”の値
'*              : ByVal vSpecificInfo : SpecificInfo画面別固有情報オブジェクト
'*  備考        : 確認用関数を上書き可能とするため、csCommonCommandButtonByProcIdと差し替えで作成
'*  更新履歴    : Rev 16.12.27 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 17.2.1   ヘルプ画像ファイルの存在チェックによる表示制御追加 by 力久
'*              : Rev 18.7.5   【ASPIT要望】『ヘルプ』ボタンの画像変更（『ヘルプ』→『マニュアル』）対応（help-2713） by 末永
'*              : Rev 20.8.17  No.33 【インテック様案件】メニュー刷新に伴うリダイレクト処理追加（s-982） by 鈴木
'************************************************************************
    Const X_CON_PROCID_OF_SMARTLOGON = "tmfk70" '簡単ログオン設定画面のID
    Dim xImageBackToMenu    'メニューに戻るボタン画像URL
    Dim xTitleBackToMenu    'メニューに戻るボタンtitle属性
    Dim xUrlBackToMenu      'メニューに戻るボタン押下時遷移先URL
    Dim xShowBackToMenu     'メニューに戻るボタン表示可否
    Dim xShowClose          '閉じるボタン表示可否
    Dim xShowHelp           'ヘルプボタン表示可否
    Dim xstrHelpFilePath    'ヘルプ画像へのファイルパス

    xImageBackToMenu = G_CON_IMG_CMD_BACK_TO_MENU
    xTitleBackToMenu = "メニューに戻る"
    xUrlBackToMenu = "../../../food/menu/default.asp?hidMenuType=" & Session("WK_ComType")
    '【TODO】PHPメニュー画面の準備完了後、こちらに変更
    'xUrlBackToMenu = LOAD_MAPPATH_2 & "/portal/menu/index"
    'xUrlBackToMenu = xUrlBackToMenu & "?hidMenuType=" & Session("WK_ComType")
    'xUrlBackToMenu = xUrlBackToMenu & "&MenuId=" & Session("MenuId")
    xShowBackToMenu = False
    xShowClose = False
    xShowHelp = False
    
    If Session("MenuId") = "" Or vSpecificInfo.strId = X_CON_PROCID_OF_SMARTLOGON Then
        'ポータル系画面の場合はTOPに戻る
        xImageBackToMenu = G_CON_IMG_CMD_BACK_TO_TOP
        xTitleBackToMenu = "TOP"
        xUrlBackToMenu = "../../../../" & PORTAL_TOP_URL
    End If
    Select Case CStr(vStartMode)
    Case "0", ""
        xShowBackToMenu = True
    Case "2"
        xShowClose = True
    End Select
    
    
    If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'PC or タブレット
        If vSpecificInfo.strId <> X_CON_PROCID_OF_SMARTLOGON Then
            If InStr(Request.ServerVariables("HTTP_REFERER"), X_CON_PROCID_OF_SMARTLOGON) = 0 Then
                '簡単ログオン設定画面でも、簡単ログオン設定画面からの遷移先画面でもない。
                If cfVisibleHelp(vSpecificInfo.lngSystemPortalId) Then
                	'ヘルプ画像ファイルパス取得
                    xstrHelpFilePath = cfGetHelpURLByProcId(vSpecificInfo.strId)
                    'ヘルプ画像ファイルの存在チェック ヘルプ画像ファイルがない場合、～/common_t/help/default.aspは表示しない
                    If xstrHelpFilePath <> "../../../food/common_t/help/default.asp" Then
                        xShowHelp = True
                    End If
                End If
            End If
        End If
    End If

%>
<script type="text/javascript">
<!--

var cfConfirmForPageClosing = function() {
    <% If vSpecificInfo.blnCompatibleBackToMenu Then %>
    return confirm("<% = Replace(MSG_COMF001, "{0}", vSpecificInfo.strTitleBrowser) %>")
    <% Else %>
    return true;
    <% End If %>
}
var cfOnClickImgBackToMenu = function() {
    if (cfConfirmForPageClosing()) {
        frmMenu.submit();
    }
}
var cfOnClickImgClose = function() {
    if (cfConfirmForPageClosing()) {
        window.close();
    }
}

// -->
</script>
<%
    'メニューに戻るの表示
    If xShowBackToMenu Then
%>
<img src="<% = xImageBackToMenu %>" id="imgBackToMenu" alt="<% = xTitleBackToMenu %>" title="<% = xTitleBackToMenu %>" class="img_right img_button"
 onclick="cfOnClickImgBackToMenu();" />
<form name="frmMenu" action="<% = xUrlBackToMenu %>" method="POST" target="_parent" onsubmit="return false"></form>
<%
    End If
    
    '閉じるボタンの表示
    If xShowClose Then
%>
<img src="<% = G_CON_IMG_CMD_CLOSE_WIN %>" id="imgClose" alt="閉じる" title="閉じる" class="img_right img_button"
 onclick="cfOnClickImgClose();" />
<%
    End If
    
    'ヘルプボタンの表示
    If xShowHelp Then
%>
<img src="<% = G_CON_IMG_CMD_HELP %>" id="imgHelp" alt="マニュアル" title="マニュアル" class="img_right img_button" />
<%
        If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
%>
<div style="display:none"><a id="idHelpUrl" href="<% = xstrHelpFilePath %>">help</a></div>
<%
        End If
    End If
    
End Sub



Sub csBackCommandButton(ByVal vKensakuForm,ByVal vMoveCount)
'************************************************************************
'*  関数名      : Sub csCommonCommandButton()
'*  機能概要    : 戻るボタンの表示制御
'*  引数        : vKensakuForm:検索部のフォーム名称
'*              : vMoveCount  :画面遷移回数のカウント値
'*  備考        : 
'*  更新履歴    : Rev 11.6.23  新規作成 by T.Yamamura
'************************************************************************
	If vMoveCount > 0 Then
%>
  <%'戻るﾎﾞﾀﾝ表示%>
	<a href="#"><img src="<%=G_CON_IMG_CMD_BACK_TO_PREURL%>" id="imgPageBack" name="imgPageBack" border="0" alt="戻る" title="戻る" class="img_right img_button" onclick="submit_back();"></a>
<%
	End If
%>
<script Language="JavaScript">
<!--
	function submit_back() {
		document.<%=vKensakuForm%>.hidBackflg.value = '1';
		var backurl = document.<%=vKensakuForm%>.hidSeniMot.value;
		document.<%=vKensakuForm%>.action = backurl;
		document.<%=vKensakuForm%>.submit();
	}
//-->
</script>
<%
End Sub


Sub csCommonAjaxWaitHtml()
'************************************************************************
'*  関数名      : Sub csCommonAjaxWaitHtml()
'*  機能概要    : Ajax使用時、待機中の画像を書き出すHTML文を作成
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.5.18  新規作成 by 神田
'************************************************************************
%>
<div id="Ajax_divWait" style="position:absolute; top: 50%; left: 45%; display:none;">
	<table>
	<tr>
		<td>
			<table class="tbl_radius tbl_border" align="center">
			<tr>
				<td style="padding:10px; background: white;">
					<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>" style="width:30px;height:30px;" WIDTH="32" HEIGHT="32">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
</div>
<%
End Sub


Sub csSessionCheck_hiddenHtml()
'************************************************************************
'*  関数名      : Sub csSessionCheck_hiddenHtml()
'*  機能概要    : セッションチェック用のhidden項目を記載したHTMLを出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 11.6.1  新規作成 by 吉村
'*              : Rev 13.9.9  csCollectDebugInformationに合わせた対応 by 吉村
'************************************************************************
%>
<input type="hidden" name="hidSessionCheck_SystemDate" value="<%= cfSetDatetime()%>">
<input type="hidden" name="hidSessionCheck_ComType"    value="<%= Trim(CStr(Session("ComType")))%>">
<input type="hidden" name="hidSessionCheck_ComCD"      value="<%= Trim(CStr(Session("ComCD")))%>">
<input type="hidden" name="hidSessionCheck_ComName"    value="<%= Trim(CStr(Session("ComName")))%>">
<input type="hidden" name="hidSessionCheck_BrcCD"      value="<%= Trim(CStr(Session("BrcCD")))%>">
<input type="hidden" name="hidSessionCheck_BrcName"    value="<%= Trim(CStr(Session("BrcName")))%>">
<input type="hidden" name="hidSessionCheck_LogonID"    value="<%= Trim(CStr(Session("LogonID")))%>">
<input type="hidden" name="hidSessionCheck_wkComType"  value="<%= Trim(CStr(Session("wk_ComType")))%>">
<input type="hidden" name="hidSessionCheck_wkComCD"    value="<%= Trim(CStr(Session("wk_ComCD")))%>">
<input type="hidden" name="hidSessionCheck_wkComName"  value="<%= Trim(CStr(Session("wk_ComName")))%>">
<input type="hidden" name="hidSessionCheck_wkBrcCD"    value="<%= Trim(CStr(Session("wk_BrcCD")))%>">
<input type="hidden" name="hidSessionCheck_wkBrcName"  value="<%= Trim(CStr(Session("wk_BrcName")))%>">
<input type="hidden" name="hidStartMode"               value="<%= Trim(Cstr(Request("hidStartMode")))%>">
<%
	If Trim(Session("ComType")) = CON_ASPIT Then
		If Request("debug") = "on" Then
%>
<input type="hidden" name="debug" value="on">
<%
		End If
	End If
End Sub


Sub csMoveDisp_hiddenHtml(xDispCount,xCookieCount,xKensakuOn,xbackurl,xSeniMotUrl,xNextSearchExecuteFlg)
'************************************************************************
'*  関数名      : Sub csMoveDisp_hiddenHtml()
'*  機能概要    : 画面遷移用hidden設定
'*  引数        : xDispCount             : 画面遷移回数カウント用
'*              : xCookieCount           : cookie値保存用
'*              : xKensakuOn             : 検索実行確認用(自画面用)
'*              : xbackurl               : 戻り用URL(自画面)
'*              : xSeniMotUrl            : 画面遷移元URL
'*              : xNextSearchExecuteFlg  : 検索実行確認用(画面遷移用)
'*  備考        : 画面遷移関数を呼び出す場合は必ず呼び出す必要あり
'*  更新履歴    : Rev 11.7.25  新規作成 by T.Yamamura
'************************************************************************
%>
<input type="hidden" name="hidDispCount" value="<% = xDispCount %>">
<input type="hidden" name="hidCookieCount" value="<% = xCookieCount %>">
<input type="hidden" name="hidKensakuOn">
<input type="hidden" name="hidBackUrl" value="<% = xbackurl %>">
<input type="hidden" name="hidSeniMot" value="<% = xSeniMotUrl %>">
<input type="hidden" name="nextSearchExecuteFlg" value="<% = xNextSearchExecuteFlg %>">
<input type="hidden" name="hidBackflg">

<!--javascript関数DelayExecute用隠し項目 -->
<input type="hidden" id="hidDelayExecuteFunctionName" value="">
<input type="hidden" id="hidDelayExecuteID" value="">
<%
End Sub

Sub csWriteHiddenHtml(ByVal vId, ByVal vName, ByVal vValue, ByVal vDebugMode)
'************************************************************************
'*  関数名      : Sub csWriteHiddenHtml()
'*  機能概要    : デバッグ時hidden出力関数
'*  引数        : vId                    : id属性
'*              : vName                  : name属性(空文字の場合はidと同名)
'*              : vValue                 : value属性
'*              : vDebugMode             : デバッグモード
'*  備考        : 
'*  更新履歴    : Rev 15.11.24  新規作成 by 末永
'************************************************************************

    If vDebugMode Then
%>
    <% cwStr(vId) %>：
    <input type="text" id="<% cwStr(vId) %>" name="<% cwStr(cfIIf(vName="",vId,vName)) %>" value="<% cwStr(vValue) %>" />
<%
    Else
%>
    <input type="hidden" id="<% cwStr(vId) %>" name="<% cwStr(cfIIf(vName="",vId,vName)) %>" value="<% cwStr(vValue) %>" />
<%
    End If

End Sub
%>
