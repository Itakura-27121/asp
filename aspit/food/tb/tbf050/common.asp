<!-- common.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->					<%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->				<%' 企業セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->				<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->				<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->		                                <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	                            <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->		                        <% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../common/format.asp"-->			                                <% 'format関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->		                                <% 'JavaScript標準関数ファイル %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->		                                <% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="../../sys_portal/common.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->

<!--#INCLUDE FILE="../tbf050/kensaku.asp"-->
<!--#INCLUDE FILE="../tbf050/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tbf050/meisai.asp"-->
<!--#INCLUDE FILE="../tbf050/meisai_js.asp"-->
<!--#INCLUDE FILE="../tbf050/title_js.asp"-->
<%
'************************************************************************
'*  ファイル名　　: common.asp
'*  機能概要　　　: 共通処理
'*  備考　　　　　:  
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'*  　　　　　　  : Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'*                : Rev 15.8.18  勤怠入力強制更新仕様変更対応で交通費調整強制不可企業リスト追加 by 吉村
'*	              : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	              : Rev 15.9.1  【№15_035】店舗ごとに部署作成・時間表記対応 by 江崎
'*	              : Rev 15.11.13   No15-053 勤怠強制更新 by 力久
'*	              : Rev 16.2.18  CSSの不要な修正をロールバック by 鈴木
'*                : Rev 17.8.17  No.17_043 取消処理の無効化・エラーデータ検索時の対象期間項目修正 by 松尾
'*	              : Rev 18.6.25   No.18_036  勤怠入力検索条件に従業員区分追加(s-861) by 石川
'*	              : Rev 18.8.30   No.18_014 ポータル機能強化 by 鈴木
'************************************************************************
%>

<%
'* 定数宣言 *
Const P_CON_TITLE = "勤怠入力"
Const apShowUpdateBtn = True
Const apShowAllUpdateBtn = True
Const P_CON_CSS_TBF050		 = "../tbf050/tbf050.css?20160218"
'時間表示方法
Const P_CON_JIKAN_HYOUKI_10 = 1 
Const P_CON_JIKAN_HYOUKI_60 = 2

'SQLエラー時、エラー表示内容
Const P_CON_ERROR_NOT_RETRY = 98
Const P_CON_ERROR_RETRY = 99

'交通費調整強制不可企業リスト(カンマ区切りの社員所属企業CDリスト・Rev 15.8.18時点では1社)
'・40242536:株式会社米乃家
Const P_CON_FORCE_ADJUST_KOTSUHI_DISABLE_KIGYO_LIST = "40242536"

'エラーデータ抽出月数
Const P_CON_ERROR_DATA_GET_MONTH = 3

'* 変数宣言 *
Dim aplngLogonKigyoCd   'ﾛｸﾞｲﾝ企業CD
Dim aplngLogonTenpoCd   'ﾛｸﾞｲﾝ店舗CD
Dim apintTenpoKbn       '店舗区分
Dim apintFcMode         'FCﾓｰﾄﾞ
Dim apstrLogonUserId    'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apintRiyosyaKbn     '利用者区分
Dim apintPhase          '処理ﾌｪｰｽﾞ 0;検索画面 1;検索実行 2;更新 3;強制更新
Dim apintLink           'ﾘﾝｸ押下時の検索実行
Dim apintBack           '画面遷移時の検索実行 1;Top画面 2;勤怠ﾎﾟｰﾀﾙ画面 3:勤怠一覧表
Dim apintBackPhase      '画面遷移時の処理ﾌｪｰｽﾞ(画面遷移時初期表示でなければ1)
Dim apstrBackUrl        '画面遷移元のURL
Dim apintMsgCd          'ﾒｯｾｰｼﾞCD
Dim apstrMsgData()      '応援交通費上限値ﾒｯｾｰｼﾞ

Dim apblnDebugMode			'デバッグモード
'デバッグモード設定
	apblnDebugMode = False

'* 変数宣言(検索条件) *
Dim apintrdoKensaku         '検索条件
Dim apintrdoKintai          '勤怠ﾃﾞｰﾀ
Dim apintrdoOuen            '応援ﾃﾞｰﾀ
Dim apstrKensakuYMD         '検索日
Dim apstrKensakuYMD_To      '検索日To
Dim aplngKigyoCd            '企業CD
Dim aplngTenpoCd            '店舗CD
Dim aplngTenpoIndex         '店舗Index
Dim aplngBusyoCd            '部署CD
Dim aplngSyainCd            '社員CD
Dim apintShainKbn           '従業員区分
Dim apstrSyainNm            '社員名
Dim apstrKensakuY           '検索年
Dim apstrKensakuM           '検索月
Dim apstrKensakuD           '検索日
Dim apstrKensakuY_To        '検索年To
Dim apstrKensakuM_To        '検索月To
Dim apstrKensakuD_To        '検索日To
Dim apblnOnlyKigyoBusho     '部署管理単位判定ﾌﾗｸﾞ(True:部署管理単位＝1である店舗が企業内にない/False:部署管理単位＝1である店舗が企業内にある)

%>

<%
Sub asMain()

	'ｾｯｼｮﾝの値設定
	Call cfSessionSet
	
	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If
	
	'現在ﾕｰｻﾞがこの画面を使用可能でなければｴﾗｰ画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
	
    '初期処理
	Call asInitialProcess

    

End Sub
%>

<%
Sub asInitialProcess()
'************************************************************************
'*  関数名　　: Sub asInitialProcess()
'*  版数　　　: 001
'*  機能概要　: 初期処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/12/07 Ver 001 版数を001とする by 西野
'*          　: Rev 12.9.3 画面遷移対応            by 西野
'*	          : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*	          : Rev 18.6.25   No.18_036  勤怠入力検索条件に従業員区分追加(s-861) by 石川
'************************************************************************

	'ｾｯｼｮﾝ値の取得
	aplngLogonKigyoCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngLogonTenpoCd = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apintRiyosyaKbn   = Trim(CStr(Session("WK_ComType")))
    apintTenpoKbn	  = 9
	apintFcMode       = CLng(Right(Session("PROCID"),1))
	apstrLogonUserId  = Session("LOGONID")
	
	'処理ﾌｪｰｽﾞの取得
	apintPhase      = Trim(CStr(Request("hidPhase")))
	apintLink       = Trim(CStr(Request("hidLink")))
	apintMsgCd = 0
	
	apintrdoKensaku    = Trim(CStr(Request("hidrdoKensaku")))
	apintrdoKintai     = Trim(CStr(Request("hidrdoKintai")))
	apintrdoOuen       = Trim(CStr(Request("hidrdoOuen")))
	apstrKensakuYMD    = Trim(CStr(Request("hidKensakuYMD")))
	apstrKensakuYMD_To = Trim(CStr(Request("hidKensakuYMD_To")))
	aplngKigyoCd       = Trim(CStr(Request("selKigyo")))
	aplngTenpoIndex    = Trim(CStr(Request("selTenpo")))
	aplngBusyoCd       = Trim(CStr(Request("selBusho")))
	aplngSyainCd       = Trim(CStr(Request("txtSyainCd")))
	apstrSyainNm       = Trim(CStr(Request("txtSyainNm")))
    apintShainKbn      = Trim(CStr(Request("hidrdoShainKbn")))

	If apintPhase = "" Then
		apintPhase = 0
	End If
	If apintrdoKensaku = "" Then
		apintrdoKensaku = 0
	End If
	If apintrdoKintai = "" Then
		apintrdoKintai = 0
	End If
	If apintrdoOuen = "" Then
		apintrdoOuen = 2
	End If
	If aplngKigyoCd = "" Then
		aplngKigyoCd = aplngLogonKigyoCd
	End If
	If aplngTenpoIndex = "" Then
		aplngTenpoIndex = 0
	End If
	If aplngBusyoCd = "" Then
		aplngBusyoCd = 0
	End If	
    If apintShainKbn = "" Then
        apintShainKbn = 9
    End If

	'画面戻り値を取得
	apstrBackUrl     = Trim(CStr(Request("hidBackUrl")))
	apintBackPhase   = Trim(CStr(Request("hidBackPhase")))
	'画面遷移時は検索条件を再ｾｯﾄ
	If apstrBackUrl <> "" Then
		'**ﾎﾟｰﾀﾙTOPからの遷移**
		If InStr(apstrBackUrl,"top") > 0 Then
            Call csCollectOperationLog("初期画面表示(ﾎﾟｰﾀﾙTOPからの遷移)")
			apintBack = 1
			If apintBackPhase = "" Then
				apintrdoKensaku = 3
				aplngKigyoCd = Trim(CStr(Session("ComCd")))
				aplngTenpoIndex = cfGetSelTenpoIndex(apintFcMode, aplngLogonKigyoCd, Trim(CStr(Session("BrcCd"))), apstrLogonUserId, aplngKigyoCd, True)
				'店舗ﾛｸﾞｲﾝ時のみ検索実行
				If apintRiyosyaKbn = CON_TENPO Then
					apintPhase = 1
				End If
		    End If
		End If
		'**勤怠ﾎﾟｰﾀﾙからの遷移**
		If InStr(apstrBackUrl,"tbf00") > 0 Then
            Call csCollectOperationLog("初期画面表示(勤怠ﾎﾟｰﾀﾙからの遷移)")

			apintBack = 2
			If apintBackPhase = "" Then
				apstrKensakuYMD = Trim(CStr(Request("hidFromY"))) & "/" & Trim(CStr(Request("hidFromM")))& "/" & Trim(CStr(Request("hidFromD")))
				aplngKigyoCd = Trim(CStr(Request("hidKigyoCd")))
				If  Trim(CStr(Request("hidSelTenpo"))) <> "0" Then
				aplngTenpoIndex = cfGetSelTenpoIndex(apintFcMode, aplngLogonKigyoCd, Trim(CStr(Request("hidSelTenpo"))), apstrLogonUserId, aplngKigyoCd, True)
				End If
				'店舗が選択されていれば検索実行
				If aplngTenpoIndex <> 0 Then
					apintPhase = 1
				End If
			End If
		End If
		'**勤怠一覧表からの遷移**
		If InStr(apstrBackUrl,"tbr02") > 0 Then
            Call csCollectOperationLog("初期画面表示(勤怠一覧表からの遷移)")
			apintBack = 3
			If apintBackPhase = "" Then
				apintrdoKensaku = Trim(CStr(Request("hidSearchJyoken")))
				apstrKensakuYMD = Trim(CStr(Request("hidFromY"))) & "/" & Trim(CStr(Request("hidFromM")))& "/" & Trim(CStr(Request("hidFromD")))
				aplngKigyoCd = Trim(CStr(Request("hidKigyoCd")))
				aplngTenpoIndex = cfGetSelTenpoIndex(apintFcMode, aplngLogonKigyoCd, Trim(CStr(Request("hidSelTenpo"))), apstrLogonUserId, aplngKigyoCd, True)
				aplngBusyoCd = Trim(CStr(Request("hidBusho")))
				aplngSyainCd = Trim(CStr(Request("hidShainCd")))
				apintPhase = 1
			End If
		End If
	End If
	
End Sub

Sub asCreateDefaultHtml()
'************************************************************************
'*  関数名　　　  : Sub asCreateDefaultHtml()
'*  機能概要　　  : 初期表示画面のHTML作成
'*  引数　　　　  : 無し
'*  備考　　　　  : 
'*  更新履歴　　  : Rev 12.1.5 新規作成 by 西野
'*                : Rev 17.8.10 No.17_043 moment.jsの追加 by 松尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS %>">
<link rel="StyleSheet" type="text/css" href="<%= P_CON_CSS_TBF050 %>">
<title><%= P_CON_TITLE %></title>
</head>
<body>
<script type="text/javascript" src="../../../food/common/javascript/moment.min.2.5.1.js"></script>
<%
'* 共通処理Include *
Call csCommonDivHtml()			     
Call csCommonAjaxWaitHtml()
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader_FixKeyCookie()
'* 個別のJavaScript *
Call asTitleJavaScript()
Call asDefaultJavaScript()
%>

<div class="divHeader">

	<%'コマンド画面%>
	<div class="divCommand">
		<!--#INCLUDE FILE="../tbf050/command.asp"-->
	</div>

	<%'タイトル画面%>
	<div class="divTitle" style="width:620px;">
		<!--#INCLUDE FILE="../tbf050/title.asp"-->
	</div>

</div>

<div class="divMain">

	<%'検索部%>
	<div id="divKensaku" style="width:690px;">
		<%Call afKensakuMain()%>
	</div>
	<!-- 店舗確認画面 -->  
	<div id="divTenpoCheck" class="PopupWrapper divTenpoCheck"　style="width:100%;"></div>
<%If apintMsgCd <> 0 Then   'ｴﾗｰ時
		Call asMessageHtml(apintMsgCd)
  Else
	 if apintPhase <> 0 Then
		'明細部%>
		<div id="divMeisai_meisai" style="width:620px;">
			<%Call asMeisaiMain()%>
		</div>
		
	<%End If
 End If%>
 
<%	If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
	'Androidの場合%>
	<%'☆検索画面空白用☆%>
	<div id="divKensakuNull" class="nodisp">
	</div>
	<%'☆集計テーブル画面空白用☆%>
	<div id="divMeisaiTblNull" class="nodisp">
	</div>
<%	End If%>

</div>
<!--2012/08/31 NISHINO STA-->
<form action="<% = Request("hidBackUrl") %>" method="post" name="frmBackToPrePage" onsubmit="return false">
<input type="hidden" name="hidPageMove"		 value="2">
<input type="hidden" name="hidBackInfo"		 value="<% = Request("hidBackInfo") %>">
<%
	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml()
%>
</form>

<!--2012/08/31 NISHINO END-->
<%
'* 企業選択Include *
Call csIncludeKigyoSelectHeader()
'* 店舗選択Include *
Call csIncludeTenpoSelectHeader()
Call csIncludeTenpoSearchHeader()
'* 部署選択Include *
Call csIncludeBushoSelectHeader_Param("idBushoSelector", False)
%>
</body>
</html>

<%
End Sub

'************************************************************************
'*  関数名      : Sub asDefaultJavaScript()
'*  機能概要    : 勤怠入力画面共通のJavaScript
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】新規作成 by 吉村
'************************************************************************
Sub asDefaultJavaScript()
%>
<script>
<!--
<%
'************************************************************************
'*  JS関数名    : asOnErrorParameterError
'*  機能概要    : パラメータチェックエラー時の後処理
'*  引数        : vMessageBackToMenu  : メニューへ遷移時用メッセージ
'*              : vMessageWindowClose : ウィンドウ閉じる用メッセージ
'*  備考        : 無し
'*  更新履歴    : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】新規作成 by 吉村
'*  更新履歴    : Rev 17.8.17  No.17_043 Ctrl+Zによる取消処理の無効化 by 松尾
'************************************************************************
%>
function asOnErrorParameterError(vMessageBackToMenu, vMessageWindowClose) {
    $("#divKensaku, #divMeisai_meisai, #imgSearchLayer, #imgSearch, #imgTenpoCheck, #imgAllUpdate, #imgUpdate").hide();
    if ("frmMenu" in window) {
        alert(vMessageBackToMenu);
        //メニューへ遷移
        frmMenu.submit();
    } else {
        alert(vMessageWindowClose);
        if (window==parent) {
            //ウィンドウ閉じる
            window.close();
        } else {
            //フレームの場合再読込（URL置換）
            var xUrl = parent.location.href;
            parent.location.replace(xUrl);
        }
    }
}
<%
' 取消処理( Ctrl+Z )無効化
%>
document.onkeydown = function (e) {
    // ブラウザによっては e が渡されないことがある
    if(!e) {
        if(event.ctrlKey && event.keyCode == 90) {
            (event.preventDefault) ? event.preventDefault() : event.returnValue=false;
        }
    } else {
        if(e.ctrlKey && e.which == 90) {
            (e.preventDefault) ? e.preventDefault() : e.returnValue=false;
        }
    }
};
//-->
</script>
<%
End Sub
%>

