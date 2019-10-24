<!-- 0common_vbscript -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: 0common_vbscript.asp
'*	機能概要		: VBScriptのプロジェクト内共通処理
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*					: Rev 12.9.4   更新後表示内容追加対応 by 田坂
'*					: Rev 12.6.30  従業員区分、給与区分変更時警告メッセージ表示 by 田坂
'*					: Rev 14.9.11   研修修正ボタンの追加・人件費更新判断の追加 by 藤本
'*					: Rev 15.6.8   応援交通費対応 by 田中
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'*                  : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
'グローバル変数
Dim agstrTitle				'タイトル文字列
Dim agstrUserId				'ﾕｰｻﾞID
Dim agstrKigyoCd			'企業CD
Dim apstrTenpoCd			'店舗CD
Dim agstrShainCd			'社員CD
Dim agstrPhase				'フェイズ
Dim agstrWeekdayIdList		'曜日ID用配列
Dim agstrWeekdayNmList		'曜日表示用配列
Dim agblnImgDeleteVisible	'削除ボタン表示可否
Dim agblnImgCopyVisible		'複写登録ボタン表示可否
Dim agblnImgUpdateVisible	'更新ボタン表示可否
Dim agblnImgInsertVisible	'登録ボタン表示可否

Dim agstrMessage			'エラーメッセージ
Dim agstrDetail				'エラー詳細情報（デバッグモード用）

Dim agblnDegugMode			'デバッグモード
Dim agblnDummyMode			'ダミーデータモード

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd	= cfTryCLng(Trim(Session("wk_BrcCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【デバッグモード】
Dim apblnConst_DebugMode
apblnConst_DebugMode = False

'グローバル定数
' タイトル
Const P_CON_TITLE						 = "従業員マスタ"
Const P_CON_IMG_BTN_SEARCH_LAST_NUM		 = "../tmf610/images/SearchLastNumber.gif"	'『最終番号検索』ボタン
Const P_CON_IMG_BTN_KENSYU_JOHO_SYUSEI	 = "../tmf610/images/KensyuJohoSyusei.gif"	'『研修情報修正』ボタン
' CSS＆JavaScript
Const P_CON_CSS_TMF610					 = "../tmf610/tmf610.css?201204131951"
Const P_CON_JS_ECL						 = "../../common/javascript/ecl.js?201409101729"
Const P_CON_JS_TMF610_CONFIG_SHAIN		 = "../tmf610/config_shain.js?201601221720"

' フェイズ（agstrPhase）
Const P_CON_PHASE_SEARCH			 = "0"	'検索開始
Const P_CON_PHASE_SELECT			 = "1"	'検索結果表示
Const P_CON_PHASE_NEW				 = "2"	'新規登録
Const P_CON_PHASE_COPY				 = "4"	'複写登録
Const P_CON_PHASE_RETRY				 = "5"	'更新失敗リトライ
Const P_CON_PHASE_DELETE			 = "7"	'削除
Const P_CON_PHASE_INSERT			 = "8"	'登録
Const P_CON_PHASE_UPDATE			 = "9"	'更新

'初期値設定
	agblnImgDeleteVisible = False
	agblnImgCopyVisible = False
	agblnImgUpdateVisible = False
	agstrTitle = P_CON_TITLE
	agstrWeekdayIdList = Array("Sun","Mon","Tue","Wed","Thu","Fri","Sat","Syu")
	agstrWeekdayNmList = Array("日","月","火","水","木","金","土","祝祭")

'デバッグモード/ダミーデータモード設定
	agblnDegugMode = False
'	agblnDegugMode = True		'リリース前にこの行コメントアウト
	agblnDummyMode = False

Sub asOutputDebugModeSqlLogTxt(vPlaceName)
'************************************************************************
'*	関数名			: Sub asGotoErrorPage
'*	版数			: 001
'*	機能概要		: エラーページへの遷移処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/04/28 Rev 11.4.28  版数を001とする by 吉村
'************************************************************************
	If agblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & xStr, "Debug", SESSION("PROCID"))
	End If
End Sub

Function afSaikeisanHenkouFlg()
'************************************************************************
'*	関数名			: Function afSaikeisanHenkouFlg()
'*	機能概要		: 再計算関連項目が変更されている時Trueそうでない時False
'*	引数			: なし
'*	戻り値			: TrueまたはFalse
'*	備考			:
'*	更新履歴		: Rev. 2014.9.9  新規作成 by 藤本
'*                  : Rev 15.12.03 №15_053 勤怠強制更新対応 by 佐藤
'************************************************************************
	
    afSaikeisanHenkouFlg = False

    If( CStr(Request("hidPhase")) <> P_CON_PHASE_UPDATE )Then
		Exit Function
	End If

    If (agstrMessage <> MSG_INF003) Then
        Exit Function
    End If

    If Not(apblnSaikeisanFlg) Then
        Exit Function
    End If

	afSaikeisanHenkouFlg = True

End Function

Function afIsTMF611()
'************************************************************************
'*	関数名			: Function afIsTMF611
'*	機能概要		: SESSION("PROCID") = "TMF611"の時Trueそうでない時False
'*	引数			: なし
'*	戻り値			: TrueまたはFalse
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'************************************************************************
	If SESSION("PROCID") = "TMF611" Then
		afIsTMF611 = True
	Else
		afIsTMF611 = False
	End If
End Function

Sub asGotoErrorPage()
'************************************************************************
'*	関数名			: Sub asGotoErrorPage
'*	機能概要		: エラーページへの遷移処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'************************************************************************
	Call asMake_Html_Message(agstrMessage, agstrDetail)
End Sub

Sub asMake_Html_Message(xstrMessage, xstrDetail)
'************************************************************************
'*	関数名			: Sub asMake_Html_Message
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: xstrMessage：表示するメッセージ
'*					: xstrDetail：デバッグモード用
'*	備考			:
'*	更新履歴		: Rev 11.5.13  新規作成 by 吉村
'*					: Rev 11.9.6   検索条件保持対応、管理区分2,3追加対応 by 池松
'*					: Rev 12.1.11  No.303 新勤怠管理 by 吉村
'*                  : Rev 15.8.27  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_TITLE %></title>
<%	Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_TMF610 %>">
<%	Call csIncludeCommonJavascriptHtmlHeader() %>
<script type="text/javascript" src="<% = P_CON_JS_TMF610_CONFIG_SHAIN %>"></script>
<script Language="JavaScript">
<!--
var apKigyoCd = <% = agstrKigyoCd %>;
var apTenpoCd = <% = Session("WK_BrcCD") %>;
var apIsTMF611 = <% = cfBoolToJs(afIsTMF611()) %>;
var apintTenpoKbn = <% = apintTenpoKbn %>;

	history.forward();
	
/**
 * 初期ロード処理
 */
$(document).ready(function(){
	// コマンドボタン表示制御
	$("#imgUpdate").toggle(false);
	$("#imgDelete").toggle(false);
	$("#imgCopy").toggle(false);
	$("#imgInsert").toggle(false);
});
//-->
</script>
</head>
<body>
<div class="divHeader">
	<div class="divCommand">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="command.asp"-->
	</div>
	<div class="divTitle">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="title.asp"-->
	</div>
</div>
<div class="divMain">
	<%	Call asMake_Html_Message_Block(xstrMessage, xstrDetail) %>
</div>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidPhase" name="hidPhase" value="<% = P_CON_PHASE_SELECT %>" />
	<input type="hidden" id="hidKigyoCd" name="hidKigyoCd" />
	<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" />
	<input type="hidden" id="hidShainCd" name="hidShainCd" />
	
<%  '--- add sta Rev 11.9.6 by y.ikematsu ---
		'検索条件保持用hidden %>
		<input type="hidden" name="hidSearchDispMaxCnt"  value="<%=Request("hidSearchDispMaxCnt")%>" />
		<input type="hidden" name="hidSearchSortOrder"   value="<%=Request("hidSearchSortOrder")%>" />
		<input type="hidden" name="hidSearchSelKigyoCd"  value="<%=Request("hidSearchSelKigyoCd")%>" />
		<input type="hidden" name="hidSearchSelTenpoCd"  value="<%=Request("hidSearchSelTenpoCd")%>" />
		<input type="hidden" name="hidSearchSelBushoCd"  value="<%=Request("hidSearchSelBushoCd")%>" />
		<input type="hidden" name="hidSearchShainCdFrom" value="<%=Request("hidSearchShainCdFrom")%>" />
		<input type="hidden" name="hidSearchShainCdTo"   value="<%=Request("hidSearchShainCdTo")%>" />
		<input type="hidden" name="hidSearchCdType"      value="<%=Request("hidSearchCdType")%>" />
		<input type="hidden" name="hidSearchShainNm"	 value="<%=Request("hidSearchShainNm")%>" />
		<input type="hidden" name="hidSearchNmType"      value="<%=Request("hidSearchNmType")%>" />
		<input type="hidden" name="hidSearchRetire"      value="<%=Request("hidSearchRetire")%>" />
		<input type="hidden" name="hidSearchShonin"      value="<%=Request("hidSearchShonin")%>" />
		<input type="hidden" name="hidSearchKanriKubun"  value="<%=Request("hidSearchKanriKubun")%>" />
		<input type="hidden" name="hidSearchKanriKubun2" value="<%=Request("hidSearchKanriKubun2")%>" />
		<input type="hidden" name="hidSearchKanriKubun3" value="<%=Request("hidSearchKanriKubun3")%>" />
		<input type="hidden" name="hidSearchYukokigenYear"	value="<%=Request("hidSearchYukokigenYear")%>" />
		<input type="hidden" name="hidSearchYukokigenMonth" value="<%=Request("hidSearchYukokigenMonth")%>" />
		<input type="hidden" name="hidSearchYukokigenDay" 	value="<%=Request("hidSearchYukokigenDay")%>" />
		<input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou" value="<%=Request("hidSearchHoukou")%>" />
		<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo"  value="<%=Request("hidSearchRecNo")%>" />
		<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg" value="<%=Request("hidSearchExecFlg")%>" />
		<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>"  />
<%  '--- add end Rev 11.9.6 by y.ikematsu --- %>
	
</form>
</body>
</html>
<%
End Sub

Sub asMake_Html_Message_Block(xstrMessage, xstrDetail)
'************************************************************************
'*	関数名			: Sub asMake_Html_Message_Block
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: xstrMessage：表示するメッセージ
'*					: xstrDetail：デバッグモード用
'*	備考			:
'*	更新履歴		: 2011/05/13 Rev 11.5.13  新規作成 by 吉村
'************************************************************************
	agstrMessage = xstrMessage
	agstrDetail = xstrDetail
%>
	<%'メッセージ用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="message.asp"-->
<%
End Sub
%>
