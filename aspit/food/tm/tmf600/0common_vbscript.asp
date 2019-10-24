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
'*	更新履歴		: 2012/3/29 Rev 12.3.29  新規作成 by 小川
'************************************************************************
Const G_CON_IMG_CMD_SET = "../../../food/common_t/images/command/JyouiSettei.gif"		'コマンドの『部署上位設定』ボタン

'グローバル変数
Dim agstrTitle				        'タイトル文字列
Dim agstrUserId				        'ﾕｰｻﾞID
Dim agstrKigyoCd			        '企業CD
Dim agstrBusyoCd			        '部署CD
Dim agstrPhase				        'フェイズ
Dim agstrBkPhase				    'BKフェイズ(COPY判定用)
Dim agblnImgCopyVisible		        '複写登録ボタン表示可否
Dim agblnImgCopyTenpoBushoVisible   '複写登録ボタン(店舗部署設定)表示可否
Dim agblnImgInsertVisible           '登録ボタン表示可否
Dim agblnImgUpdateVisible        	'更新ボタン表示可否
Dim agblnImgSearchAgainVisible      '再検索ボタン表示可否
Dim agblnImgSearchVisible        	'検索実行ボタン表示可否
Dim agblnImgDeleteVisible        	'削除ボタン表示可否
Dim agblnImgBusyoInsertVisible	    '登録ボタン表示可否（部署上位登録）
Dim agblnImgBusyoUpdateVisible	    '更新ボタン表示可否（部署上位登録）
Dim agblnImgBusyoDeleteVisible	    '削除ボタン表示可否（部署上位登録）
Dim agblnImgSetVisible	            '部署上位設定ボタン表示可否
Dim agblnImgTenpoBushoSetteiVisible '店舗部署設定マスタボタン表示可否
Dim agblnImgBushoMasterVisible      '部署マスタボタン表示可否
Dim agblnImgNewVisible   			'新規登録ボタン
Dim agblnImgBushoJouiSetteiVisible	'部署上位設定ボタン

Dim agstrMessage			'エラーメッセージ
Dim agstrDetail				'エラー詳細情報（デバッグモード用）

Dim agblnDegugMode			'デバッグモード
Dim agblnDummyMode			'ダミーデータモード


'グローバル定数
' タイトル
Const P_CON_TITLE					 = "部署マスタ"
Const P_CON_TITLE_TENPO_BUSHO		 = "店舗部署設定マスタ"
' CSS＆JavaScript
Const P_CON_CSS_TMF600				 = "../tmf600/tmf600.css"
Const P_CON_JS_ECL					 = "../../common/javascript/ecl.js"


' Localエラーメッセージ
Const MSG_LCL_ERR001                 = "部署コード「{0}」は登録済みです。"
Const MSG_LCL_ERR002	             = "部署コード「{0}」は、他のユーザにより<br>データが削除されています。"


' フェイズ（agstrPhase）
Const P_CON_PHASE_SEARCH			 = "0"	'検索開始
Const P_CON_PHASE_SELECT			 = "1"	'検索結果表示
Const P_CON_PHASE_NEW				 = "2"	'新規登録
Const P_CON_PHASE_COPY				 = "4"	'複写登録
Const P_CON_PHASE_RETRY				 = "5"	'更新失敗リトライ
Const P_CON_PHASE_DELETE			 = "7"	'削除
Const P_CON_PHASE_INSERT			 = "8"	'登録
Const P_CON_PHASE_UPDATE			 = "9"	'更新
Const P_CON_PHASE_SET   			 = "10"	'部署上位設定
Const P_CON_PHASE_SETINS			 = "11"	'部署上位設定・登録
Const P_CON_PHASE_SETUPD			 = "12"	'部署上位設定・更新
Const P_CON_PHASE_SETDEL			 = "13"	'部署上位設定・削除
Const P_CON_PHASE_TENPO_BUSHO   	 = "14"	'店舗部署設定マスタ画面


'初期値設定
	agblnImgDeleteVisible = False
	agblnImgCopyVisible = False
	agblnImgUpdateVisible = False
	agblnImgSearchAgainVisible = True
	agblnImgSearchVisible = False
    agblnImgCopyTenpoBushoVisible = False
	agblnImgBusyoDeleteVisible = False
	agblnImgBusyoInsertVisible = False
	agblnImgBusyoUpdateVisible = False
	agblnImgSetVisible = False
	agblnImgBushoMasterVisible = False
	agblnImgTenpoBushoSetteiVisible = True
	agblnImgNewVisible = True
	agblnImgBushoJouiSetteiVisible = True
	If CStr(Request("hidMenuPhase")) = "1" Then
		agstrTitle = P_CON_TITLE_TENPO_BUSHO
	Else
		agstrTitle = P_CON_TITLE
	End If

'デバッグモード/ダミーデータモード設定
	agblnDegugMode = False
	agblnDummyMode = False

Sub asOutputDebugModeSqlLogTxt(vPlaceName)
'************************************************************************
'*	関数名			: Sub asGotoErrorPage
'*	版数			: 001
'*	機能概要		: エラーページへの遷移処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2012/3/29 Rev 12.3.29  新規作成 by 小川
'************************************************************************
	If agblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & xStr, "Debug", SESSION("PROCID"))
	End If
End Sub

Sub asGotoErrorPage()
'************************************************************************
'*	関数名			: Sub asGotoErrorPage
'*	機能概要		: エラーページへの遷移処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: 2012/3/29 Rev 12.3.29  新規作成 by 小川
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
'*	更新履歴		: 2012/3/29 Rev 12.3.29  新規作成 by 小川
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_TITLE %></title>
<%	Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_TMF600 %>">
<%	Call csIncludeCommonJavascriptHtmlHeader() %>
<script Language="JavaScript">
<!--
var apKigyoCd = <% = agstrKigyoCd %>;
    
    //ブラウザの戻るボタンを無効化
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
	$("#imgBusyoInsert").toggle(false);
	$("#imgBusyoUpdate").toggle(false);
	$("#imgBusyoDelete").toggle(false);
	
	$("#imgSearchAgain").toggle(true);
	$("#imgSearch").toggle(false);
	$("#idSearchLayer").toggle(false);

	$("#imgCopy_TenpoBusho").toggle(false);
	$("#imgBushoMaster").toggle(false);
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
	<div class="divCommon">
		<%'コマンド用のASPファイルをインクルード%>
		<!--#INCLUDE FILE="js_common.asp"-->
	</div>
</div>
<div class="divMain">
	<%	Call asMake_Html_Message_Block(xstrMessage, xstrDetail) %>
</div>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidPhase" name="hidPhase" value="<% = P_CON_PHASE_SELECT %>" />
	<input type="hidden" id="hidKigyoCd" name="hidKigyoCd" />
	<input type="hidden" id="hidBusyoCd" name="hidBusyoCd" />
	
<%  '検索条件保持用hidden %>
		<input type="hidden" name="hidSearchDispMaxCnt"  value="<%=Request("hidSearchDispMaxCnt")%>" />
		<input type="hidden" name="hidSearchSelKigyoCd"  value="<%=Request("hidSearchSelKigyoCd")%>" />
		<input type="hidden" name="hidSearchBusyoCdFrom" value="<%=Request("hidSearchBusyoCdFrom")%>" />
		<input type="hidden" name="hidSearchBusyoCdTo"   value="<%=Request("hidSearchBusyoCdTo")%>" />
		<input type="hidden" name="hidSearchCdType"      value="<%=Request("hidSearchCdType")%>" />
		<input type="hidden" name="hidSearchBusyoNm"	 value="<%=Request("hidSearchBusyoNm")%>" />
		<input type="hidden" name="hidSearchNmType"      value="<%=Request("hidSearchNmType")%>" />
		<input type="hidden" name="hidSearchHoukou"   id="hidSearchHoukou" value="<%=Request("hidSearchHoukou")%>" />
		<input type="hidden" name="hidSearchRecNo"    id="hidSearchRecNo"  value="<%=Request("hidSearchRecNo")%>" />
		<input type="hidden" name="hidSearchExecFlg"  id="hidSearchExecFlg" value="<%=Request("hidSearchExecFlg")%>" />
		<input type="hidden" name="hidSearchClickFlg" id="hidSearchClickFlg" value="<%=Request("hidSearchClickFlg")%>"  />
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
'*	更新履歴		: 2012/3/29 Rev 12.3.29  新規作成 by 小川
'************************************************************************
	agstrMessage = xstrMessage
	agstrDetail = xstrDetail
%>
	<%'メッセージ用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="message.asp"-->
<%
End Sub
%>
