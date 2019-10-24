<!-- common_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<%
'************************************************************************
'*	ファイル名		: common_vbs.asp
'*	機能概要		: VBScriptのプロジェクト内共通処理
'*	備考			:
'*	更新履歴		: Rev 12.9.5  新規作成 by 佐藤
'************************************************************************

'■共通変数
Dim apstrTitle				        'タイトル文字列
Dim apstrUserId				        'ﾕｰｻﾞID
Dim apstrKigyoCd			        '企業CD
Dim apstrMasterCd			        '部署CD
Dim apstrPhase				        'フェイズ
Dim apstrBkPhase				    'BKフェイズ(COPY判定用)
Dim apblnImgCopyVisible		        '複写登録ボタン表示可否
Dim apblnImgInsertVisible           '登録ボタン表示可否
Dim apblnImgUpdateVisible        	'更新ボタン表示可否
Dim apblnImgDeleteVisible        	'削除ボタン表示可否

Dim apstrMessage			'エラーメッセージ
Dim apstrDetail				'エラー詳細情報（デバッグモード用）

Dim apblnDegugMode			'デバッグモード
Dim apblnDummyMode			'ダミーデータモード


'グローバル定数
' タイトル
Const P_CON_TITLE					 = "集計分類マスタ"
' CSS＆JavaScript
Const P_CON_CSS_TMFI40				 = "../tmfi40/tmfi40.css"
Const P_CON_JS_ECL					 = "../../common/javascript/ecl.js"


' Localエラーメッセージ
Const MSG_LCL_ERR001                 = "集計分類CD「{0}」は登録済みです。"
Const MSG_LCL_ERR002	             = "集計分類CD「{0}」は、他のユーザにより<br>データが削除されています。"
Const MSG_LCL_ERR003                 = "集計分類CD「{0}」は、従業員マスタにて使用中です。"


' フェイズ（apstrPhase）
Const P_CON_PHASE_SEARCH			 = "0"	'検索開始
Const P_CON_PHASE_SELECT			 = "1"	'検索結果表示
Const P_CON_PHASE_NEW				 = "2"	'新規登録
Const P_CON_PHASE_COPY				 = "4"	'複写登録
Const P_CON_PHASE_RETRY				 = "5"	'更新失敗リトライ
Const P_CON_PHASE_DELETE			 = "7"	'削除
Const P_CON_PHASE_INSERT			 = "8"	'登録
Const P_CON_PHASE_UPDATE			 = "9"	'更新


	'初期値設定
	apblnImgDeleteVisible	= False
	apblnImgCopyVisible		= False
	apblnImgUpdateVisible	= False
	apblnImgInsertVisible	= False
	
	apstrTitle = P_CON_TITLE

	'デバッグモード/ダミーデータモード設定
	apblnDegugMode = False
	apblnDummyMode = False


Sub asOutputDebugModeSqlLogTxt(vPlaceName)
'************************************************************************
'*	関数名			: Sub asGotoErrorPage
'*	機能概要		: エラーページへの遷移処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.9.5  新規作成 by 佐藤
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & xStr, "Debug", SESSION("PROCID"))
	End If
End Sub

Sub asGotoErrorPage()
'************************************************************************
'*	関数名			: Sub asGotoErrorPage
'*	機能概要		: エラーページへの遷移処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 12.9.5  新規作成 by 佐藤
'************************************************************************
	Call asMake_Html_Message(apstrMessage, apstrDetail)
End Sub

Sub asMake_Html_Message(xstrMessage, xstrDetail)
'************************************************************************
'*	関数名			: Sub asMake_Html_Message
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: xstrMessage：表示するメッセージ
'*					: xstrDetail：デバッグモード用
'*	備考			:
'*	更新履歴		: Rev 12.9.5  新規作成 by 佐藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%
	Call csIncludeCommonCssHtmlHeader()
	Call csIncludeCommonJavascriptHtmlHeader()
%>
<title><% = P_CON_TITLE %></title>
<link rel="StyleSheet" type="text/css" href="<% = TM_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_TMFI40 %>">
<script type="text/javascript" language="JavaScript">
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
		<!--#INCLUDE FILE="common_js.asp"-->
	</div>
</div>
<div class="divMain">
	<%	Call asMake_Html_Message_Block(xstrMessage, xstrDetail) %>
</div>
<form action="default.asp" method="post" name="frmMain" id="frmMain" onsubmit="return false">
	<input type="hidden" id="hidStartMode" name="hidStartMode" value="<% = Request("hidStartMode") %>" />
	<input type="hidden" id="hidPhase" name="hidPhase" value="<% = P_CON_PHASE_SELECT %>" />
	<input type="hidden" id="hidKigyoCd" name="hidKigyoCd" />
	<input type="hidden" id="hidMasterCd" name="hidMasterCd" />
	
<%  '検索条件保持用hidden %>
		<input type="hidden" name="hidSearchDispMaxCnt"  value="<%=Request("hidSearchDispMaxCnt")%>" />
		<input type="hidden" name="hidSearchSelKigyoCd"  value="<%=Request("hidSearchSelKigyoCd")%>" />
		<input type="hidden" name="hidSearchMasterCdFrom" value="<%=Request("hidSearchMasterCdFrom")%>" />
		<input type="hidden" name="hidSearchMasterCdTo"   value="<%=Request("hidSearchMasterCdTo")%>" />
		<input type="hidden" name="hidSearchCdType"      value="<%=Request("hidSearchCdType")%>" />
		<input type="hidden" name="hidSearchMasterNm"	 value="<%=Request("hidSearchMasterNm")%>" />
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
'*	更新履歴		: Rev 12.9.5  新規作成 by 佐藤
'************************************************************************
	apstrMessage = xstrMessage
	apstrDetail = xstrDetail
%>
	<%'メッセージ用のASPファイルをインクルード%>
	<!--#INCLUDE FILE="message.asp"-->
<%
End Sub
%>
