<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 20.7.10 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="ranking.asp"-->
<!--#INCLUDE FILE="ranking_js.asp"-->
<!--#INCLUDE FILE="config.asp"-->
<!--#INCLUDE FILE="config_js.asp"-->
<!--#INCLUDE FILE="user_config.asp"-->
<!--#INCLUDE FILE="user_config_js.asp"-->
<!--#INCLUDE FILE="message.asp"-->
<!--#INCLUDE FILE="../common/common_vbs_sf.asp"-->
<%
'************************************************************************
'*	ファイル名		: portal.asp
'*	機能概要		: 食の安心情報ポータル：開始画面
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'*                  : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*                  : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
'モジュール定数
Const P_CON_PROCID				= "SFF000"
Const P_CON_LOG_NAME			= "sff000"
Const P_CON_SFF000_CSS			= "sff000.css"
Const P_CON_RANK_HTML_ASP		= "/rankhtml/default.asp"
Const P_CON_TITLE				= "食の安心情報ポータル"
Const P_CON_TITLE_CONFIG		= "環境設定"
Const P_CON_TITLE_USER_CONFIG	= "シングルサインオンユーザ設定"
Const P_CON_MODE_RANKING		= 0		'ランキング表示
Const P_CON_MODE_CONFIG			= 1		'環境設定
Const P_CON_MODE_USER_CONFIG	= 2		'ユーザ設定
Const P_CON_PHASE_INIT			= 0		'初期表示
Const P_CON_PHASE_NEXT			= 1		'次ページ遷移
Const P_CON_PHASE_PREV			= 2		'前ページ遷移
Const P_CON_PHASE_UPDATE		= 6		'更新実行
Const P_CON_PHASE_DELETE		= 7		'削除実行
Const P_CON_PAGE_MAX			= 20	'1ページ最大表示件数

'モジュール変数
Dim apintMode				'画面モード(0:ランキング表示、1:環境設定、2:ユーザ設定)
Dim apintPhase				'フェイズ(0:初期表示、6:更新、7:削除)
Dim apstrTitle				'タイトル文字列

Dim apblnImgConfigVisible		'環境設定ボタン表示可否
Dim apblnImgUserConfigVisible	'ユーザ設定ボタン表示可否
Dim apblnImgDeleteVisible		'削除ボタン表示可否
Dim apblnImgUpdateVisible		'更新ボタン表示可否

Dim apRankingFlg			'ｱｸｾｽﾗﾝｷﾝｸﾞ選択ﾌﾗｸﾞ
Dim apKikanTbl()			'集計期間データ
Dim apKikanCnt				'集計期間データ件数
Dim apKaikeiTani			'会計単位
Dim apGroupCode				'グループコード

Dim apConfigTbl()			'環境設定データ
Dim apTargetTbl()			'遷移先リストデータ
Dim apTargetCnt				'遷移先リスト件数

Dim apUserListTbl()			'ユーザリストデータ
Dim apUserListCnt			'ユーザリスト件数
Dim apSsoDataTbl()			'ｼﾝｸﾞﾙｻｲﾝｵﾝデータ
Dim apSsoRcdNumber			'ｼﾝｸﾞﾙｻｲﾝｵﾝレコード位置
Dim apSsoRcdCount			'ｼﾝｸﾞﾙｻｲﾝｵﾝレコード数
Dim apSsoSearchResult		'ｼﾝｸﾞﾙｻｲﾝｵﾝデータ検索結果

Dim apstrMessage			'エラーメッセージ
Dim apstrDetail				'エラー詳細情報（デバッグモード用）
Dim apblnDegugMode			'デバッグモード

'デバッグモード設定
	apblnDegugMode = False
'	apblnDegugMode = True

Sub asOutputDebugModeSqlLogTxt(vPlaceName)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: SQL文字列出力用デバッグログ
'*	引数			: vPlaceName："関数名(aspファイル名)"
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & xStr, "Debug", P_CON_LOG_NAME)
	End If
End Sub

Function afIIf(vExpr, vTruepart, vFalsepart)
'************************************************************************
'*	関数名			: Function afIIf
'*	版数			: 001
'*	機能概要		: 式の評価によって、2 つの引数のうち 1 つを返します。
'*					: VBのIIf関数、C、Java、JavaScriptの三項演算子と同じです
'*	引数			: vExpr:評価対象の式
'*					: vTruepart:expr が真 (True) の場合に返す値または式
'*					: vFalsepart:expr が偽 (False) の場合に返す値または式
'*	戻り値			: vExprが真の場合 vTruepart、偽の場合 vFalsepart
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'************************************************************************
	If vExpr Then afIIf = vTruepart Else afIIf = vFalsepart
End Function

	'メイン処理
	Call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain 
'*	機能概要		: メイン処理。データ取得を行う。
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.6.17  新規作成 by 吉村
'*                  : Rev 17.10.5  No.17_050 セッションチェックを cfSessionCheck_sf() に置き換え by 松尾
'*                  : Rev 20.7.10  No.148 商品情報検索機能の税率項目追加とデータ連携仕様改修（s-1064） by 鈴木
'************************************************************************
	
	'セッションの値設定
	Call cfSessionSet_sf
	
	'セッションチェック
	If Not(cfSessionCheck_sf) Then
		Exit Sub
	End If
	
	'パラメータ取得
	If IsNumeric(Request("hidMode")) Then
		apintMode = CInt(Request("hidMode"))
	Else
		apintMode = P_CON_MODE_RANKING
	End If
	If IsNumeric(Request("hidPhase")) Then
		apintPhase = CInt(Request("hidPhase"))
	Else
		apintPhase = P_CON_PHASE_INIT
	End If

	
	'DB接続
	If Not(cfConnectDatabase) Then
		apstrMessage = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMain(portal.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Exit Sub
	End If
	
	Select Case apintMode
	Case P_CON_MODE_RANKING
		'ランキング表示
		
		If Not(afGetRankingFlg(apRankingFlg)) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		If Not(afGetKikanData(apKikanTbl, apKikanCnt)) Then
			Call cfCloseDatabase
			Exit Sub
		End If
	Case P_CON_MODE_CONFIG
		'環境設定
		apblnImgConfigVisible = True
		apblnImgUserConfigVisible = True
		apstrTitle = P_CON_TITLE_CONFIG
		
		Select Case apintPhase
		Case P_CON_PHASE_INIT
			If Not(afGetConfigData(apConfigTbl)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
			If Not(afGetTargetData(apTargetTbl, apTargetCnt)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
			apblnImgUpdateVisible = True
		Case P_CON_PHASE_UPDATE
			'更新処理
			objConn.BeginTrans
			If Not(afUpdateConfigData()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Sub
			End If
			objConn.CommitTrans
			'登録が正しく行われました
			apstrMessage = MSG_INF010
		End Select
	Case P_CON_MODE_USER_CONFIG
		'ユーザ設定
		apblnImgConfigVisible = True
		apblnImgUserConfigVisible = True
		apstrTitle = P_CON_TITLE_USER_CONFIG
		
		objConn.BeginTrans
		If CBool(Request("hidUpdateFlg")) Or apintPhase = P_CON_PHASE_DELETE Then
			'削除処理
			If Not(afDeleteUserConfigData()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Sub
			End If
		End If
		If CBool(Request("hidUpdateFlg")) Or apintPhase = P_CON_PHASE_UPDATE Then
			'更新処理
			If Not(afInsertUserConfigData()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Sub
			End If
			If Not(afUpdateUserConfigData()) Then
				objConn.RollbackTrans
				Call cfCloseDatabase
				Exit Sub
			End If
		End If
		objConn.CommitTrans
		
		Select Case apintPhase
		Case P_CON_PHASE_INIT, P_CON_PHASE_NEXT, P_CON_PHASE_PREV
			If Not(afGetUserListData(apUserListTbl, apUserListCnt)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
			apSsoRcdNumber = Request("hidRcdNumber")
			If Not(afGetSsoData(apintPhase, P_CON_PAGE_MAX, apSsoRcdNumber, apSsoRcdCount, apSsoDataTbl)) Then
				Call cfCloseDatabase
				Exit Sub
			End If
			apblnImgDeleteVisible = True
			apblnImgUpdateVisible = True
		Case P_CON_PHASE_UPDATE
			'変換ユーザの登録が正しく行われました
			apstrMessage = MSG_INF011
		Case P_CON_PHASE_DELETE
			'対象データを正しく削除しました
			apstrMessage = MSG_INF012
		End Select
	End Select
	
	Call cfCloseDatabase
	
	Select Case apintMode
	Case P_CON_MODE_RANKING
		'DB接続
		SESSION("DB_CONNECTSTRING_MSSQL_DFS") = DB_CONNECTSTRING_MSSQL_2ND
		If Not(cfConnectDatabaseSecond) Then
			apstrMessage = MSG_ERR001
			'エラーログ
			Call csOutputLogTxt(err.number, "asMain(portal.asp):cfConnectDatabaseSecond" & err.Description, "Error", P_CON_LOG_NAME)
			Exit Sub
		End If
		If Not(afGetKaikeiTani()) Then
			Call cfCloseDatabase
			Exit Sub
		End If
		
		apstrTitle = ""
		If CStr(Session("SSOLogonID")) = "" Then
			If CStr(Session("WK_ComType")) = CON_HONBU Then
				apblnImgConfigVisible = True
				apblnImgUserConfigVisible = True
			ElseIf CStr(Session("WK_ComType")) = CON_SIIRE Then
				If CStr(Session("WK_BrcCD")) = "0" Then
					apblnImgConfigVisible = True
					apblnImgUserConfigVisible = True
				End If
			ElseIf CStr(Session("WK_ComType")) = CON_MAKERKBN Then
				apblnImgConfigVisible = True
				apblnImgUserConfigVisible = True
			End If
		End If
		
		Call cfCloseDatabase
	End Select
	
End Sub
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title><% = P_CON_TITLE %></title>
<%	Call csIncludeCommonCssHtmlHeader() %>
<link rel="StyleSheet" type="text/css" href="<% = SF_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_SFF000_CSS %>">
</head>
<body>
<div class="divHeader">
	<table>
	<tr height="83px">
		<td>
		<div class="divCommand">
			<%'コマンド用のASPファイルをインクルード%>
			<!--#INCLUDE FILE="command.asp"-->
		</div>
		<%	If apstrTitle <> "" Then %>
			</div>
		</td>
	</tr>
	<tr>
		<td>
		<div class="divTitle">
			<%'タイトル用のASPファイルをインクルード%>
			<!--#INCLUDE FILE="title.asp"-->
		</div>
		<%	End If %>
		</td>
	</tr>
	</table>
</div>
<div class="divMain">
	<%
		If apstrMessage = "" Then
			Select Case apintMode
			Case P_CON_MODE_RANKING
				Call asMake_RankingHtml()
			Case P_CON_MODE_CONFIG
				Call asMake_ConfigHtml()
			Case P_CON_MODE_USER_CONFIG
				Call asMake_UserConfigHtml()
			End Select
		Else
			Call asMake_MessageHtml()
		End If
	%>
</div>
<form action="portal.asp" method="post" name="frmMove" onsubmit="return false">
	<%	Call csSessionCheck_hiddenHtml() %>
	<input type="hidden" name="hidMode">
	<input type="hidden" name="hidPhase">
</form>
<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
<iframe src="../..../food/common_t/vbs_null.asp" id="idCommandBackgroundIFrame" class="CommandBackgroundIFrame">
</iframe>
<%End If%>
</body>
<%	Call csIncludeCommonJavascriptHtmlHeader() %>
<script type="text/javascript" language="JavaScript">
<!--
	
	history.forward();
	
<%
	If apstrMessage = "" Then
		Select Case apintMode
		Case P_CON_MODE_RANKING
			Call asMake_RankingJavaScript()
		Case P_CON_MODE_CONFIG
			Call asMake_ConfigJavaScript()
		Case P_CON_MODE_USER_CONFIG
			Call asMake_UserConfigJavaScript()
		End Select
	Else
		Call asMake_MessageJavaScript()
	End If
%>
//-->
</script>
</html>
