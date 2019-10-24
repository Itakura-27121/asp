<!-- common_vbs -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名	: common_vbs.asp
'*	機能概要	: 共通VBScript
'*	備考		:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************
'■定数宣言
Const P_CON_CSS_THR350 = "../thr350/thr350.css"
Const G_CON_IMG_ICON_COMMENT = "../thr350/image/comment.gif"

Const P_CON_TITLE	= "発注書"
Const P_CON_TITLE2	= "仕掛書"

CONST P_CON_PHASE_SEARCH			= 1		'--- 検索実行
CONST P_CON_PHASE_CHANGEPAGE		= 2		'--- ページ遷移
CONST P_CON_PHASE_PREVIEW			= 3		'--- プレビュー
CONST P_CON_PHASE_SELECT_PREVIEW	= 4		'--- 選択データプレビュー
CONST P_CON_PHASE_UPDATE_COM		= 6		'--- 更新処理(備考入力画面)
CONST P_CON_PHASE_DELETE_COM		= 7		'--- 削除処理(備考入力画面)


'■変数宣言
Dim apstrID					'--- ID
Dim apstrSessionId			'--- ｾｯｼｮﾝID
Dim apstrCreateDate			'--- 作成日時

Dim apstrUserId				'--- ﾕｰｻﾞｰID
Dim apintFcKbn				'--- FC区分(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apintTenpoKbn			'--- 店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apstrKitenDay			'--- 閉店の基点日

Dim apstrKigyoCd			'--- 企業CD
Dim apstrTenpoCd			'--- 選択店舗CD
Dim apstrShiiresakiCd		'--- 選択仕入先CD
Dim apstrHaisoPtnCd			'--- 選択配送ﾊﾟﾀｰﾝCD

Dim apstrMessage			'--- ﾒｯｾｰｼﾞ
Dim apstrDetail				'--- 詳細

Dim apblnDegugMode			'--- ﾃﾞﾊﾞｯｸﾞﾓｰﾄﾞ

	'--- 初期化
	apstrMessage		= ""
	apstrDetail			= ""

	'--- デバッグモード設定
	apblnDegugMode = False
''	apblnDegugMode = True		'リリース前にこの行コメントアウト


Sub asErrorLogTxt(ByVal vMessage)
'************************************************************************
'*	関数名		: Sub asErrorLogTxt
'*	機能概要	: エラーログ
'*	引数		: vMessage：メッセージ
'*	備考		:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", apstrID)
End Sub

Sub asOutputDebugModeLogMessage(ByVal vMessage)
'************************************************************************
'*	関数名		: Sub asOutputDebugModeLogMessage
'*	機能概要	: デバッグログ
'*	引数		: vMessage：メッセージ
'*	備考		:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vMessage, "Debug", apstrID)
	End If
End Sub

Sub asOutputDebugModeSqlLogTxt(ByVal vPlaceName, ByVal vSql)
'************************************************************************
'*	関数名		: Sub asOutputDebugModeSqlLogTxt
'*	機能概要	: SQL文字列出力用デバッグログ
'*	引数		: vPlaceName："関数名(aspファイル名)"
'*				: vSql：SQL
'*	備考		:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & vSql, "Debug", apstrID)
	End If
End Sub

Sub asMake_MessageHtml(ByVal vMessage)
'************************************************************************
'*	関数名		: Sub asMake_MessageHtml
'*	機能概要	: メッセージ画面のHTML作成
'*	引数		: ByVal vMessage メッセージ
'*	備考		:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************
	Call asMake_MessageHtml_Height(vMessage, "70%")
End Sub

Sub asMake_MessageHtml_Height(ByVal vMessage, ByVal vHeight)
'************************************************************************
'*	関数名		: Sub asMake_MessageHtml
'*	機能概要	: メッセージ画面のHTML作成
'*	引数		: ByVal vMessage メッセージ
'*				: ByVal vHeight 高さ
'*	備考		:
'*  更新履歴　　: Rev 12.2.2 新規作成 by 高木
'************************************************************************
%>
<div>
	<table width="65%" height="<% = vHeight %>">
	<tr>
		<td width="90%" height="<% = vHeight %>" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>
