<!-- common_vbs -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: common_vbs.asp
'*	機能概要		: 卸在庫実績ダウンロード：共通VBScript
'*	備考			:
'*	更新履歴		: Rev 11.11.14 新規作成 by 高木
'************************************************************************
'■定数宣言
Const P_CON_LOG_NAME = "thf330"
Const P_CON_CSS_PATH = "../thf330/thf330.css?201112012107"

'■変数宣言
Dim apblnShowDownloadBtn	'ダウンロードボタン表示可否
Dim apblnShowDeleteBtn		'削除ボタン表示可否
Dim apblnShowUpdateBtn		'更新ボタン表示可否

Dim apstrTitle				'タイトル文字列

Dim apstrSessionId			'セッションID
Dim apstrCreateDate			'作成日時
Dim apstrMessage			'メッセージ
Dim apstrDetail				'詳細

Dim apblnDegugMode			'デバッグモード

'初期化
	apblnShowDownloadBtn = False
	apblnShowDeleteBtn = False
	apblnShowUpdateBtn = False
	apstrSessionId = Session.SessionID
	apstrCreateDate = cfSetDatetime()
	apstrMessage = ""
	apstrDetail = ""

'デバッグモード設定
	apblnDegugMode = False
	apblnDegugMode = True		'リリース前にこの行コメントアウト



Sub asErrorLogTxt(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asErrorLogTxt
'*	機能概要		: エラーログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.11.14 新規作成 by 高木
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", P_CON_LOG_NAME)
End Sub

Sub asOutputDebugModeLogMessage(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: デバッグログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.11.14 新規作成 by 高木
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vMessage, "Debug", P_CON_LOG_NAME)
	End If
End Sub

Sub asOutputDebugModeSqlLogTxt(ByVal vPlaceName, ByVal vSql)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: SQL文字列出力用デバッグログ
'*	引数			: vPlaceName："関数名(aspファイル名)"
'*					: vSql：SQL
'*	備考			:
'*	更新履歴		: Rev 11.11.14 新規作成 by 高木
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & vSql, "Debug", P_CON_LOG_NAME)
	End If
End Sub

Sub asMake_MessageHtml(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.11.14 新規作成 by 高木
'************************************************************************
	Call asMake_MessageHtml_Height(vMessage, "70%")
End Sub

Sub asMake_MessageHtml_Height(ByVal vMessage, ByVal vHeight)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*					: ByVal vHeight 高さ
'*	備考			:
'*	更新履歴		: Rev 11.11.14 新規作成 by 高木
'************************************************************************
%>
<div>
	<table width="90%" height="<% = vHeight %>">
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
