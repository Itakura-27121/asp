<!-- common_vbs -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: common_vbs.asp
'*	機能概要		: 勤怠データダウンロード：共通VBScript
'*	備考			:
'*	更新履歴		: Rev 11.12.5  No.303 新勤怠管理 by 吉村
'*					: Rev 13.9.5   勤怠連携DL項目追加対応（汎用） by 吉村
'*					: Rev 14.12.5  勤怠改修４次 by 内田
'*				　　: Rev 15.5.22  No.15_013 勤怠データダウンロード（応援人件費） by 江崎
'*                  : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                  : Rev 16.10.24 No.16_018 アマノタイムプロ連携(#240) by 藤本
'************************************************************************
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
	'apblnDegugMode = True		'リリース前にこの行コメントアウト
    
Sub asErrorLogTxt(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asErrorLogTxt
'*	機能概要		: エラーログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", P_CON_LOG_NAME)
End Sub

Sub asOutputDebugModeLogMessage(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: デバッグログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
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
'*	更新履歴		: Rev 11.12.5 No.303 新勤怠管理 by 吉村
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
