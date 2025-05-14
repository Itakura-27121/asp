<!-- common_vbs -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: common_vbs.asp
'*	機能概要		: 応援入力：共通VBScript
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'*	        		: Rev 25.5.14  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by メーダーヴィ
'************************************************************************
'■定数宣言
Const P_CON_LOG_NAME = "tbf010"
Const P_CON_CSS_PATH = "../tbf010/tbf010.css?202504231543"

'■変数宣言
Dim apblnShowActionBtn		'検索実行ボタン・新規登録ボタン表示可否

Dim apstrTitle				'タイトル文字列

Dim apstrSessionId			'セッションID
Dim apstrCreateDate			'作成日時
Dim apstrMessage			'メッセージ
Dim apstrDetail				'詳細

Dim apblnDegugMode			'デバッグモード

'初期化
	apblnShowActionBtn = False
	apstrSessionId = Session.SessionID
	apstrCreateDate = cfSetDatetime()
	apstrMessage = ""
	apstrDetail = ""

'デバッグモード設定
	apblnDegugMode = False
	apblnDegugMode = (Request.ServerVariables("SERVER_NAME") = "cos100")	'自マシンだけデバッグモード
'	apblnDegugMode = True		'リリース前にこの行コメントアウト



Sub asErrorLogTxt(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asErrorLogTxt
'*	機能概要		: エラーログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", P_CON_LOG_NAME)
End Sub

Sub asOutputDebugModeLogMessage(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: デバッグログ
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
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
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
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
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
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
'*	更新履歴		: Rev 11.12.16 No.303 新勤怠管理 by 吉村
'************************************************************************
%>
<div class="divMessageHtmlBlock">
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
