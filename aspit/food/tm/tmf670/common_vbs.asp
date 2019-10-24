<!-- common_vbs -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: common_vbs.asp
'*	機能概要		: 従業員ダウンロード：共通VBScript
'*	備考			:
'*	更新履歴		: Rev 12.1.11 No.303 新勤怠管理 by 吉村
'*					: Rev 15.11.13 No15-053 勤怠強制更新 by 力久
'************************************************************************
'■定数宣言
Const P_CON_LOG_NAME = "tmf670"

'■変数宣言
Dim apstrTitle				'タイトル文字列

Dim apstrSessionId			'セッションID
Dim apstrCreateDate			'作成日時
Dim apstrMessage			'メッセージ
Dim apstrDetail				'詳細

Dim apblnDegugMode			'デバッグモード

'初期化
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
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", P_CON_LOG_NAME)
End Sub

Sub asOutputDebugModeLogMessage(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: デバッグログ
'*	引数			: vMessage：メッセージ
'*	備考			:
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
'************************************************************************
%>
<div class="divMessageHtmlBlock">
	<table width="90%" height="<% = vHeight %>">
	<tr>
		<td width="90%" height="<% = vHeight %>" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
            <%If apstrResultUpload <> "" Then %><!-- apstrResultUploadに値が代入されているかチェック -->
                <%If apstrResultUpload = 0 Then %>
                    <a href="../../tb/tbf32<% = apintFcMode %>/default.asp#" id="idLinkReCalcShift">
                        <img src="<%=G_CON_IMG_BTN_MOVE_KINTAI_RECALCULATION%>" alt="違算人件費チェック／再計算へ" class="img_button">
                    </a>
                <%End If %>
            <%End If %>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>
