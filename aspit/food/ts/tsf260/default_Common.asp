<!-- default_Common.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Common.asp
'*	機能概要		: 共通VBScript
'*					: どのプログラムでも微調整すれば使える共通asp
'*					: DBアクセス処理は含まない
'*  更新履歴		: default.aspに準じる
'************************************************************************
'■変数宣言(毎回共通)
Dim apstrSessionId			'セッションID
Dim apstrCreateDate			'作成日時
Dim apstrSysDate			'システム日付
Dim apstrLogonKigyoCd		'ログオン企業CD
Dim apstrLogonTenpoCd		'ログオン店舗CD
Dim apstrShiiresakiCd		'仕入先CD
Dim apstrComType			'利用者区分
Dim apstrLogonComType		'ログオン種別
Dim apstrLogonUserId		'ログオンユーザID
Dim apintFcMode				'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apblnIsTenpo			'店舗ユーザか否か(True:店舗ユーザ、False:それ以外)
Dim apstrMessage			'メッセージ
Dim apstrDetail				'詳細
Dim apstrLogName            'ログ出力用名称

	apstrSessionId		 = Session.SessionID
	apstrCreateDate		 = cfSetDatetime()
	apstrSysDate		 = Left(apstrCreateDate, 10)
	apstrLogonKigyoCd	 = Trim(Session("wk_ComCd"))
	apstrLogonTenpoCd	 = Trim(Session("wk_BrcCd"))
	apstrShiiresakiCd	 = Trim(Session("wk_ComCd"))
	apstrComType		 = Trim(Session("ComType"))
	apstrLogonComType	 = Trim(Session("wk_ComType"))
	apstrLogonUserId	 = Trim(Session("LogonId"))
	apintFcMode			 = cfTryCInt(Right(Session("PROCID") ,1), 0)
	apblnIsTenpo		 = (apintFcMode = 0 And (apstrLogonComType = CON_TENPO))
	apstrMessage         = ""
	apstrDetail          = ""
	apstrLogName         = SESSION("PROCID")


'■変数宣言(デバッグモード)
Dim apblnDebugMode			'デバッグモード
'デバッグモード設定
	apblnDebugMode = False
	apblnDebugMode = (Request.ServerVariables("SERVER_NAME") = "cos89" And (DB_CONNECTSTRING_MSSQL = "User ID=sa;Password=sa;Database=aspit;Server=aspitdbdev2008"))
	'apblnDebugMode = True	'リリース前にはこの行コメントアウト

'  デバッグ情報コレクション
Dim apDebugInformation


'■以下、いつもの関数

Sub asErrorLogTxt(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asErrorLogTxt
'*	機能概要		: エラーログ
'*	引数			: vMessage：メッセージ
'************************************************************************
	Call csOutputLogTxt(err.number, vMessage, "Error", SESSION("PROCID"))
End Sub

Sub asOutputDebugModeLogMessage(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: デバッグログ
'*	引数			: vMessage：メッセージ
'************************************************************************
	If apblnDebugMode Then
		Call csOutputLogTxt(err.number, vMessage, "Debug", SESSION("PROCID"))
	End If
End Sub

Sub asOutputDebugModeSqlLogTxt(ByVal vPlaceName, ByVal vSql)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: SQL文字列出力用デバッグログ
'*	引数			: vPlaceName："関数名(aspファイル名)"
'*					: vSql：SQL
'************************************************************************
	If apblnDebugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & vSql, "Debug", SESSION("PROCID"))
	End If
End Sub

Function afValueForSqlVarchar(ByVal vValue)
'************************************************************************
'*	関数名			: Function afValueForSqlVarchar
'*	機能概要		: SQL用
'*	引数			: ByVal vValue 文字列値
'************************************************************************
	afValueForSqlVarchar = "'" & vValue & "'"
End Function

Function afValueForSqlNumeric(ByVal vValue)
'************************************************************************
'*	関数名			: Function afValueForSqlNumeric
'*	機能概要		: SQL用
'*	引数			: ByVal vValue 文字列値
'************************************************************************
	afValueForSqlNumeric = vValue
End Function

Sub asMake_MessageHtml(ByVal vMessage)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'************************************************************************
	Call asMake_MessageHtml_Height(vMessage, "70%")
End Sub

Sub asMake_MessageHtml_Height(ByVal vMessage, ByVal vHeight)
'************************************************************************
'*	関数名			: Sub asMake_MessageHtml
'*	機能概要		: メッセージ画面のHTML作成
'*	引数			: ByVal vMessage メッセージ
'*					: ByVal vHeight 高さ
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
