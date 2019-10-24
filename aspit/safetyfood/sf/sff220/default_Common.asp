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
'■定数(画像パス - 大ブロックトグルボタン)
Const P_CON_IMG_LARGE_TOGGLE_OPEN       = "../sff050/images/toggle_open.gif"
Const P_CON_IMG_LARGE_TOGGLE_CLOSE      = "../sff050/images/toggle_close.gif"
'■定数(画像パス - 上下ボタン)
Const P_CON_IMG_BUTTON_UP_ENABLE        = "../sff220/images/icoupred1.gif"				'↑（有効）
Const P_CON_IMG_BUTTON_UP_DISABLE       = "../sff220/images/icoupgray1.gif"				'↑（無効）
Const P_CON_IMG_BUTTON_DOWN_ENABLE      = "../sff220/images/icodownred1.gif"			'↓（有効）
Const P_CON_IMG_BUTTON_DOWN_DISABLE     = "../sff220/images/icodowngray1.gif"			'↓（無効）
'■定数(画像パス - ボタン)
Const P_CON_IMG_BUTTON_PAGE_PREV        = "../sff050/images/btn_page_prev.gif"			'前のページ
Const P_CON_IMG_BUTTON_PAGE_NEXT        = "../sff050/images/btn_page_next.gif"			'次のページ
Const P_CON_IMG_BUTTON_PAGE_FIRST       = "../sff050/images/btn_page_prev2.gif"			'最初のページ
Const P_CON_IMG_BUTTON_PAGE_LAST        = "../sff050/images/btn_page_next2.gif"			'最後のページ
'■定数(画像パス - 採用・不採用)
Const P_CON_IMG_ICON_SAIYOU             = "../sff230/images/icon_saiyou.gif"
Const P_CON_IMG_ICON_FUSAIYOU           = "../sff230/images/icon_fusaiyou.gif"

'■定数(見積書番号・新規)
Const P_CON_NEW = "NEW"
'■定数(明細ページ毎最大件数)
Const P_CON_PAGE_MAX = 20
'■定数(バッチ処理チェック間隔(msec)・バッチ処理チェック回数)
Const P_CON_BATCH_CHECK_RANGE = 3000
Const P_CON_BATCH_CHECK_COUNT = 40
'■定数(ダウンロード可能最大商品数)
Const P_CON_MAX_DOWNLOAD_COUNT = 3000


'■変数宣言(毎回共通)
Dim apstrSessionId			'セッションID
Dim apstrCreateDate			'作成日時
Dim apstrSysDate			'システム日付
Dim apstrLogonKigyoCd		'ログオン企業CD(今回は不適当)
Dim apstrLogonTenpoCd		'ログオン店舗CD(今回は不適当)
Dim apstrShiiresakiCd		'仕入先CD
Dim apstrSSOLogonID			'SSOログインID
Dim apstrLogonComType		'ログオン種別
Dim apstrLogonUserId		'ログオンユーザID
Dim apintFcMode				'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apblnIsTenpo			'店舗ユーザか否か(True:店舗ユーザ、False:それ以外)
Dim apstrMessage			'メッセージ
Dim apstrDetail				'詳細
Dim apblnExistLimitedPutput	'連絡票絞り込み出力有無
	apstrSessionId		 = Session.SessionID
	apstrCreateDate		 = cfSetDatetime()
	apstrSysDate		 = Left(apstrCreateDate, 10)
	apstrLogonKigyoCd	 = Trim(Session("wk_ComCd"))
	apstrLogonTenpoCd	 = Trim(Session("wk_BrcCd"))
	apstrShiiresakiCd	 = Trim(Session("wk_ComCd"))
	apstrSSOLogonID		 = Trim(Session("SSOLogonID"))
	apstrLogonComType	 = Trim(Session("wk_ComType"))
	apstrLogonUserId	 = Trim(Session("LogonId"))
	apintFcMode			 = cfTryCInt(Right(Session("PROCID") ,1), 0)
	apblnIsTenpo		 = (apintFcMode = 0 And (apstrLogonComType = CON_TENPO))
	apstrMessage = ""
	apstrDetail = ""
	apblnExistLimitedPutput = False

'■変数宣言(デバッグモード)
Dim apblnDebugMode			'デバッグモード
'デバッグモード設定
	apblnDebugMode = False
	apblnDebugMode = (Request.ServerVariables("SERVER_NAME") = "cos89" And (DB_CONNECTSTRING_MSSQL = "User ID=sa;Password=sa;Database=aspit;Server=aspitdbdev2008"))
'	apblnDebugMode = True	'リリース前にはこの行コメントアウト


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
