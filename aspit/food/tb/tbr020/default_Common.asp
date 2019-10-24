<!-- default_Common.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名		: default_Common.asp
'*	機能概要		: 共通VBScript
'*					: どのプログラムでも微調整すれば使える共通asp
'*					: DBアクセス処理は含まない
'*					:（旧：common_vbs.asp）
'*  更新履歴		: default.aspに準じる
'*	                : Rev 15.8.28  自動チェックツールの判定箇所を修正 by 力久
'*                  : Rev 15.9.10  №15_035 店舗ごとに部署作成・時間表記対応 by 藤本
'************************************************************************
'■定数
Const P_CON_JIKAN_HYOJI_10 = 1  '時間表示方法(M_勤怠基本) 10進表示
Const P_CON_JIKAN_HYOJI_60 = 2  '時間表示方法(M_勤怠基本) 60進表示

Const P_CON_BUSHO_KANRI_KIGYO = 0  '部署管理単位(M_勤怠基本) 企業単位
Const P_CON_BUSHO_KANRI_TENPO = 1  '部署管理単位(M_勤怠基本) 店舗単位

Const P_CON_SEARCH_JOKEN_HIBETU        = 0  '検索条件(日別)
Const P_CON_SEARCH_JOKEN_JUGYOIN       = 1  '検索条件(従業員)
Const P_CON_SEARCH_JOKEN_KEIKOKUSHA    = 2  '検索条件(警告者)

'■変数宣言(毎回共通)
Dim apstrSessionId			'セッションID
Dim apstrCreateDate			'作成日時
Dim apstrServerName			'ｻｰﾊﾞｰ名
Dim apstrSysDate			'システム日付
Dim apstrLogonKigyoCd		'ログオン企業CD
Dim apstrLogonTenpoCd		'ログオン店舗CD
Dim apstrLogonComType		'ログオン種別
Dim apstrLogonUserId		'ログオンユーザID
Dim apintFcMode				'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apblnIsTenpo			'店舗ユーザか否か(True:店舗ユーザ、False:それ以外)
Dim apstrMessage			'メッセージ
Dim apstrDetail				'詳細
	apstrSessionId		 = Session.SessionID
	apstrCreateDate		 = cfSetDatetime()
	apstrServerName		 = cfGetServerName()
	apstrSysDate		 = Left(apstrCreateDate, 10)
	apstrLogonKigyoCd	 = Trim(Session("wk_ComCd"))
	apstrLogonTenpoCd	 = Trim(Session("wk_BrcCd"))
	apstrLogonComType	 = Trim(Session("wk_ComType"))
	apstrLogonUserId	 = Trim(Session("LogonId"))
	apintFcMode			 = cfTryCLng(Right(Session("PROCID") ,1), 0)
	apblnIsTenpo		 = (apintFcMode = 0 And (apstrLogonComType = CON_TENPO))
	apstrMessage = ""
	apstrDetail = ""

'■変数宣言(デバッグモード)
Dim apblnDegugMode			'デバッグモード
'デバッグモード設定
	apblnDegugMode = False
'	apblnDegugMode = True	'リリース前にはこの行コメントアウト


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
	If apblnDegugMode Then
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
	If apblnDegugMode Then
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
