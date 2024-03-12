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
'■定数

'【数値設定】
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-URIAGE_YEARRANGE_PREV)
P_CON_MAX_YEAR = (Year(Now)+1)

'パターンリスト保持配列　カラム
Const P_CON_PATTERN_LIST_PATTERN_CODE = 0
Const P_CON_PATTERN_LIST_PATTERN_NAME = 1
Const P_CON_PATTERN_LIST_DL_FILE_NAME = 2
Const P_CON_PATTERN_LIST_KIGYO_CODE   = 3
Const P_CON_PATTERN_LIST_KUBUN        = 4
Const P_CON_PATTERN_LIST_IS_EDITABLE  = 5
Const P_CON_PATTERN_LIST_TENPO_DATE_CNT_CONTROL = 6
Const P_CON_PATTERN_LIST_VIEW_NAME = 7

'ﾊﾟﾀｰﾝﾘｽﾄの編集可否区分に関する定数値
Const P_CON_EDIT_KUBUN_KIGYO_EDITABLE     = 2
Const P_CON_EDIT_KUBUN_KIGYO_NOT_EDITABLE = 1
Const P_CON_EDIT_KUBUN_BASE               = 0

'M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細.固定出力区分の定数値
Const P_CON_DETAIL_COL_FIX_TYPE_DB_VALUE          = 0
Const P_CON_DETAIL_COL_FIX_TYPE_TAISHO_KIKAN_FROM = 1
Const P_CON_DETAIL_COL_FIX_TYPE_TAISHO_KIKAN_TO   = 2
Const P_CON_DETAIL_COL_FIX_TYPE_SYSTEM_DATE       = 3
Const P_CON_DETAIL_COL_FIX_TYPE_KOTEI_VALUE       = 4
Const P_CON_DETAIL_COL_FIX_TYPE_CALC_VALUE        = 5
    
'M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細.項目型の定数値
Const P_CON_DETAIL_COL_TYPE_NUMERIC   = 0   '数値
Const P_CON_DETAIL_COL_TYPE_STRING    = 1   '文字列

'M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細.システム項目型の定数値
Const P_CON_DETAIL_COL_SYS_TYPE_NUMERIC   = 0   '数値
Const P_CON_DETAIL_COL_SYS_TYPE_STRING    = 1   '文字列
    
'M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細.データ切り捨て部分の定数値
Const P_CON_DETAIL_COL_DATA_KIRISUTE_BUBUN_NASHI   = 0   '空白
Const P_CON_DETAIL_COL_DATA_KIRISUTE_BUBUN_HEAD    = 1   '先頭
Const P_CON_DETAIL_COL_DATA_KIRISUTE_BUBUN_END     = 2   '末尾
    
'M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細.データ切り捨て方法の定数値
Const P_CON_DETAIL_COL_DATA_KIRISUTE_HOUHOU_NASHI    = 0   '空白
Const P_CON_DETAIL_COL_DATA_KIRISUTE_HOUHOU_RIYOU    = 1   '利用
Const P_CON_DETAIL_COL_DATA_KIRISUTE_HOUHOU_KIRISUTE = 2   '切り捨て
    
'M_売上ﾃﾞｰﾀDLﾊﾟﾀｰﾝ詳細.ｿｰﾄ順の定数値
Const P_CON_DETAIL_COL_SORT_TYPE_NASHI  = 0   '空白
Const P_CON_DETAIL_COL_SORT_TYPE_ASC    = 1   '昇順
Const P_CON_DETAIL_COL_SORT_TYPE_DESC   = 2   '降順

'---ダウンロード画面にて使用---

Const P_CON_MAX_JYOKEN_MULTI = 500

Const P_CON_DATEKIKAN_TANJITSU = 1   '対象期間 指定区分(単日指定)
Const P_CON_DATEKIKAN_HANNI    = 2   '対象期間 指定区分(範囲指定)

Const P_CON_DATEKIKAN_DATEKUBUN_NENDO     = 1   '対象期間 日付指定区分(年度)
Const P_CON_DATEKIKAN_DATEKUBUN_GATSUDO   = 2 '対象期間 日付指定区分(月度)
Const P_CON_DATEKIKAN_DATEKUBUN_WEEK      = 3    '対象期間 日付指定区分(週)
Const P_CON_DATEKIKAN_DATEKUBUN_DATE      = 4   '対象期間 日付指定区分(日)

'ｻﾌﾞﾀｲﾄﾙ取得用
Const P_CON_SUB_TITLE_ID           = 1004
Const P_CON_SUB_TITLE_NO_DOWNLOAD  = 0
Const P_CON_SUB_TITLE_NO_PATTERN   = 1
Const P_CON_SUB_TITLE_NO_CONVERT   = 2

'圧縮形式
Const P_CON_PRESS_CAB	= 1   'CAB形式
Const P_CON_PRESS_ZIP	= 2   'ZIP形式
Const P_CON_PRESS_OFF	= 3   '非圧縮

'ﾒﾆｭｰ抽出条件表示・非表示
Const P_CON_MENU_CHUSYUTSU_JOKEN_NASHI = 0   '0:メニュー抽出なし
Const P_CON_MENU_CHUSYUTSU_JOKEN_ARI   = 1   '1:メニュー抽出あり
    
'---ﾊﾟﾀｰﾝ画面にて使用---

Const P_CON_LABEL_INPUT = "(入力値)"

'出力形式
Const P_CON_OUTPUT_TYPE_CSV		    = 1
Const P_CON_OUTPUT_TYPE_FIXEDCSV	= 2
Const P_CON_OUTPUT_TYPE_FIXED		= 3

'対象ユーザ
Const P_CON_TARGET_ALL_TENPO	= 0
Const P_CON_TARGET_LOGIN_TENPO	= 1
Const P_CON_TARGET_LOGIN_USER	= 2

'計算実施区分
Const P_CON_CALC_JISSHI_KUBUN_NOT_CALC        = 0 '非計算式
Const P_CON_CALC_JISSHI_KUBUN_BEFORE_GROUPING = 1 '集計前に計算
Const P_CON_CALC_JISSHI_KUBUN_AFTER_GROUPING  = 2 '集計後に計算(比率等)

'---実行履歴画面にて使用---
'出力件数規定
Const P_CON_MAX_OUTPUT	= "400,000"

'TEC専用項目(350（店内飲食合計内税抜）～372（テイクアウトのみ取引客数)を非表示にするSQL
Const P_CON_SQL_PARTS_HIDE_TEC_COLUMNS = "sys.columns.column_id NOT BETWEEN 350 AND 372"

'■変数宣言(毎回共通)
Dim apstrSessionId			'セッションID
Dim apstrCreateDate			'作成日時
Dim apstrSysDate			'システム日付
Dim apstrLogonKigyoCd		'ログオン企業CD
Dim apstrLogonTenpoCd		'ログオン店舗CD
Dim apstrComType			'利用者区分
Dim apstrLogonComType		'ログオン種別
Dim apstrLogonUserId		'ログオンユーザID
Dim apintFcMode				'FCモード(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)
Dim apblnIsTenpo			'店舗ユーザか否か(True:店舗ユーザ、False:それ以外)
Dim apblnIsAspit			'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apstrMessage			'メッセージ
Dim apstrDetail				'詳細
Dim apstrPGID
Dim xSql
Dim aplngLogonKigyoCd       'ログオン企業CD
Dim aplngLogonTenpoCd       'ログオン店舗CD

Dim apstrServerName         'サーバー名




	apstrSessionId		 = Session.SessionID
	apstrCreateDate		 = cfSetDatetime()
	apstrSysDate		 = Left(apstrCreateDate, 10)
	apstrLogonKigyoCd	 = Trim(Session("wk_ComCd"))
	apstrLogonTenpoCd	 = Trim(Session("wk_BrcCd"))
	apstrComType		 = Trim(Session("ComType"))
	apstrLogonComType	 = Trim(Session("wk_ComType"))
	apstrLogonUserId	 = Trim(Session("LogonId"))
	apintFcMode			 = cfTryCLng(Right(Session("PROCID") ,1), 0)
	apblnIsTenpo		 = (apintFcMode = 0 And (apstrLogonComType = CON_TENPO))
	apblnIsAspit		 = (apstrComType = CON_ASPIT)
	apstrMessage = ""
	apstrDetail = ""
	apstrPGID = SESSION("PROCID")

    aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)
    aplngLogonTenpoCd = cfTryCLng(Trim(Session("wk_BrcCD")), 0)
    apstrServerName     = cfGetServerName()

	
'■変数宣言(デバッグモード)
Dim apblnDebugMode			'デバッグモード
'デバッグモード設定
	apblnDebugMode = False
	apblnDebugMode = (Request.ServerVariables("SERVER_NAME") = "cos89" And (DB_CONNECTSTRING_MSSQL = "User ID=sa;Password=sa;Database=aspit;Server=aspitdbdev2008"))
	'apblnDebugMode = True	'リリース前にはこの行コメントアウト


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
'*	関数名			: Sub asOutputDebugModeLogMessage
'*	機能概要		: デバッグログ
'*	引数			: vMessage：メッセージ
'************************************************************************
	If apblnDebugMode Then
		Call csOutputLogTxt(err.number, vMessage, "Debug", SESSION("PROCID"))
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
