<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.12.3  新規作成 by 末永
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "仕入実績ダウンロード"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 18006
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle


'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

Dim aplngLogonTenpoCd
aplngLogonTenpoCd = cfTryCLng(Trim(Session("wk_BrcCD")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【店舗区分】
'0:G_CON_TENPO_KBN_TENPO（店舗）
'1:G_CON_TENPO_KBN_TENPO_HONBU（店舗+本部）
'2:G_CON_TENPO_KBN_TENPO_HAISOU（店舗+配送）
'3:G_CON_TENPO_KBN_HONBU_HAISOU（本部+配送）
'4:G_CON_TENPO_KBN_HAISOU（配送）
'9:G_CON_TENPO_KBN_ALL（全て）
'※店舗関連共通部品の未使用時は不要
Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_ALL


'【処理モード】
Const P_CON_SHORI_MODE_MEISAI	= 1		'明細検索・表示画面表示
Const P_CON_SHORI_MODE_PATTERN	= 2		'パターン設定
Const P_CON_SHORI_MODE_CONVERT	= 3		'変換表設定
Const P_CON_SHORI_MODE_DOWNLOAD	= 4		'ダウンロード
Const P_CON_SHORI_MODE_BACK_TO_SELECT = 5	'戻る

'【区分値】
'圧縮形式
Const P_CON_PRESS_CAB			= 1
Const P_CON_PRESS_ZIP			= 2
Const P_CON_PRESS_OFF			= 3

'対象ユーザ
Const P_CON_TARGET_ALL_TENPO	= 0
Const P_CON_TARGET_LOGIN_TENPO	= 1
Const P_CON_TARGET_LOGIN_USER	= 2

'ダウンロード使用
Const P_CON_DOWNLOAD_NOT_USE	= 0
Const P_CON_DOWNLOAD_USE		= 1

'検索条件表示モード
Const P_CON_DISPLAY_PERIOD_OFF  = 0
Const P_CON_DISPLAY_PERIOD_ON   = 1
Const P_CON_DISPLAY_BACK		= 2

'パターンモード 
'1:ステップ1 2:ステップ2 3:ステップ3 4:ステップ4 5:ステップ5 
Dim apintPatternMode

'食材コード区分
Const P_CON_SHOKUZAI_CODE_NONE	= 0
Const P_CON_SHOKUZAI_CODE_VALUE = 1
Const P_CON_SHOKUZAI_CODE_MULTI = 2
Const P_CON_SHOKUZAI_CODE_MATCH = 3
Const P_CON_SHOKUZAI_CODE_RANGE = 4


'ファイル作成区分
Const P_CON_KBN_FILE_ADD		= 1
Const P_CON_KBN_FILE_UPDATE		= 2
Const P_CON_KBN_FILE_CREATE		= 3

'ファイル作成店舗フラグ
Const P_CON_FLG_CREATE_FILE_TENPOBETSU	= 0
Const P_CON_FLG_CREATE_FILE_TENPOALL	= 1

'ステータス
Const P_CON_STATUS_SUCCESS_JOKEN	= 1		'条件上書
Const P_CON_STATUS_SUCCESS_KOUMOKU	= 2		'項目上書
Const P_CON_STATUS_ERROR_TIMEOUT	= 999	'タイムアウトエラー
Const P_CON_STATUS_ERROR_SYNC		= 9999	'同期通信エラー

Dim apstrTitleLabel			'タイトルラベル(パターン設定時)

Dim apblnShowDeleteBtn		'削除ボタン表示可否
Dim apblnShowUpdateBtn		'更新ボタン表示可否

apblnShowDeleteBtn		= False
apblnShowUpdateBtn		= False

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now))

'【画像パス】
Const P_CON_IMG_BTN_SAVE_DOWNLOAD_CONDITION		= "../tsf170/images/SaveDownloadCondition.gif"		'検索条件上書ボタン
Const P_CON_IMG_ICON_STEP4_TENPO_ON				= "../tsf170/images/Step4_Tenpo_On.gif"				'ステップ4(店舗ログイン時)
Const P_CON_IMG_ICON_STEP4_TENPO_OFF			= "../tsf170/images/Step4_Tenpo_Off.gif"			'ステップ4(店舗ログイン時)
%>
