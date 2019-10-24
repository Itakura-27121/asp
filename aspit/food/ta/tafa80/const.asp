<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.8.5 新規作成 by 森川
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "日別売上実績入力"	'ブラウザのタイトルバーに表示されるタイトル

'【StartMode】(メニューに戻るボタン等の表示用変数)
Dim apstrStartMode

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType	'管理者か否か
apstrComType		 = Trim(Session("ComType"))

Dim apstrwkComType	'本部か店舗か
apstrwkComType		 = Trim(Session("wk_ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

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
apintTenpoKbn = G_CON_TENPO_KBN_TENPO

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI = 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_KOUSHIN = 2	'更新

'【エラーコード】
Const P_CON_ERR_CODE_SUCCESS = 0	        'エラーなし
Const P_CON_ERR_CODE_KIGYO_NONE = 1	        '「企業マスタが登録されていません。」
Const P_CON_ERR_CODE_TENPO_NONE = 2	        '「店舗マスタが登録されていません。」
Const P_CON_ERR_CODE_URIAGE_NONE = 3	    '「売上基本マスタが登録されていません。」
Const P_CON_ERR_CODE_KESSAN_FAILED = 4	    '「企業マスタより決算月・決算日を取得できませんでした。」
Const P_CON_ERR_CODE_URIAGE_FAILED = 5	    '「売上基本マスタの取得に失敗しました。」
Const P_CON_ERR_CODE_ERROR_ELSE = 99	    '「処理がタイムアウトになりました。<br>時間をおいて再度実行してください。」


'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー

'分析金額
Const P_CON_BUNSEKI_SOUURI_ZEIKOMI = 0  '総売上（税込）
Const P_CON_BUNSEKI_SOUURI_ZEINUKI = 1  '総売上（税抜）
Const P_CON_BUNSEKI_JUNURI_ZEIKOMI = 2  '純売上（税込）
Const P_CON_BUNSEKI_JUNURI_ZEINUKI = 3  '純売上（税抜）

'休日区分
Const P_CON_DAY_SATURDAY = 1	'休日区分・土曜日
Const P_CON_DAY_HOLIDAY = 2		'休日区分・日曜日・祝日

'入力制御フラグ
Const P_CON_INPUT_CONTROL_OFF = 0	'入力制御フラグ・制御なし
Const P_CON_INPUT_CONTROL_ON = 1	'入力制御フラグ・制御あり

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000


'【画像パス】
'コマンドボタン
'Const P_CON_IMG_CMD_PATTERN = "../tafa80/images/cmd_pattern.gif"	'パターン設定
Const P_CON_IMG_CMD_SHOHIN  = "../tafa80/images/cmd_shohin.gif"	'商品検索
		

'売上実績入力オブジェクト
Class A_UriagejissekiNyuuryoku
	Public DataExistFlg		'データ存在ﾌﾗｸﾞ
	Public KigyouCD			'企業CD
	Public TenpoCD			'店舗CD
	Public Uriagebi			'売上日
	Public UriageNendo		'売上年度
	Public WeekCode			'週CD
	Public YoubiKbn			'曜日区分
	Public HolidayKbn		'休日区分
	Public SouUriage		'総売上
	Public JunUriage		'純売上
	Public Syouhizei		'消費税
	Public GroupNum			'組数
	Public KyakuNum			'客数
	Public UserID			'ﾕｰｻﾞID
	Public KoushinHiduke	'更新日付
    Public StandardTaxRate  '消費税_標準税率分
    Public ReducedTaxRate   '消費税_軽減税率分
	
End Class

Dim apobjA_UriagejissekiNyuuryoku()



%>
