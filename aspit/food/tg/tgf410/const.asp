<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.7.24 新規作成 by 高木
'*              : Rev 21.1.21  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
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
Const P_CON_TITLE_BROWSER = "半製品生産入力"	'ブラウザのタイトルバーに表示されるタイトル

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【利用者区分(管理者も)】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrwkComType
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
apintTenpoKbn = G_CON_TENPO_KBN_ALL

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI 	= 0		'明細検索・表示画面表示
Const P_CON_SHORI_MODE_PREVIEW 	= 1		'PDF帳票出力
Const P_CON_SHORI_MODE_UPDATE 	= 2		'更新処理
Const P_CON_SHORI_MODE_PAGEMOVE	= 3		'ページ遷移処理
Const P_CON_SHORI_MODE_TRANSIT	= 4		'機能遷移処理

'【処理結果】
Const P_CON_MEISAI_RESULT_SUCCESS			= 1	'処理成功
Const P_CON_MEISAI_RESULT_DATA_NONE			= 2	'データ無し
Const P_CON_MEISAI_RESULT_ERROR				= 3	'処理エラー
Const P_CON_MEISAI_RESULT_SHIME_ALREADY		= 4	'在庫締済み
Const P_CON_MEISAI_RESULT_SHIME_NONE		= 5	'在庫締未処理
Const P_CON_MEISAI_RESULT_SHIME_PROCESSING	= 6	'在庫締処理中

'【検索条件区分値】
'-- 食材ｺｰﾄﾞ
Const P_CON_MEISAI_SYOKUZAI_VALUE 		= 1	'-- 値指定
Const P_CON_MEISAI_SYOKUZAI_VALUES		= 2	'-- 複数指定
Const P_CON_MEISAI_SYOKUZAI_FRONTMATCH	= 3	'-- 前方一致
Const P_CON_MEISAI_SYOKUZAI_FANGE		= 4	'-- 範囲指定

Const P_CON_MAX_JYOKEN_MULTI = 500			'-- 複数指定最大値

'-- 入力
Const P_CON_MEISAI_DATA_ALL 	= 1	'-- 全て
Const P_CON_MEISAI_DATA_INPUT	= 2	'-- 有り
Const P_CON_MEISAI_DATA_NONE	= 3	'-- 無し

'-- 生産数量入力方法
Const P_CON_MEISAI_INPUTTYPE_RECIPE 	= 1	'-- レシピ登録単位
Const P_CON_MEISAI_INPUTTYPE_ZAIKO		= 2	'-- 在庫単位
Const P_CON_MEISAI_INPUTTYPE_ALL		= 3	'-- レシピ登録単位＋在庫単位

'-- 表示順
Const P_CON_MEISAI_SORT_SYOKUZAI 						= 1	'-- 食材ＣＤ
Const P_CON_MEISAI_SORT_DAIBUNRUI_SYOKUZAI				= 2	'-- 大分類ＣＤ、食材ＣＤ
Const P_CON_MEISAI_SORT_DAIBUNRUI_CHUBUNRUI_SYOKUZAI	= 3	'-- 大分類ＣＤ、中分類ＣＤ、食材ＣＤ
Const P_CON_MEISAI_SORT_OB_ORDER						= 4	'-- ＯＢ優先順

'-- 税表示区分
Const P_CON_MEISAI_ZEIKOMI = 1 '-- 税込
Const P_CON_MEISAI_ZEINUKI = 2 '-- 税抜


'【テキスト入力制御】
Const P_CON_MEISAI_TEXT_INT	= 6		'-- 整数
Const P_CON_MEISAI_TEXT_DEC	= 3		'-- 小数


'【列INDEX】
'-- 明細結果一覧データ
Const P_CON_COL_SHOKUZAI_CD			= 0		'-- 企業食材CD
Const P_CON_COL_SHOKUZAI_NM			= 1		'-- 企業食材名称
Const P_CON_COL_RECIPE_BASE			= 2		'-- レシピ登録量
Const P_CON_COL_ZAIKO_TANI			= 3		'-- 在庫単位
Const P_CON_COL_INPUT_RECIPETANI	= 4		'-- レシピ登録単位（生産数入力）
Const P_CON_COL_INPUT_ZAIKOTANI		= 5		'-- 在庫単位（生産数入力）
Const P_CON_COL_DAIBUNRUI_CD		= 6		'-- 大分類CD
Const P_CON_COL_DAIBUNRUI_NM		= 7		'-- 大分類名称
Const P_CON_COL_CHUBUNRUI_CD		= 8		'-- 中分類CD
Const P_CON_COL_CHUBUNRUI_NM		= 9		'-- 中分類名称
Const P_CON_COL_RECIPE_VIEW_KBN		= 10	'-- レシピ表示区分

'-- 入出庫データ
Const P_CON_COL_INOUT_SYOKUZAI_CD	= 0		'-- 企業食材CD
Const P_CON_COL_INOUT_NYUKO_SU		= 1		'-- 入庫数量
Const P_CON_COL_INOUT_NYUKO_KIN		= 2		'-- 入庫金額
Const P_CON_COL_INOUT_SYUKKO_SU		= 3		'-- 出庫数量
Const P_CON_COL_INOUT_SYUKKO_KIN	= 4		'-- 出庫金額
Const P_CON_COL_INOUT_TANKA			= 5		'-- 単価
Const P_CON_COL_INOUT_HONB_TANKA	= 6		'-- 本部単価


'【区分、タイプ、フラグ】
'-- 生産処理区分
Const P_CON_SEISAN_MANUAL			= 0		'-- 手動生産
Const P_CON_SEISAN_AUTO				= 1		'-- 自動生産

'-- 生産データ区分
Const P_CON_COL_SEISAN_IN			= 1		'-- 入庫
Const P_CON_COL_SEISAN_OUT			= 2		'-- 出庫

'-- 更新データ処理タイプ
Const P_CON_SYORITYPE_KESHIKOMI		= 0		'-- 消し込み処理
Const P_CON_SYORITYPE_TOUROKU		= 1		'-- 登録処理

'-- 単価タイプ
Const P_CON_HONBU_TANKA				= 0		'-- 本部単価
Const P_CON_TENPO_TANKA				= 1		'-- 店舗単価

'-- 棚卸実施区分
Const P_CON_TANAOROSHI_JISSHI_KBN_BUMON	= 1	'-- 部門単位
Const P_CON_TANAOROSHI_JISSHI_KBN_TENPO	= 2	'-- 店舗単位

'表示件数初期値
Const P_CON_SEL_COUNT_DEFAULT = 20
'生産数入力方法初期値
Const P_CON_RAD_INPUTTYPE_DEFAULT = 3
'表示順初期値
Const P_CON_RAD_SORT_DEFAULT = 1
'税表示区分初期値
Const P_CON_RAD_ZEIHYOJI_DEFAULT = 2


'【画像パス】


%>
