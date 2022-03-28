<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.4.3    No.12_012 国分(受発注) 新規作成 by 吉村
'*  更新履歴    : Rev 14.9.18   No.14_024 国分(受発注) 表示順に「企業食材コード」を追加 by 末永
'*              : Rev 15.4.23   No.14_048 国分受発注４次 表示順に「食材コード指定順」を追加 by 藤本
'*              : Rev 22.3.18   No.318 レスポンス改善対応（s-1144） by 川上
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
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【タイトル】
Const P_CON_TITLE_BROWSER = "発注代行入力"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 14001
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION							（[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI							（[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO							（[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION					（[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	（[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim apintLogonEigyoshoCd
apintLogonEigyoshoCd	= cfTryCInt(Trim(Session("wk_BrcCd")), 0)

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
Const P_CON_SHORI_MODE_MEISAI	 = 1	'明細検索・表示画面表示


'【区分値】
'ResultCode値
Const P_CON_RESULT_CODE_UNABLED					= 10	'納品不可（選択された仕入先は指定納品日に納品を行う事はできません）
Const P_CON_RESULT_CODE_SHIME_SUMI				= 11	'納品不可（選択した発注先仕入先は締済です）
Const P_CON_RESULT_CODE_UNABLED_TENPO			= 12	'納品不可（選択された仕入先は指定店舗に納品を行う事はできません）
Const P_CON_RESULT_CODE_REQUIRE_DENPYONO		= 20	'発注元伝票番号の入力が必須（選択された納品先は『発注元伝票番号』の入力が必須です）
Const P_CON_RESULT_CODE_SHIME_SUMI_DENPYONO		= 21	'締済（入力された『発注元伝票番号』は既に締が行われています）
'納品日指定区分
Const P_CON_NOUHINBI_KUBUN_SHITEIBI				= 1		'指定日
Const P_CON_NOUHINBI_KUBUN_CHOKKIN				= 2		'直近納品可能日
'食材コード指定区分
Const P_CON_SHOKUZAI_CODE_KUBUN_JISHA			= 1		'自社コード
Const P_CON_SHOKUZAI_CODE_KUBUN_KIGYOSHOKUZAI	= 2		'企業食材コード
'オーダーブック区分
Const P_CON_ORDERBOOK_KUBUN_EXCLUDE				= 0		'含まない
Const P_CON_ORDERBOOK_KUBUN_INCLUDE				= 1		'含む
Const P_CON_ORDERBOOK_KUBUN_ALL					= 9		'全て
'表示順
Const P_CON_DISPLAY_ORDER_SHOKUZAI_CODE			= 1		'食材コード
Const P_CON_DISPLAY_ORDER_SHIIRESAKI			= 2		'仕入先
Const P_CON_DISPLAY_ORDER_SHOKUZAI_NAME			= 3		'食材名
Const P_CON_DISPLAY_ORDER_KIGYO_SHOKUZAI_CODE   = 4     '企業食材コード
Const P_CON_DISPLAY_ORDER_OB_OUTPUT_SORT		= 5		'オーダーブック出力順
Const P_CON_DISPLAY_ORDER_SHOKUZAI_CODE_SHITEI  = 6     '食材コード指定順
'直倉区分
Const P_CON_CHOKU_KURA_KUBUN_MASTER				= 0		'マスタ値に準じる
Const P_CON_CHOKU_KURA_KUBUN_CHOKUSOU			= 1		'直送
Const P_CON_CHOKU_KURA_KUBUN_KURADASHI			= 2		'倉出
'単位区分
Const P_CON_TANI_KUBUN_CASE						= 1		'ケース
Const P_CON_TANI_KUBUN_BARA						= 2		'バラ
'送信方法区分
Const P_CON_SEND_METHOD_FAX						= 1		'FAX
Const P_CON_SEND_METHOD_MAIL					= 2		'MAIL
Const P_CON_SEND_METHOD_CSVDL					= 9		'CSVDL
'締区分
Const P_CON_SHIME_KUBUN_FALSE					= 1		'未締
Const P_CON_SHIME_KUBUN_TRUE					= 2		'締済
Const P_CON_SHIME_KUBUN_DISABLED				= 3		'指定日納品不可

'処理結果区分
Const P_CON_BATCH_DOWNLOAD_ERROR				= 1		'異常終了
Const P_CON_BATCH_DOWNLOAD_SUCCESS				= 9		'正常終了


'【明細レイアウト設定】
Const P_CON_TABLE_MEISAI_SEARCH_HEIGHT_OFFSET = 350	'テーブル高さ算出用
Const P_CON_TABLE_MEISAI_SEARCH_HEIGHT_MIN = 60		'テーブル高さ最低値
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH = "1233px"	'テーブル幅（項目幅合計+スクロールバー+？？？）
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_01 = "85px"	'項目幅・企業食材コード
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_02 = "85px"	'項目幅・食材コード
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_03 = "165px"	'項目幅・食材名
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_04 = "90px"	'項目幅・規格
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_05 = "30px"	'項目幅・入数
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_06 = "70px"	'項目幅・発注済数量
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_07 = "60px"	'項目幅・発注数量
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_08 = "65px"	'項目幅・単位
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_09 = "135px"	'項目幅・仕入先名
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_10 = "60px"	'項目幅・直倉区分
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_11 = "45px"	'項目幅・納品日
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_12 = "135px"	'項目幅・備考
Const P_CON_TABLE_MEISAI_SEARCH_WIDTH_13 = "45px"	'項目幅・締時間

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'最大加算日数
Const P_CON_MAX_DIFF_DAY = 40
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+1)

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【画像パス】
'コマンドボタン
Const P_CON_IMG_BTN_INSERT_RECORD			= "../tnf000/images/btn_InsertRecord.gif"		'食材コード無し行追加
Const P_CON_IMG_BTN_INPUT_BIKOU				= "../tnf000/images/btn_InputBikou.gif"			'発注書備考入力
Const P_CON_IMG_BTN_SUB_DELETE_ON			= "../tnf000/images/btn_SubDelete_on.gif"		'明細中の削除(on)ボタン
Const P_CON_IMG_BTN_SUB_DELETE_OFF			= "../tnf000/images/btn_SubDelete_off.gif"		'明細中の削除(off)ボタン
Const P_CON_IMG_CMD_HACCHU_KAKUTEI			= "../tnf000/images/HacchuKakutei.gif"			'発注確定
Const P_CON_IMG_CMD_HACCHU_KAKUTEI_ICHIRAN	= "../tnf000/images/HacchuKakuteiIchiran.gif"	'発注確定一覧
Const P_CON_IMG_CMD_HACCHU_KAKUTEI_HISTORY	= "../tnf000/images/HacchuKakuteiHistory.gif"	'発注確定履歴
Const P_CON_IMG_BTN_SYUSEI                  = "../tnf000/images/syusei.gif"			        '修正
Const P_CON_IMG_BTN_SYUSEI_ON               = "../tnf000/images/syusei_on.gif"		        '修正on

'リトライ処理
Const P_CON_MAX_RETRY_COUNT = 3     'リトライ上限数
Const P_CON_RETRY_SLEEP_TIME = 5    'リトライ前の待機時間(秒)
%>
