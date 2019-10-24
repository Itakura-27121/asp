<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.3.18 検索条件『入力単位』追加対応 by 内田
'*			    : Rev 15.2.19 在庫締処理中チェックの追加 by 末永
'*              : Rev 15.9.16 発注分類不具合対応および共通化対応 by 末永
'*              : Rev 16.5.24  No.15_021 生産管理(ベーカリー店舗内向け) 2次ﾌｪｰｽﾞ by 高木
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = false
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "廃棄入力"	'ブラウザのタイトルバーに表示されるタイトル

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

'【ログオン店舗CD】
Dim aplngTenpoCd
aplngTenpoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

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
Const P_CON_SHORI_MODE_MEISAI   = 1	    '明細検索・表示画面表示
Const P_CON_SHORI_MODE_SEARCH   = 2	    '明細検索
Const P_CON_SHORI_MODE_UPDATE 	= 3		'更新処理
Const P_CON_SHORI_MODE_PAGEMOVE	= 4		'ページ遷移処理
Const P_CON_SHORI_MODE_ROWADD	= 5		'廃棄理由追加処理
Const P_CON_SHORI_MODE_ERROR	= 6		'エラー明細のみ絞込み
Const P_CON_SHORI_MODE_WARNING	= 7		'警告明細のみ絞込み

'【処理結果】
Const P_CON_MEISAI_RESULT_SUCCESS		    = 1	'処理成功
Const P_CON_MEISAI_RESULT_DATA_NONE		    = 2	'データ無し
Const P_CON_MEISAI_RESULT_ERROR			    = 3	'処理エラー
Const P_CON_MEISAI_RESULT_ERROR_FOOD	    = 4	'処理未完
Const P_CON_MEISAI_RESULT_TARGET_ERROR	    = 5	'メニュー廃棄対象外
Const P_CON_MEISAI_RESULT_UPDATE_SUCCESS	= 6	'更新処理成功
Const P_CON_MEISAI_RESULT_ZAIKOSHIME		= 7 '在庫締処理中
'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー

'廃棄対象
Const P_CON_HAIKI_TAISHO_MENU       = 1	    'メニュー
Const P_CON_HAIKI_TAISHO_SHOKUZAI   = 2     '食材・半製品

'対象食材
Const P_CON_TAISHO_SHOKUZAI_ALL         = 1	    '全て
Const P_CON_TAISHO_SHOKUZAI_SHOKUZAI    = 2     '食材のみ
Const P_CON_TAISHO_SHOKUZAI_HANSEIHIN   = 3     '半製品のみ

'棚卸実施区分
Const P_CON_TANAOROSHI_JISSHI_KBN_BUMON	= 1 '部門単位
Const P_CON_TANAOROSHI_JISSHI_KBN_TENPO	= 2 '店舗単位

'分類別棚卸区分
Const P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI        = 0 '食材分類単位
Const P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI   = 1 '発注分類単位
Const P_CON_BUNRUI_BETSU_TANA_KUBUN_LOCATION        = 2 'ロケーション単位

'表示件数初期値
Const P_CON_SEL_COUNT_DEFAULT = 20

'【画像パス】
'コマンドボタン
Const P_CON_IMG_CMD_Haiki_NYURYOKU = "../tgf440/images/cmd_haikinyuuryoku.gif"	'廃棄入力
Const P_CON_IMG_CMD_HAIKI_ICHIRAN = "../tgf450/images/cmd_haikiichiran.gif"     '廃棄一覧
'エラー・警告ボタン
Const P_CON_IMG_BTN_ALL         = "../tgf450/images/imgAll.gif"	    '全て
Const P_CON_IMG_BTN_ERROR       = "../tgf450/images/imgError.gif"	'エラー
Const P_CON_IMG_BTN_WARNING     = "../tgf450/images/imgWarning.gif" '警告

'【検索条件区分値】
'-- ﾒﾆｭｰｺｰﾄﾞ
Const P_CON_MEISAI_MENU_VALUE 		= 1	'-- 値指定
Const P_CON_MEISAI_MENU_VALUES		= 2	'-- 複数指定
Const P_CON_MEISAI_MENU_FRONTMATCH	= 3	'-- 前方一致
Const P_CON_MEISAI_MENU_FANGE		= 4	'-- 範囲指定

'【検索条件区分値】
'-- 食材ｺｰﾄﾞ
Const P_CON_MEISAI_SYOKUZAI_VALUE 		= 1	'-- 値指定
Const P_CON_MEISAI_SYOKUZAI_VALUES		= 2	'-- 複数指定
Const P_CON_MEISAI_SYOKUZAI_FRONTMATCH	= 3	'-- 前方一致
Const P_CON_MEISAI_SYOKUZAI_FANGE		= 4	'-- 範囲指定

Const P_CON_MAX_JYOKEN_MULTI = 500			'-- 複数指定最大値

'【入力実績月数】
Const P_CON_TAISHO_KIKAN_MIN = 1
Const P_CON_TAISHO_KIKAN_MAX = 12
Const P_CON_TAISHO_KIKAN_DIGIT = 2
Const P_CON_TAISHO_KIKAN_DEFAULT = 0

'【生産管理ﾒﾆｭｰ表示区分】
Const P_CON_PRODUCTION_CONTROL_MENU_DISPLAY	= 1	    '-- 検索条件「生産管理ﾒﾆｭｰ」を表示
Const P_CON_PRODUCTION_CONTROL_MENU_HIDE	= 2	    '-- 検索条件「生産管理ﾒﾆｭｰ」を非表示

'【生産管理ﾒﾆｭｰ】
Const P_CON_PRODUCTION_CONTROL_PLANNING_DATA_ON	= 1	    '-- 廃棄日に計画入力ありのﾒﾆｭｰのみ表示
Const P_CON_PRODUCTION_CONTROL_RESULTS_DATA_ON	= 2	    '-- 廃棄日に実績入力ありのﾒﾆｭｰのみ表示
Const P_CON_PRODUCTION_CONTROL_UNSPECIFIED      = 3	    '-- 指定無し

'【入力】
Const P_CON_MEISAI_DATA_ALL 	= 1	    '-- 全て
Const P_CON_MEISAI_DATA_INPUT	= 2	    '-- 有り
Const P_CON_MEISAI_DATA_NONE	= 3	    '-- 無し

'【入力単位】
Const P_CON_MEISAI_TANI_CHORI 	= 1	    '-- 調理単位
Const P_CON_MEISAI_TANI_TANKA	= 2	    '-- 単価(在庫)単位

'【経費科目在庫計上区分】
Const P_CON_ZAIKOKEIJO_KBN_ON 	= 0	    '-- 経費科目食材を表示

'【経費科目食材】
Const P_CON_KEIHI_KAMOKU_ON 	= 1	    '-- 含む
Const P_CON_KEIHI_KAMOKU_OFF	= 2	    '-- 含まない

'【在庫管理対象期間】
Const P_CON_ZAIKO_KANRI_IN 	= 1	        '-- 在庫管理対象期間内
Const P_CON_ZAIKO_KANRI_OUT	= 2	        '-- 在庫管理対象期間外

'【仕入単価判定】
Const P_CON_ZAIKO_THIS_MONTH 	= 1	    '-- 当月
Const P_CON_ZAIKO_NEXT_MONTH	= 2	    '-- 来月

'【列INDEX】
'-- 明細結果一覧データ(ﾒﾆｭｰ)
Const P_CON_COL_MENU_CD			= 0		    '-- ﾒﾆｭｰCD
Const P_CON_COL_MENU_NM			= 1		    '-- ﾒﾆｭｰ名称
Const P_CON_COL_SHOKUZAI_CD		= 2		    '-- 企業食材CD
Const P_CON_COL_SHOKUZAI_NM		= 3		    '-- 企業食材名称
Const P_CON_COL_HAIKI_RIYU		= 4		    '-- 廃棄理由CD
Const P_CON_COL_TANI			= 5		    '-- 単位
Const P_CON_COL_HAIKI_SURYO		= 6		    '-- 廃棄数量
Const P_CON_COL_HAIKI_TANKA		= 7		    '-- 廃棄単価
Const P_CON_COL_DISP_NO 		= 8		    '-- 表示順
Const P_CON_COL_ROW_NO  		= 9		    '-- 行番号
Const P_CON_COL_ROW_COUNT  		= 10		'-- 行数
Const P_CON_COL_KINGAKU  		= 11		'-- 金額
Const P_CON_COL_DISP_COUNT 		= 12		'-- 表示順
Const P_CON_COL_SURYO_SUM 		= 13		'-- 廃棄金額合計(表示順内)
Const P_CON_COL_CHORI_BAIRITU 	= 14		'-- 調理倍率
Const P_CON_COL_CHORI_TANI 		= 15		'-- 調理単位名称

'【テキスト入力制御】
Const P_CON_MEISAI_TEXT_INT     = 6		'-- 整数(廃棄数量)
Const P_CON_MEISAI_TEXT_DEC_T	= 3		'-- 小数(廃棄数量_単価単位)
Const P_CON_MEISAI_TEXT_DEC_C	= 2		'-- 小数(廃棄数量_調理単位)
Const P_CON_KINGAKU_TEXT_INT    = 8		'-- 整数(金額)

%>
