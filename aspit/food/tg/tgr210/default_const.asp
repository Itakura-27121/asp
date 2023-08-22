<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） By 村山
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_ZAIKO

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TG_CSS '画面に合わせて'
    apstrProgramCss = "../tgr210/default.css?20150319a"
    apstrProgramJs  = "../tgr210/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "棚卸一覧"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 7002
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
Dim apblnIsHonbu    '本部ユーザログインの場合True

apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)
apblnIsTenpo    = (apstrWkComType = CON_TENPO)
apblnIsHonbu    = (apstrWkComType = CON_HONBU)

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim apintLogonTenpoCd
apintLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)

'【店舗名】※店舗ログイン時のみ使用
Dim apstrLogonTenpoName
apstrLogonTenpoName = Trim(Session("wk_BrcName"))

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))

'【サーバー名】
Dim apstrServerName
apstrServerName     = cfGetServerName()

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
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面


'【区分値】
	'表示順
Const P_CON_HYOJIJUN_SHOKUZAI_CODE      = 1   '食材コード順
Const P_CON_HYOJIJUN_HACCHUBUNRUI       = 2   '発注分類優先順位順
Const P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU   = 3   '食材大分類/中分類順

	'出力単位
Const P_CON_SHUTURYOKU_TANNI_KIGYO           = 1   '企業単位
Const P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI  = 2   '店舗単位(食材単位)
Const P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU    = 3   '店舗単位(発注分類単位)

    '実棚表示区分
Const P_CON_JITTANA_HYOJI_KUBUN_YES = 1   '「棚卸数=0」の食材を表示する
Const P_CON_JITTANA_HYOJI_KUBUN_NO  = 0   '「棚卸数=0」の食材を表示しない

	'実棚未入力表示区分
Const P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_YES = 1   '表示する(理論値で表示) 
Const P_CON_JITTANA_MINYURYOKU_HYOJI_KUBUN_NO  = 0   '表示しない
	
	'SelectMode(関数afGetSelListFromWorkData（明細部セレクトリスト生成）で使用する値)
Const P_CON_SELECTMODE_KIGYO = 1     '企業単位のセレクトリスト生成
Const P_CON_SELECTMODE_TENPO = 2     '店舗単位のセレクトリスト生成
Const P_CON_SELECTMODE_BUMON = 3     '部門単位のセレクトリスト生成

'★M_在庫ｺﾝﾄﾛｰﾙ 区分値
'【単価計算区分】
Const P_CON_TANKA_CALC_LAST_SHIIRE  = 0    '最終仕入単価
Const P_CON_TANKA_CALC_ALL_AVERAGE  = 1    '月別総平均単価
Const P_CON_TANKA_CALC_MASTER       = 2    'マスタ単価
Const P_CON_TANKA_CALC_FIRST_IO     = 3    '先入先出法
'【単価計算区分2】
Const P_CON_TANKA_CALC2_BUMON_TANNI = 0    '部門単位
Const P_CON_TANKA_CALC2_TENPO_TANNI = 1    '店舗単位
'【分類別棚卸区分】
Const P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI        = 0     '食材単位
Const P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI   = 1     '発注分類単位
Const P_CON_BUNRUI_BETSU_TANA_KUBUN_LOCATION        = 2     'ロケーション単位

'【取得DB カラム】
Const P_CON_COL_TANAOROSHI_JISSHI_YMD  = 0

'【単価計算区分_半製品】
Const P_CON_TANKA_CALC_KUBUN_HAN_NORMAL             = 1     '食材の設定に準拠する
Const P_CON_TANKA_CALC_KUBUN_HAN_MASTER             = 2     'マスタ単価

'aparrMeisaiSelListTbl（明細部セレクトリスト用配列）
Const P_CON_COL_SEL_KIGYO_CODE   = 0
Const P_CON_COL_SEL_KIGYO_CODE_L = 1
Const P_CON_COL_SEL_KIGYO_MEISHO = 2
Const P_CON_COL_SEL_TENPO_CODE   = 3
Const P_CON_COL_SEL_TENPO_MEISHO = 4
Const P_CON_COL_SEL_BUMON_CODE   = 5
Const P_CON_COL_SEL_BUMON_MEISHO = 6

'aparrRecordTbl（明細用配列）
Const P_CON_COL_KIGYO_CODE                   = 2
Const P_CON_COL_KIGYO_CODE_L                 = 3
Const P_CON_COL_KIGYO_NAME_L                 = 4
Const P_CON_COL_TENPO_NAME                   = 8
Const P_CON_COL_BUMON_NAME                   = 10
Const P_CON_COL_HACCHUBUNRUI_CODE            = 12
Const P_CON_COL_HACCHUBUNRUI_NAME            = 13
Const P_CON_COL_DAIBUNRUI_CODE               = 15
Const P_CON_COL_DAIBUNRUI_NAME               = 16
Const P_CON_COL_CHUBUNRUI_CODE               = 17
Const P_CON_COL_CHUBUNRUI_NAME               = 18
Const P_CON_COL_SHOKUZAI_CODE                = 19
Const P_CON_COL_TANAOROSHI_KIN               = 24
Const P_CON_COL_TANAOROSHI_GOKEI_KIN         = 30
Const P_CON_COL_TANAOROSHI_JITTANA_GOKEI_KIN = 31
Const P_CON_COL_KIGYO_NAME                   = 32
Const P_CON_COL_SHUTSURYOKU_TANAOROSHI_KIN   = 34
Const P_CON_COL_SHUTSURYOKU_JITTANA_KIN      = 35

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now))

'【帳票出力タイプ】
Const P_CON_PDF_TYPE_PREVIEW1 = "tgr210_1"  '棚卸一覧(表示順:食材ｺｰﾄﾞ・発注分類順)
Const P_CON_PDF_TYPE_PREVIEW2 = "tgr210_2"  '棚卸一覧(表示順:大分類/中分類順)


'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

'【メッセージ】
Const P_CON_MSG__MINYURYOKU_NO_DISP = "発注分類単位で出力する場合、棚卸未入力食材は表示できません。"    '検索時入力チェック内の出力単位整合性チェック


'【結果コード定数】
Const P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT = 6   'バッチが処理中である場合

%>
