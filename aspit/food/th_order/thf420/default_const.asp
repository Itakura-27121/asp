<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 土井
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_ORDER

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TH_CSS '画面に合わせて'
    apstrProgramCss = "../thf420/default.css?20141211a"
    apstrProgramJs  = "../thf420/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "物流センター用発注入力"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 8010
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)
apblnIsTenpo    = (apstrWkComType = CON_TENPO)

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【物流センター利用企業CDかどうか】
Dim apblnIsButsuryuKigyo
apblnIsButsuryuKigyo = (aplngLogonKigyoCd = 92005000)

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)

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
Dim aplngTenpoKbn
aplngTenpoKbn = G_CON_TENPO_KBN_ALL

'【エラーコード】
Const P_CON_ERROR_CODE_NODATA_BUSTURYUCENTER_SELECT = 103    '『物流センターマスタに必要なデータが存在しませんでした。』（MSG_INF006）
Const P_CON_ERROR_CODE_NODATA_SHIIRESAKI_SELECT     = 104    '『店舗仕入先選択マスタ、または物流センター関連付けマスタに必要なデータが存在しませんでした。』（MSG_INF006）
Const P_CON_ERROR_CODE_NODATA_DAIBUNRUI_SELECT      = 105    '『大分類マスタが登録されていません。』（MSG_INF005）
Const P_CON_ERROR_CODE_NODATA_DELIVERYDATA          = 106    '『仕入先関連マスタに必要なデータが存在しませんでした。』（MSG_INF006）
Const P_CON_ERROR_CODE_NODATA_HACCHUKIHON           = 107    '『発注基本マスタが登録されていません。』（MSG_INF005）

'【ResultCode】
'Const G_CON_RESULT_CODE_SUCCESSFUL                             = 0		'成功
'Const G_CON_RESULT_CODE_NO_DATA                                = 1		'データ無し
'Const G_CON_RESULT_CODE_DUPLICATE                              = 2		'重複あり
'Const G_CON_RESULT_CODE_UPDATED_OTHER                          = 3		'他ユーザ更新済
'Const G_CON_RESULT_CODE_REPORT_SERVER_ERROR                    = 4		'レポートサーバーエラー
'Const G_CON_RESULT_CODE_NG_RETRY_POSSIBLE                      = 8888	'エラー（リトライ可能）
'Const G_CON_RESULT_CODE_NG                                     = 9999	'エラー
Const P_CON_RESULT_CODE_ORDERINGASSUMEDDATE_CHECKERROR          = 5		'発注想定日チェックエラー
Const P_CON_RESULT_CODE_DEPARTMENTCOUNTNOTMULTIPLE_CHECKERROR   = 6     '複数部門チェックエラー
Const P_CON_RESULT_CODE_SAMEDATE_CHECKERROR                     = 7		'日付跨ぎチェックエラー
Const P_CON_RESULT_CODE_MEISAI_REDISPLAY_FAILED                 = 8		'明細部再表示失敗
Const P_CON_RESULT_CODE_INGREDIENTSSETTING_CHECKERROR           = 9     '食材設定チェックエラー

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面


'【区分値】
'[入力方法]
Const P_CON_INPUT_METHOD_LOGISTICS_CENTER = 1   '物流センター単位
Const P_CON_INPUT_METHOD_INGREDIENTS      = 2   '食材単位

'[絞込み条件]
Const P_CON_REFINER_NOT_SPECIFIED                                       = 1 '指定無し
Const P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT                = 2 '基準日時点で発注勧告数を割る食材のみ表示(設定がない食材は発注勧告数 = 0 で判定)
Const P_CON_REFINER_LESS_THAN_ORDER_RECOMMENDATION_COUNT_SETTING_EXIST  = 3 '基準日時点で発注勧告数を割る食材のみ表示(発注勧告数の設定がある食材のみ)

'[表示順]
Const P_CON_DISPLAY_ORDER_supplier_largeclassification_ingredientscode  = 1 '仕入先、大分類、食材CD順
Const P_CON_DISPLAY_ORDER_largeclassification_ingredientscode           = 2 '大分類、食材CD順
Const P_CON_DISPLAY_ORDER_ingredientscode                               = 3 '食材CD順

'【更新時エラー種別】
Const P_CON_UPDATEERROR_OVERCLOSINGTIME = 1 '締跨ぎエラー
Const P_CON_UPDATEERROR_OTHERUSERUPDATE = 2 '他ユーザ更新エラー


'【数値設定】
'タイムアウト時間(msec)
Const P_CON_SQL_TIMEOUT_SHOKUZAI = 90
'食材コード複数指定時入力最大数
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-1)
P_CON_MAX_YEAR = (Year(Now)+1)

'【表示件数リスト】
Dim aparrMaxCount(4)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25

'【ワークテーブル登録SQLの実行件数】
'（複数件ずつまとめてINSERTすることで、SQL発行回数を減らしレスポンスUPを図る）
'パラメータ上限：2100
'(パラメータ数:61)*(SQL数:34)=2074
Const P_CON_MAX_INSERT_SQL_COUNT = 34

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH


Const P_CON_ORDERCOUNT_MAX_INDEX = 27 '発注数インデックスの最大値

Const P_CON_HEADER_DISPLAY_ROW_COUNT = 3  'ヘッダを表示する行数

'【固定エリアの幅(px)】
Const P_CON_FIXED_WIDTH_INPUT_METHOD_LOGISTICS_CENTER = 374   '物流センター単位
Const P_CON_FIXED_WIDTH_INPUT_METHOD_INGREDIENTS      = 250   '食材単位
%>
