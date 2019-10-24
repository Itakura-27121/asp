<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.11.16 新規作成 by 末永
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_KINTAI

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TB_CSS '画面に合わせて'
    apstrProgramCss = "../tbf320/default.css?20160210a"
    apstrProgramJs  = "../tbf320/default.js?20151228a"

'【タイトル】
Const P_CON_TITLE_BROWSER = "違算人件費チェック／再計算"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 99999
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

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面


'【区分値】

'従業員区分
Const P_CON_KBN_STAFF_SHAIN = 1 '社員
Const P_CON_KBN_STAFF_PA    = 2 'PA
Const P_CON_KBN_STAFF_ALL   = 3 '全員

'表示順
Const P_CON_SORT_TENPO_BUSHO_STAFF  = 1 '店舗、部署、従業員
Const P_CON_SORT_STAFF              = 2 '従業員

'企業セレクト区分
Const P_CON_KBN_KIGYO_SELECT_CHOKUEI    = 0 '"全て"を非表示
Const P_CON_KBN_KIGYO_SELECT_ALL        = 1 '"全て"を表示

'再計算処理モード
Const P_CON_MODE_RECALC_JINKENHI    = 1 '人件費のみ再計算
Const P_CON_MODE_RECALC_KOUTSUHI    = 2 '交通費のみ再計算
Const P_CON_MODE_RECALC_ALL         = 9 '全て再計算

'処理ステータス
Const P_CON_STATUS_SHOIRI_NONE      = 0 '未処理
Const P_CON_STATUS_PROCESSED        = 1 '処理中
Const P_CON_STATUS_SHORI_END        = 2 '正常終了
Const P_CON_STATUS_DATA_NONE        = 3 '処理対象なし
Const P_CON_STATUS_DATA_ERROR       = 8 'エラーデータあり
Const P_CON_STATUS_SHORI_ERROR      = 9 '異常終了
    
'端数区分
Const P_CON_KBN_HASUU_KIRIAGE       = 0 '切り捨て
Const P_CON_KBN_HASUU_KIRISUTE      = 1 '切り上げ
Const P_CON_KBN_HASUU_ROUND         = 2 '四捨五入

'給与区分
Const P_CON_KBN_SALARY_GEKKYU       = 0 '月給
Const P_CON_KBN_SALARY_NIKKYU       = 1 '日給
Const P_CON_KBN_SALARY_JIKYU        = 2 '時給

'単価UP適用区分
Const P_CON_KBN_TANKA_UP_DEFAULT    = 0 '基本設定に準拠
Const P_CON_KBN_TANKA_UP_DONE       = 1 '適用する
Const P_CON_KBN_TANKA_UP_NOTHING    = 2 '適用しない

'交通費支給区分
Const P_CON_KBN_KOUTSUHI_MONTH      = 0 '月単位
Const P_CON_KBN_KOUTSUHI_DATE       = 1 '日単位
Const P_CON_KBN_KOUTSUHI_DATE_LIMIT = 2 '日単位(上限有り)

'違算区分
Const P_CON_KBN_ISAN_SHOZOKU        = 1 '所属
Const P_CON_KBN_ISAN_JINKENHI       = 2 '人件費
Const P_CON_KBN_ISAN_KOUTSUHI       = 3 '交通費

'変更履歴詳細レイヤモード
Const P_CON_MODE_LAYER_KINTAI_KIHON         = 1
Const P_CON_MODE_LAYER_KINTAI_KOUTSUHI      = 2
Const P_CON_MODE_LAYER_KINTAI_COUNT_TANKA   = 3
Const P_CON_MODE_LAYER_KINTAI_TIME          = 4
Const P_CON_MODE_LAYER_STAFF_KIHON          = 5
Const P_CON_MODE_LAYER_STAFF_KOUTSUHI       = 6


'エラーコード
Const P_CON_RESULT_MISHORI           = 2222
Const P_CON_KINTAI_NO_DATA           = 3333 '勤怠基本マスタが存在しない
Const P_CON_RESULT_CODE_GASUTO_ERROR = 4444 '月度範囲外
Const P_CON_RESULT_MULTI_EXECUTE     = 5555 '再計算実行中
Const P_CON_RESULT_NG_FCTENPO_CHANGE = 6666 'FC店舗設定の途中変更
Const P_CON_RESULT_CODE_NOT_EXIST_STAFF_CODE = 7777 '存在しない従業員CD

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-1)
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
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TB

%>
