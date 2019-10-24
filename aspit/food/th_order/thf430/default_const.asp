<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.5.11  No.16_007 ホンダ開発 新規作成 by 吉村
'*              : Rev 17.10.4  No.17_060 ソフメリ連携利用時の発注入力画面の検索条件追加(s-749) by 吉村
'*              : Rev 18.1.26【保守対応】表示順選択時内部エラー対応 by 末永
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
    apstrProgramCss = "../thf430/default.css?20180126a"
    apstrProgramJs  = "../thf430/default.js?20160511a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "発注入力"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 8012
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


'【結果コード】
Const P_CON_RESULT_CODE_HACCCHU_CONTROL_MASTER_NONE = 101       '発注基本マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_HACCHU_BUNRUI_MASTER_NONE   = 103       '発注分類マスタが登録されていません。
Const P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE      = 104       '仕入先マスタが登録されていません。
Const P_CON_RESULT_CODE_DAIBUNRUI_MASTER_NONE       = 105       '大分類マスタが登録されていません。
Const P_CON_RESULT_CODE_NOT_USE_SOFT_MERIT          = 106       '発注基本マスタでソフトメリットを使用しない設定となっています。本画面は利用出来ません。
Const P_CON_RESULT_CODE_EXISTS_BUMON                = 107       '部門が登録されています。本画面は利用出来ません。
Const P_CON_RESULT_CODE_HN_NUMBER_KANRI_NONE        = 108       '発注書兼納品書番号管理マスタが登録されていません。
Const P_CON_RESULT_CODE_HACCHU_DATE_PAST            = 109       '入力した発注日を過ぎました。<br>検索実行からやり直してください。
Const P_CON_RESULT_CODE_UPDATE_DATE_PAST            = 110       '日付を跨いでの入力はできません。<br>検索からやり直してください。
Const P_CON_RESULT_CODE_NO_UPDATE                   = 111       '更新対象のデータがありませんでした。
Const P_CON_RESULT_CODE_LIMIT_EXCEEDED              = 112       '表示件数が、{0} 件を超えました。<br>条件を絞って検索からやり直してください。


'【区分値】
'日付指定
Const P_CON_DATE_TYPE_HACCHU_DATE   = 1     '発注日
Const P_CON_DATE_TYPE_NOUHIN_DATE   = 2     '納品日



'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 500
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now))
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
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TH


%>
