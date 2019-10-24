<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.12.16 新規作成 by 藤本
'************************************************************************

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TM_CSS '画面に合わせて'
    apstrProgramCss = "../tif300/default.css?20141211a"
    apstrProgramJs  = "../tif300/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "顧客データ移行"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 9001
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
Dim apintLogonTenpoCd
apintLogonTenpoCd   = cfTryCInt(Trim(Session("wk_BrcCd")), 0)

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
apintTenpoKbn = G_CON_TENPO_KBN_TENPO

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面

'【画面遷移モード】
Const P_CON_IKOUMOTO_DIV_SENNI     = 1    '移行元部分のDIVの表示・再表示
Const P_CON_IKOUSAKI_DIV_SENNI     = 2    '移行先部分のDIVの表示・再表示


'【区分値】

'【DB結果コード(地域一覧出力時)】
Const P_CON_RESULT_CODE_NO_DATA_IKOUMOTO = 4
Const P_CON_RESULT_CODE_NO_DATA_IKOUSAKI = 5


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
P_CON_MAX_YEAR = (Year(Now)+1)
'ﾊﾟｽﾜｰﾄﾞ一致時コード
Const P_CON_MATCHED_PASSWORD = 0
'ﾊﾟｽﾜｰﾄﾞ不一致時コード
Const P_CON_UNMATCHED_PASSWORD = 10
'ﾊﾟｽﾜｰﾄﾞ有効期限切れコード
Const P_CON_YUKOKIGENGIRE_PASSWORD = 11

'【DB取得後のColumnインデックス】
Const P_CON_COL_KIGYO_CODE         = 2
Const P_CON_COL_TENPO_CODE         = 3
Const P_CON_COL_TENPO_MEI          = 4
Const P_CON_COL_AREA_CODE          = 5
Const P_CON_COL_AREA_MEI           = 6
Const P_CON_COL_KOKYAKU_KENSU      = 7
Const P_CON_COL_JISSHI_NICHIJI     = 8
Const P_CON_COL_AREA_MEI_IKOUSAKI  = 9
Const P_CON_COL_FLG_KOUNYU         = 10
Const P_CON_COL_FLG_CLAIM          = 11
Const P_CON_COL_FLG_BIKOU          = 12
Const P_CON_COL_FLG_BIKOU2         = 13

'【alertのメッセージ文字列】
Const P_CON_ERR_ONAJITENPO             = "同じ店舗は選択できません。"
Const P_CON_ERR_UNMATCH_PASSWORD       = "入力したパスワードが間違っています。再度入力してください。"
Const P_CON_ERR_YUKOKIGENGIRE_PASSWORD = "パスワードの有効期限が過ぎています。"
Const P_CON_ERR_NOTSELECT_IKOUMOTO     = "移行元地域が選択されていません。"
Const P_CON_ERR_NOTSELECT_IKOUSAKI     = "移行先地域が選択されていません。"
Const P_CON_ERR_NON_DATA_KOKYAKU       = "移行する顧客データがありません。"
Const P_CON_ERR_NO_DATA_IKOUMOTO       = "移行元店舗の地域が登録されていません。"
Const P_CON_ERR_NO_DATA_IKOUSAKI       = "移行先店舗の地域が登録されていません。"

Const P_CON_MSG_UPDATE_CONFIRM         = "移行してよろしいですか？"

'【画像パス】
Const P_CON_IMG_AREA_SELECT            = "../tif300/images/AreaSelect.gif"


%>
