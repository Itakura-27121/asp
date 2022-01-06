<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.2.16  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 末永
'*              : Rev 19.12.5  No.44 生産管理データダウンロードで期間設定の改修  by 松尾
'*              : Rev 22.1.6   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_SEISAN_KANRI

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TC_CSS '画面に合わせて'
    apstrProgramCss = "../tcf060/default.css?20220106a"
    apstrProgramJs  = "../tcf060/default.js?20160223a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "生産管理データダウンロード"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 3006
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
aplngTenpoKbn = G_CON_TENPO_KBN_TENPO_HAISOU

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面
Const P_CON_SHORI_MODE_DOWNLOAD   = 2    'ダウンロード画面

'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_CHIKU_MASTER_NONE           = 103       '地区マスタが登録されていません。
Const P_CON_RESULT_CODE_GYOTAI_MASTER_NONE          = 104       '業態マスタが登録されていません。

'【区分値】
'対象データ区分
Const P_CON_KBN_DATA_SEISAN_KEIKAKU                 = 1         '生産計画データ
Const P_CON_KBN_DATA_SEISAN_JISSEKI                 = 2         '生産実績データ
Const P_CON_KBN_DATA_SEISAN_KEIKAKU_JISSEKI         = 3         '生産計画・実績データ

'対象期間区分
Const P_CON_KBN_KIKAN_GATSUDO       = 1     '月度
Const P_CON_KBN_KIKAN_HIDUKE        = 2     '日付

'指定範囲区分
Const P_CON_KBN_SHITEI_SINGLE       = 1     '単日指定
Const P_CON_KBN_SHITEI_RANGE        = 2     '範囲指定

'表示単位区分
Const P_CON_KBN_HYOJI_TANNI_HIDUKE  = 1     '日付単位
Const P_CON_KBN_HYOJI_TANNI_KIKAN   = 2     '対象期間で集計

'表示順
Const P_CON_KBN_SORT_KIJI           = 1     '生地/分類順
Const P_CON_KBN_SORT_MENUCODE       = 2     'メニューコード順
Const P_CON_KBN_SORT_TENPO          = 3     '店舗生産数量順
Const P_CON_KBN_SORT_SELL           = 4     '販売数量順
Const P_CON_KBN_SORT_SEND           = 5     '持出し数量順
Const P_CON_KBN_SORT_RECEIVE        = 6     '持込み数量順
Const P_CON_KBN_SORT_GENKA_KINGAKU  = 7     '原価金額順
Const P_CON_KBN_SORT_GENKA_RATE     = 8     '原価率順
Const P_CON_KBN_SORT_LOSS_KINGAKU   = 9     'ロス金額順
Const P_CON_KBN_SORT_LOSS_AMOUNT    = 10    'ロス数量順

'ソート順
Const P_CON_KBN_SORT_ASC            = 1     '昇順
Const P_CON_KBN_SORT_DESC           = 2     '降順


'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 500

'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+1)

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA


%>
