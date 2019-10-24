<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 16.6.7  No.16_007 ホンダ開発 By 力久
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
    apstrProgramCss = "../tgr190/default.css?20141211a"
    apstrProgramJs  = "../tgr190/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "棚卸記入表"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 7007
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
Const P_CON_SHORI_MODE_KENSAKU                      = 1   '検索画面

'【区分値】
'表示順
Const P_CON_HYOJIJUN_HACCHUBUNRUI                   = 1   '発注分類優先順位順
Const P_CON_HYOJIJUN_SHOKUZAI_CODE                  = 2   '食材コード順
Const P_CON_HYOJIJUN_SHOKUZAI_DAI_CHU               = 3   '食材大分類/中分類順

'出力単位
Const P_CON_SHUTURYOKU_TANNI_TENPO_SHOKUZAI         = 1   '店舗単位(食材単位)
Const P_CON_SHUTURYOKU_TANNI_TENPO_HACCHU           = 2   '店舗単位(発注分類単位)

'出力設定
Const P_CON_OUTPUT_CONF_ENTRY_A                     = 0   '記入表A
Const P_CON_OUTPUT_CONF_ENTRY_B                     = 1   '記入表B
Const P_CON_OUTPUT_CONF_ENTRY_VARCODE_128           = 2   'バーコード(CODE128)
Const P_CON_OUTPUT_CONF_ENTRY_VARCODE_JAN           = 3   'バーコード(JAN)

'バーコード出力
Const P_CON_OUTPUT_VARCODE_TENPO                    = 0   '店舗コード
Const P_CON_OUTPUT_VARCODE_HACCHU_BUNRUI            = 1   '発注分類コード
Const P_CON_OUTPUT_VARCODE_TENPO_HACCHU_BUNRUI      = 2   '店舗コード/発注分類コード

'半製品区分
Const P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY           = 1   '食材のみ
Const P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY          = 2   '半製品のみ
Const P_CON_HANSEIHIN_KUBUN_ALL                     = 9   '全て

'経費科目食材包含区分
Const P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE   = 0   '含まない
Const P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE   = 1   '含む

'分類別棚卸区分
Const P_CON_BUNRUI_TANAOROSI_KUBUN_NOTPERFORM       = 0   '分類別棚卸を実施しない
Const P_CON_BUNRUI_TANAOROSI_KUBUN_PERFORM          = 1   '分類別棚卸を実施する

'棚卸理論値使用区分
Const P_CON_TANAOROSI_RIRONTI_NOTUSE_KUBUN          = 0   '使用しない(棚卸数=0)
Const P_CON_TANAOROSI_RIRONTI_USE_KUBUN             = 1   '使用する(棚卸数=理論値)

'棚卸実施区分
Const P_CON_TANAOROSI_JISSI_BUMON_KUBUN             = 1   '部門単位
Const P_CON_TANAOROSI_JISSI_TENPO_KUBUN             = 2   '店舗単位

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-1)
P_CON_MAX_YEAR = (Year(Now)+0)

'【帳票出力タイプ】
Const P_CON_PDF_TYPE_PREVIEW1   = "tgr190_1"  '棚卸記入表A(分類コード順-理論在庫あり)
Const P_CON_PDF_TYPE_PREVIEW2   = "tgr190_2"  '棚卸記入表A(分類コード順-理論在庫なし)
Const P_CON_PDF_TYPE_PREVIEW3   = "tgr190_3"  '棚卸記入表A(食材コード順-理論在庫あり)
Const P_CON_PDF_TYPE_PREVIEW4   = "tgr190_4"  '棚卸記入表A(食材コード順-理論在庫なし)
Const P_CON_PDF_TYPE_PREVIEW5   = "tgr190_5"  '棚卸記入表B(分類コード順-理論在庫あり)
Const P_CON_PDF_TYPE_PREVIEW6   = "tgr190_6"  '棚卸記入表B(分類コード順-理論在庫なし)
Const P_CON_PDF_TYPE_PREVIEW7   = "tgr190_7"  '棚卸記入表B(食材コード順-理論在庫あり)
Const P_CON_PDF_TYPE_PREVIEW8   = "tgr190_8"  '棚卸記入表B(食材コード順-理論在庫なし)
Const P_CON_PDF_TYPE_PREVIEW9   = "tgr190_9"  '棚卸記入表バーコード(CODE128)
Const P_CON_PDF_TYPE_PREVIEW10  = "tgr190_10" '棚卸記入表バーコード(JAN)
Const P_CON_PDF_TYPE_PREVIEW11  = "tgr190_11" '棚卸記入表A(分類コード順-理論在庫あり, 備考あり)
Const P_CON_PDF_TYPE_PREVIEW12  = "tgr190_12" '棚卸記入表A(分類コード順-理論在庫なし, 備考あり)
Const P_CON_PDF_TYPE_PREVIEW13  = "tgr190_13" '棚卸記入表A(食材コード順-理論在庫あり, 備考あり)
Const P_CON_PDF_TYPE_PREVIEW14  = "tgr190_14" '棚卸記入表A(食材コード順-理論在庫なし, 備考あり)

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

'ワーク作成処理内での「食材先頭ﾌﾗｸﾞの更新」部分におけるﾙｰﾌﾟ上限数
Const P_CON_SHOKUZAI_HEAD_FLG_UPDATE_LOOP_MAX = 500

'スクリプトタイムアウト秒数(プレビュー時)
Const P_CON_TIMEOUT_SEC_PREVIEW = 300

%>
