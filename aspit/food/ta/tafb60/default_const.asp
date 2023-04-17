<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.10.7 新規作成 by 吉村み
'*              : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161)ランクAB_No.30 by 川上
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TA_CSS '画面に合わせて'
    apstrProgramCss = "../tafb60/default.css?20170217a"
    apstrProgramJs  = "../tafb60/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "売上速報"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 1005
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
Dim apblnIsSV       'SVRユーザログインの場合True
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)
apblnIsTenpo    = (apstrWkComType = CON_TENPO)
apblnIsSV       = (apstrWkComType = CON_SV)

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
Const P_CON_SHORI_MODE_KENSAKU  = 1    '検索画面
Const P_CON_COL_KIGYO_DENPYO_NO = 2    '-- 企業伝票番号

'【結果コード】
Const P_CON_RESULT_CODE_SOKUHOU_DATA_NONE       = 101     '速報データを取り込む店舗がありません。
Const P_CON_RESULT_CODE_NO_SOKUHOU_DATA         = 102     '速報データの取り込みを行っていません。
Const P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE = 103     '売上基本マスタに必要なデータが存在しませんでした。

'【表示順】
Const P_CON_URIAGE_KINGAKU = 0	    '売上金額順
Const P_CON_KYAKUSUU       = 1	    '客数順
Const P_CON_TENPO_CD       = 2	    '店舗コード順

'【表示条件】
Const P_CON_JUN_URIAGE_ZEIKOMI = 0	'純売上（税込）
Const P_CON_JUN_URIAGE_ZEINUKI = 1	'純売上（税抜）
Const P_CON_SOU_URIAGE_ZEIKOMI = 2	'総売上（税込）
Const P_CON_SOU_URIAGE_ZEINUKI = 3	'総売上（税抜）

'【出力内容】
Const P_CON_TENPO_MEISAI  = 0	    '店舗明細
Const P_CON_SOU_GOUKEI    = 1	    '総合計
Const P_CON_MEISAI_GOUKEI = 2	    '店舗明細＋総合計

'【取消項目表示】
Const P_CON_HYOUJI_SINAI = 0	    '表示しない
Const P_CON_HYOUJI_SURU  = 1	    '表示する

'【対象条件】
Const P_CON_RAITEN_JIKAN = 0	    '来店時間
Const P_CON_SEISAN_JIKAN = 1	    '精算時間

'【出力順(時間別)】
Const P_CON_KYAKUSUU_JUN = 0	    '客数順
Const P_CON_KINGAKU      = 1	    '金額順
Const P_CON_JIKAN        = 2	    '時間順

'【出力順(ﾒﾆｭｰ別)】
Const P_CON_KINGAKU_JUN = 0	        '金額順
Const P_CON_SUURYOU_JUN = 1	        '数量順
Const P_CON_ARARI_JUN   = 2	        '粗利順

'【取込処理起動ﾌﾗｸﾞ】
Const P_CON_EXE_NO_KICK = 0         '取込処理を起動しない
Const P_CON_EXE_KICK    = 1         '取込処理を起動する

'【取込処理ｽﾃｰﾀｽ】
Const P_CON_STATUS_SHORITYUU = 2    '処理中
Const P_CON_STATUS_ERROR     = 99   'エラー

'【リロード時間】
Const P_CON_RELOAD_TIME = 3000      '取込処理未完了時、リロードする時間

'【時間帯ﾌﾗｸﾞ】
Const P_CON_JIKANTAI_FLG_JIKAN   = 0    '時間
Const P_CON_JIKANTAI_FLG_MEISHOU = 1    '名称

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-1)
P_CON_MAX_YEAR = (Year(Now))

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
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA


%>
