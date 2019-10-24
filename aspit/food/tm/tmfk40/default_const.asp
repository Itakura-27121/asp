<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_SEISAN_KANRI

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TM_CSS '画面に合わせて'
    apstrProgramCss = "../tmfk40/default.css"
    apstrProgramJs  = "../tmfk40/default.js"


'【タイトル】
Const P_CON_TITLE_BROWSER = "生産管理対象メニューマスタ"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13043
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


'【区分値】



'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 500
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

Dim aparrMaxCount_Fukusya(4)
aparrMaxCount_Fukusya(0) = 5
aparrMaxCount_Fukusya(1) = 10
aparrMaxCount_Fukusya(2) = 15
aparrMaxCount_Fukusya(3) = 20
aparrMaxCount_Fukusya(4) = 25

'【管理区分】
Const P_CON_KANRITAISYO_ALL = 99
Const P_CON_KANRITAISYO_TAISYO = 9
Const P_CON_KANRITAISYO_TAISYOGAI = 0
Const P_CON_KANRITAISYO_MOCHIKOMI = 1
Const P_CON_KANRITAISYO_TENPOSEISAN = 2
Const P_CON_KANRITAISYO_TENPOSEISANMOCHIKOMI = 3
Const P_CON_KANRITAISYO_TENPOSEISANMOCHIDASHI = 4
    
'【取扱い判断区分】
Const P_CON_TORIATSUKAI_CHU = 0
Const P_CON_TORIATSUKAI_MAE = 1
Const P_CON_TORIATSUKAI_END = 2
    
'【数値設定】
Const P_CON_SETTEI_JOKYO_ALL        = 1     '全て
Const P_CON_SETTEI_JOKYO_ZUMI       = 2     '設定済み
Const P_CON_SETTEI_JOKYO_MISETTEI   = 3     '未設定

Const P_CON_MENUCDKUBUN_GYOTAI      = 1     'M_ﾒﾆｭｰ使用
Const P_CON_MENUCDKUBUN_TENPO       = 2     'M_店舗ﾒﾆｭｰ使用


'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

'コマンドボタン
Const P_CON_IMG_CMD_SAMPLE      = "../tmfk40/images/cmd_sample.gif"     'サンプル

Const P_CON_RESULT_CODE_NO_MENU_DATA    = 11        'メニューマスタなし
Const P_CON_RESULT_CODE_NO_DATA_FUKUSYA = 10		'複写元データなし
Const P_CON_RESULT_CODE_NO_DATA_SHOKUZAIMASTER = 12 '食材マスタなし
Dim P_CON_MSG_ERR001
    P_CON_MSG_ERR001 = "複写対象の生産管理対象メニューが存在しません。<br>複写元店舗を選択しなおしてください。"
Dim P_CON_MSG_INF001 
    P_CON_MSG_INF001 = "持込み食材データはありませんでした。<br>食材マスタより、登録設定を行ってください。"
%>
