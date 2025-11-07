<!-- default_const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.6.26  No.16_077 売上取込エラー改善（POSCUBE) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 21.7.7   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*              : Rev 21.11.2  No.215 スマレジとの売上連携対応（s-1091） by 西野
'*              : Rev 21.12.23 No.197 Okage株式会社との新規連携（s-1084）by 西野
'*              : Rev 25.9.17  V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TM_CSS '画面に合わせて'
    apstrProgramCss = "../tmfk10/default.css?20250917"
    apstrProgramJs  = "../tmfk10/default.js?20180706a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "売上データ取込設定"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 0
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

'【AspitID】
Dim apstrAspitID
apstrAspitID = CStr(SESSION("AspitID"))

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
Const P_CON_SHORI_MODE_TOUROKU    = 2    '新規登録
Const P_CON_SHORI_MODE_KOUSHIN    = 3    '更新
Const P_CON_SHORI_MODE_DOWNLOAD   = 4    'CSVダウンロード

'【ｻｰﾊﾞ優先ﾌﾗｸﾞ】
Const P_CON_SERVERPRIORITY_LOCAL         = 0    'レジの情報から取得（※旧ﾛｰｶﾙ優先）
Const P_CON_SERVERPRIORITY_SERVER        = 1    'ASPIT上のマスタから取得(詳細項目設定無し)（※旧ｻｰﾊﾞ優先）
Const P_CON_SERVERPRIORITY_SERVER_DETAIL = 2    'ASPIT上のマスタから取得(詳細項目設定有り)

'【TEC売上税抜計算】
Const P_CON_TEC_URIAGE_TAX_CALC_NOT_CALC = 0    'レジ情報のまま取込
Const P_CON_TEC_URIAGE_TAX_CALC_CALC     = 1    '税抜で計算

'【TEC売上税抜計算端数処理区分】
Const P_CON_TEC_URIAGE_TAX_CALC_HASU_KUBUN_FLOOR   = 0    '切捨て
Const P_CON_TEC_URIAGE_TAX_CALC_HASU_KUBUN_ROUND   = 1    '四捨五入
Const P_CON_TEC_URIAGE_TAX_CALC_HASU_KUBUN_CEILING = 2    '切上げ

'【区分値】



'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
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
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

'実行フォルダ物理パス（ファイルコピー実行用に使用）
Dim P_CON_PHISICAL_PATH
    P_CON_PHISICAL_PATH = Server.MapPath(LOAD_MAPPATH & "/food/tm/tmfk10")

'コマンドボタン
Const P_CON_IMG_CMD_UPDATE_ZENTEN   = "../tmfk10/images/UpdateZenten.gif"    'コマンド部の「全店準拠更新」ボタン
Const P_CON_IMG_CMD_REGISTRATIONPOS = "../tmfk10/images/RegistrationPos.gif" 'コマンド部「POS端末登録」ボタン

'その他画像
Const P_CON_IMG_BTN_NEXT_ZENTEN     = "../tmfk10/images/btn_NextZenten.gif"  '全店準拠の「次へ」ボタン
Const P_CON_IMG_PROGRESSBAR_1_ON  = "../tmfk10/images/progress1_ON.gif"    'プログレスバー用（画面１）
Const P_CON_IMG_PROGRESSBAR_2_ON  = "../tmfk10/images/progress2_ON.gif"    'プログレスバー用（画面２）
Const P_CON_IMG_PROGRESSBAR_3_ON  = "../tmfk10/images/progress3_ON.gif"    'プログレスバー用（画面３）
Const P_CON_IMG_PROGRESSBAR_4_ON  = "../tmfk10/images/progress4_ON.gif"    'プログレスバー用（画面４）
Const P_CON_IMG_PROGRESSBAR_5_ON  = "../tmfk10/images/progress5_ON.gif"    'プログレスバー用（画面５）
Const P_CON_IMG_PROGRESSBAR_6_ON  = "../tmfk10/images/progress6_ON.gif"    'プログレスバー用（画面６）
Const P_CON_IMG_PROGRESSBAR_7_ON  = "../tmfk10/images/progress7_ON.gif"    'プログレスバー用（画面７）
Const P_CON_IMG_PROGRESSBAR_8_ON  = "../tmfk10/images/progress8_ON.gif"    'プログレスバー用（画面８）
Const P_CON_IMG_PROGRESSBAR_9_ON  = "../tmfk10/images/progress9_ON.gif"    'プログレスバー用（画面９）
Const P_CON_IMG_PROGRESSBAR_1_OFF  = "../tmfk10/images/progress1_OFF.gif"  'プログレスバー用（画面１）
Const P_CON_IMG_PROGRESSBAR_2_OFF  = "../tmfk10/images/progress2_OFF.gif"  'プログレスバー用（画面２）
Const P_CON_IMG_PROGRESSBAR_3_OFF  = "../tmfk10/images/progress3_OFF.gif"  'プログレスバー用（画面３）
Const P_CON_IMG_PROGRESSBAR_4_OFF  = "../tmfk10/images/progress4_OFF.gif"  'プログレスバー用（画面４）
Const P_CON_IMG_PROGRESSBAR_5_OFF  = "../tmfk10/images/progress5_OFF.gif"  'プログレスバー用（画面５）
Const P_CON_IMG_PROGRESSBAR_6_OFF  = "../tmfk10/images/progress6_OFF.gif"  'プログレスバー用（画面６）
Const P_CON_IMG_PROGRESSBAR_7_OFF  = "../tmfk10/images/progress7_OFF.gif"  'プログレスバー用（画面７）
Const P_CON_IMG_PROGRESSBAR_8_OFF  = "../tmfk10/images/progress8_OFF.gif"  'プログレスバー用（画面８）
Const P_CON_IMG_PROGRESSBAR_9_OFF  = "../tmfk10/images/progress9_OFF.gif"  'プログレスバー用（画面９）

'進捗バーの画像を配列で定義（配列のため「ap…」で使用）
'画面番号との不一致になるとややこしいので、IDX「0」は使わず1～を使用
Dim apstrProgressBarImagePath_On(9)
Dim apstrProgressBarImagePath_Off(9)
apstrProgressBarImagePath_On(1) = P_CON_IMG_PROGRESSBAR_1_ON
apstrProgressBarImagePath_On(2) = P_CON_IMG_PROGRESSBAR_2_ON
apstrProgressBarImagePath_On(3) = P_CON_IMG_PROGRESSBAR_3_ON
apstrProgressBarImagePath_On(4) = P_CON_IMG_PROGRESSBAR_4_ON
apstrProgressBarImagePath_On(5) = P_CON_IMG_PROGRESSBAR_5_ON
apstrProgressBarImagePath_On(6) = P_CON_IMG_PROGRESSBAR_6_ON
apstrProgressBarImagePath_On(7) = P_CON_IMG_PROGRESSBAR_7_ON
apstrProgressBarImagePath_On(8) = P_CON_IMG_PROGRESSBAR_8_ON
apstrProgressBarImagePath_On(9) = P_CON_IMG_PROGRESSBAR_9_ON
apstrProgressBarImagePath_Off(1) = P_CON_IMG_PROGRESSBAR_1_OFF
apstrProgressBarImagePath_Off(2) = P_CON_IMG_PROGRESSBAR_2_OFF
apstrProgressBarImagePath_Off(3) = P_CON_IMG_PROGRESSBAR_3_OFF
apstrProgressBarImagePath_Off(4) = P_CON_IMG_PROGRESSBAR_4_OFF
apstrProgressBarImagePath_Off(5) = P_CON_IMG_PROGRESSBAR_5_OFF
apstrProgressBarImagePath_Off(6) = P_CON_IMG_PROGRESSBAR_6_OFF
apstrProgressBarImagePath_Off(7) = P_CON_IMG_PROGRESSBAR_7_OFF
apstrProgressBarImagePath_Off(8) = P_CON_IMG_PROGRESSBAR_8_OFF
apstrProgressBarImagePath_Off(9) = P_CON_IMG_PROGRESSBAR_9_OFF

'判定に必要なPOS種別
Const P_CON_POSTYPE_TEC         = 0     '東芝TEC（POS企業CDがこれだけ４桁）
Const P_CON_POSTYPE_CXD         = 3     'CXDネクスト（M_ｼｽﾃﾑ連携企業変換を使用）
Const P_CON_POSTYPE_SHARP       = 5     'SHARP（端末番号企業店舗変換使用）
Const P_CON_POSTYPE_FOODADDRESS = 6     'フードアドレス（旧コムネット）（端末番号企業店舗変換使用）
Const P_CON_POSTYPE_DEJIJAPAN   = 7     'デジジャパン（Delious）（FTPの起動区分が異なる、また端末番号の重複チェックが特殊）
Const P_CON_POSTYPE_BT4000      = 8     'カシオBT-4000
Const P_CON_POSTYPE_GLORY       = 11    'GLORY…売上区分、値引区分「POS区分」判定に使用
Const P_CON_POSTYPE_TNSI        = 12    'ネッツエスアイ（マグナス）…売上区分、値引区分「POS区分」判定に使用
Const P_CON_POSTYPE_POSCUBE     = 13    'poscube…売上区分、値引区分「POS区分」判定に使用
Const P_CON_POSTYPE_JSP         = 14    'JSP
Const P_CON_POSTYPE_NECF1OLD    = 71    '旧NECF1（NECI使用）
Const P_CON_POSTYPE_NOTLINK     = 98    '連携なし（ローカル集信）
Const P_CON_POSTYPE_MANUAL      = 99    '手動連携（手入力）
Const P_CON_POSTYPE_SUMAREG     = 20    'スマレジ
Const P_CON_POSTYPE_OKAGE       = 21    'OKAGE 
Const P_CON_POSTYPE_AIRREG      = 23    'Airレジ 

'判定に必要なメーカーCD
Const P_CON_MAKERCODE_TEC       = 2     'TEC（ST700系）のメーカーTEC

'更新終了ステータス
Const P_CON_RESULT_CODE_FINISH  = 11    '更新終了（1～4、8888、9999はG_CON_RESEULUT・・・で使用している）

'一括複写の端末番号チェック用ステータス
Const P_CON_RESULT_COPY_CODE_DUPE   = 21  '端末番号重複あり
Const P_CON_RESULT_COPY_CODE_ERROR  = 29  '端末番号チェックエラー

'全店設定にかかわる情報
'全店設定有無
Const P_CON_ZENTEN_NAME = "全店設定"    '表示に使用する名称

Const P_CON_ZENTEN_NOTHING      = 0     '全店設定無（数）
Const P_CON_ZENTEN_EXISTS       = 1     '全店設定在（数）

'ボタン表示有無
Const P_CON_BUTTON_DISPLAY_NO   = 0     'ボタン表示無し
Const P_CON_BUTTON_DISPLAY_YES  = 1     'ボタン表示有り
'画面番号
Const P_CON_GAMEN_NO_1 = 1      '新規
Const P_CON_GAMEN_NO_2 = 2      '流用元選択
Const P_CON_GAMEN_NO_3 = 3      '経路
Const P_CON_GAMEN_NO_4 = 4      '売上実績取込設定
Const P_CON_GAMEN_NO_5 = 5      'マスタ取込設定
Const P_CON_GAMEN_NO_6 = 6      '詳細設定
Const P_CON_GAMEN_NO_7 = 7      '売上区分設定
Const P_CON_GAMEN_NO_8 = 8      '値引区分設定
Const P_CON_GAMEN_NO_9 = 9      '税種類設定
'最大画面番号
Const P_CON_GAMEN_NO_MAX = 9

    '登録画面を表示する際の表示モード
    Const P_CON_DISPLAY_MODE_NEW    = 0  '新規（コマンド部から新規作成）
    Const P_CON_DISPLAY_MODE_UPDATE = 1  '更新（検索からデータ選択）

    '登録画面内の遷移モード
    Const P_CON_COMMIT_MODE_NORMAL = 0  '通常（最終確定無し、ワークの更新による画面遷移）
    Const P_CON_COMMIT_MODE_COMMIT = 1  'データ確定
    Const P_CON_COMMIT_MODE_DELETE = 2  '削除
    Const P_CON_COMMIT_MODE_COPY   = 3  '一括複写

    'PUTGET種類
    Const P_CON_PUTGETTYPE_PUT = 0  'PUTしてもらう
    Const P_CON_PUTGETTYPE_GET = 1  'GETしにいく

    '通信種類
    Const P_CON_TSUSHIN_FTP     = 0  'FTP
    Const P_CON_TSUSHIN_AIRTRIQ = 1  'AIRTRIQ

    '設定単位
    Const P_CON_CONFIG_BY_TENPO     = 0  '店舗単位（通常）
    Const P_CON_CONFIG_BY_KIGYO     = 1  '企業単位（デジジャパンなど）
    Const P_CON_CONFIG_NOT_SET      = 9  '設定無し（フードアドレスなど）

    '疎通要否
    Const P_CON_SOTSU_NEEDNOT  = 0  '疎通不要
    Const P_CON_SOTSU_NEED     = 1  '疎通必要
    Const P_CON_SOTSU_ALREADY  = 2  '疎通データすでにあり（同一企業、店舗、経路に対しての有無。同一SESSIONじゃなくてもOK）
    Const P_CON_SOTSU_CREATED  = 3  '確定データすでにあり（疎通後のMNT_FTP接続管理やZ_AirTriq管理対象のデータが既に存在する状態）

    Const P_CON_SOTSU_MESSAGE_NEEDNOT  = "疎通不要"
    Const P_CON_SOTSU_MESSAGE_NEED     = "疎通必要"
    Const P_CON_SOTSU_MESSAGE_ALREADY  = "疎通済み"

    '疎通結果の固定値
    Const P_CON_SOTSU_RESULTCD_BEFORE             = 0
    Const P_CON_SOTSU_RESULTCD_CONNECT            = 1
    Const P_CON_SOTSU_RESULTCD_NEEDNOT            = 8
    Const P_CON_SOTSU_RESULTCD_ERROR              = 9
    '疎通結果の固定名
    Const P_CON_SOTSU_RESULTNAME_BEFORE             = "疎通確認前"
    Const P_CON_SOTSU_RESULTNAME_CONNECT            = "通信確立"
    Const P_CON_SOTSU_RESULTNAME_NEEDNOT            = "疎通不要"
    Const P_CON_SOTSU_RESULTNAME_ERROR              = "通信エラー"

    Const P_CON_KUBUN_GAMEN_MESSAGE_ZENTEN  = "　　※全店設定の全てのフォーマットに反映されます"

    Const P_CON_COMMITMESSAGE_COMMIT        = "売上データの取込設定が完了しました。"
    Const P_CON_COMMITMESSAGE_DELETE        = "売上データの取込設定削除が完了しました。"
    Const P_CON_COMMITMESSAGE_SOTSUERROR    = "相手先サーバーの設定が完了していない為、設定が完了しておりません。<br/>相手先サーバーの設定完了後に再度、更新を実施してください。"

    Const P_CON_ALERTMESSAGE_FOLLOWTENPO_EXIST  = "全店設定に準拠する店舗設定が存在するため、削除できません。"
    Const P_CON_ALERT_MESSAGE_CSVDL_TARGET_NONE = "CSV出力対象がありません。\n検索を行ってから再度ダウンロードを行ってください。"

    'AIRTRIQの固定情報
    Const P_CON_AIRTRIQ_SERVERPATH_MASTER    = "/Collaboration/master/"
    Const P_CON_AIRTRIQ_SERVERPATH_LOCALDATA = "/Collaboration/localdata/"
    Const P_CON_AIRTRIQ_LOCALPATH_MASTER     = "M:\senddata\master\"
    Const P_CON_AIRTRIQ_LOCALPATH_LOCALDATA  = "M:\recvdata\localdata\"
    Const P_CON_AIRTRIQ_USERID_MASTER        = "master"
    Const P_CON_AIRTRIQ_USERID_LOCALDATA     = "localdata"
    Const P_CON_AIRTRIQ_PASSWORD_MASTER      = "c4dYwEq3"
    Const P_CON_AIRTRIQ_PASSWORD_LOCALDATA   = "3RvZsD8D"

    'ワークテーブルからの取得（基本）IDX【修正POINT：実績項目追加】【修正POINT：詳細項目追加】
    Const P_CON_IDX_SESSIONID                            = 0
    Const P_CON_IDX_CREATEDATE                           = 1
    Const P_CON_IDX_SERVERNAME                           = 2
    Const P_CON_IDX_KIGYOCD                              = 3
    Const P_CON_IDX_TENPOCD                              = 4
    Const P_CON_IDX_POSTYPE                              = 5
    Const P_CON_IDX_MAKERCD                              = 6
    Const P_CON_IDX_POSNAME                              = 7
    Const P_CON_IDX_KEIROCD                              = 8
    Const P_CON_IDX_KIGYONAME                            = 9
    Const P_CON_IDX_TENPONAME                            = 10
    Const P_CON_IDX_FORMATNAME                           = 11
    Const P_CON_IDX_MAKERNAME                            = 12
    Const P_CON_IDX_KEIRONAME                            = 13
    Const P_CON_IDX_KANRI_KIGYOCD                        = 14
    Const P_CON_IDX_KANRI_TENPOCD                        = 15
    Const P_CON_IDX_KANRI_POSTYPE                        = 16
    Const P_CON_IDX_KANRI_TANMATSU_NO                    = 17
    Const P_CON_IDX_KANRI_POSKIGYOCD                     = 18
    Const P_CON_IDX_KANRI_NEBIKIMASTER_RCV               = 19
    Const P_CON_IDX_KANRI_URIAGEMASTER_RCV               = 20
    Const P_CON_IDX_KANRI_MENUMASTER_RCV                 = 21
    Const P_CON_IDX_KANRI_MENUBUMONMASTER_RCV            = 22
    Const P_CON_IDX_KANRI_KYAKUSOMASTER_RCV              = 23
    Const P_CON_IDX_KANRI_CREDITMASTER_RCV               = 24
    Const P_CON_IDX_KANRI_MENU_TAX                       = 25
    Const P_CON_IDX_KANRI_MENU_DISCOUNTSEPARATE          = 26
    Const P_CON_IDX_KANRI_TIME_TAX                       = 27
    Const P_CON_IDX_KANRI_TIME_DISCOUNTSEPARATE          = 28
    Const P_CON_IDX_KANRI_TIME_SEATCHARGE                = 29
    Const P_CON_IDX_KANRI_TIME_SERVICE                   = 30
    Const P_CON_IDX_KANRI_TIME_DISCOUNTPAY               = 31
    Const P_CON_IDX_KANRI_KYAKU_TAX                      = 32
    Const P_CON_IDX_KANRI_KYAKU_DISCOUNTSEPARATE         = 33
    Const P_CON_IDX_KANRI_KYAKU_SEATCHARGE               = 34
    Const P_CON_IDX_KANRI_KYAKU_SERVICE                  = 35
    Const P_CON_IDX_KANRI_KYAKU_DISCOUNTPAY              = 36
    Const P_CON_IDX_KANRI_TICKETTAX                      = 37
    Const P_CON_IDX_KANRI_KOBETSUTORIKOMI                = 38
    Const P_CON_IDX_KANRI_KOBETSUKIGYOPATH               = 39
    Const P_CON_IDX_KANRI_TENPOS                         = 40
    Const P_CON_IDX_KANRI_NECACTUSE                      = 41
    Const P_CON_IDX_KANRI_JIKANMENUJISSEKI_RCV           = 42
    Const P_CON_IDX_KANRI_INOUT_RCV                      = 43
    Const P_CON_IDX_KANRI_TAKEOUT_MENUCD                 = 44
    Const P_CON_IDX_KANRI_TAKEOUT_REPLACECD              = 45
    Const P_CON_IDX_KANRI_TAKEOUT_MENUNAME               = 46
    Const P_CON_IDX_KANRI_EIGYOBI_GASSAN                 = 47
    Const P_CON_IDX_KANRI_WAYOF_MENURCV                  = 48
    Const P_CON_IDX_KANRI_KOBETSUMAILADDRESS             = 49
    Const P_CON_IDX_KANRI_OVERWRITE                      = 50
    Const P_CON_IDX_KANRI_MENUMASTER_DIFF                = 51
    Const P_CON_IDX_KANRI_NEC401DISCOUNT                 = 52
    Const P_CON_IDX_KANRI_JIKAN_RCV                      = 53
    Const P_CON_IDX_KANRI_MENUBETSU_RCV                  = 54
    Const P_CON_IDX_KANRI_KYAKUSOJISSEKI_RCV             = 55
    Const P_CON_IDX_KANRI_TICKETMACHINE_COUNT            = 56
    Const P_CON_IDX_KANRI_OPENTIME                       = 57
    Const P_CON_IDX_KANRI_OPENTIME_KUBUN                 = 58
    Const P_CON_IDX_KANRI_MENUCD_SHUTOKUMOTO_KUBUN       = 59  'ﾒﾆｭｰCD取得元区分
    Const P_CON_IDX_KANRI_SERVERPRIORITY                 = 60
    Const P_CON_IDX_KANRI_JIKAN_KYAKUSO                  = 61  '時間別客層取込ﾌﾗｸﾞ
    Const P_CON_IDX_KANRI_MEISAI_PAY                     = 62  '支払明細取込ﾌﾗｸﾞ
    Const P_CON_IDX_KANRI_MEISAI_DISCOUNT                = 63  '値引明細取込ﾌﾗｸﾞ
    Const P_CON_IDX_KANRI_TICKETURIAGE                   = 64  'チケット売上取込ﾌﾗｸﾞ
    Const P_CON_IDX_KANRI_CREDITURIAGE                   = 65  'クレジット売上取込ﾌﾗｸﾞ
    Const P_CON_IDX_KANRI_TORIKESHI                      = 66  '取消明細取込ﾌﾗｸﾞ
    Const P_CON_IDX_KANRI_SOKUHOU                        = 67  '売上速報取込ﾌﾗｸﾞ
    Const P_CON_IDX_KANRI_TEC_FREE1_KUBUN                = 68  'TECﾌﾘｰ1集計区分
    Const P_CON_IDX_KANRI_TEC_FREE2_KUBUN                = 69  'TECﾌﾘｰ2集計区分
    Const P_CON_IDX_KANRI_TEC_FREE3_KUBUN                = 70  'TECﾌﾘｰ3集計区分
    Const P_CON_IDX_KANRI_TEC_MENU_FREE_KUBUN            = 71  'TECﾒﾆｭｰ別ﾌﾘｰ集計区分
    Const P_CON_IDX_KANRI_TEC_URIAGE_TAX_CALC            = 72  'TEC売上税抜計算
    Const P_CON_IDX_KANRI_TEC_URIAGE_TAX_CALC_HASU_KUBUN = 73  'TEC売上税抜計算端数処理区分
    Const P_CON_IDX_KANRI_POSCUBE_REDUCED_TAX_RATE_FLAG  = 74  'poscube軽減税率対応ﾌﾗｸﾞ
    Const P_CON_IDX_KANRI_EXPLANATION                    = 75
    Const P_CON_IDX_FUKA_SHUSHINENDDAY                   = 76
    Const P_CON_IDX_FUKA_EXPLANATION                     = 77
    Const P_CON_IDX_TANMATSU_TAX_HASU                    = 78
    Const P_CON_IDX_FUKA_SERVERPRIORITY_TAIKEI           = 79  'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
    Const P_CON_IDX_FUKA_SERVERPRIORITY_MEISHO           = 80  'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
    Const P_CON_IDX_FUKA_SERVERPRIORITY_GENKA            = 81  'ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
    Const P_CON_IDX_FUKA_TAX_TYPE_SET_FLAG               = 82  '税種類設定ﾌﾗｸﾞ
    Const P_CON_IDX_FUKA_NEW_TAX_TYPE_START_DATE         = 83  '新税種類開始日
    Const P_CON_IDX_KANRI_URIAGE_BASE_DATETIME           = 84  '売上日判断基準日時
    Const P_CON_IDX_KANRI_URIAGETICKETMASTER_RCV         = 85  '売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ
    Const P_CON_IDX_KANRI_MENUGROUPMASTER_RCV            = 86  'ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ
    Const P_CON_IDX_KANRI_TANPIN_DISCOUNT_FLAG           = 87  '日報単品値割引ﾌﾗｸﾞ


    '売上ﾃﾞｰﾀ取込管理のIDX【修正POINT：実績項目追加】【修正POINT：詳細項目追加】
    Const P_CON_IDX_WORKKANRI_SESSIONID                      = 0   'SessionID
    Const P_CON_IDX_WORKKANRI_CREATEDATE                     = 1   '作成日時
    Const P_CON_IDX_WORKKANRI_SERVERNAME                     = 2   'サーバ名
    Const P_CON_IDX_WORKKANRI_KIGYOCD                        = 3   '企業CD
    Const P_CON_IDX_WORKKANRI_TENPOCD                        = 4   '店舗CD
    Const P_CON_IDX_WORKKANRI_POSTYPE                        = 5   'POS種別
    Const P_CON_IDX_WORKKANRI_TANMATSU_NO                    = 6   '端末番号
    Const P_CON_IDX_WORKKANRI_POSKIGYOCD                     = 7   'POS企業CD
    Const P_CON_IDX_WORKKANRI_NEBIKIMASTER_RCV               = 8   '値引区分ﾏｽﾀ取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_URIAGEMASTER_RCV               = 9   '売上区分ﾏｽﾀ取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_MENUMASTER_RCV                 = 10  'ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_MENUBUMONMASTER_RCV            = 11  'ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_KYAKUSOMASTER_RCV              = 12  '客層ﾏｽﾀ取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_CREDITMASTER_RCV               = 13  'ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_MENU_TAX                       = 14  'ﾒﾆｭｰ別税ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_MENU_DISCOUNTSEPARATE          = 15  'ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TIME_TAX                       = 16  '時間別税抜ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TIME_DISCOUNTSEPARATE          = 17  '時間別単品値引ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TIME_SEATCHARGE                = 18  '時間別席料ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TIME_SERVICE                   = 19  '時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TIME_DISCOUNTPAY               = 20  '時間別値引ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_KYAKU_TAX                      = 21  '客層別税ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_KYAKU_DISCOUNTSEPARATE         = 22  '客層別単品値引ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_KYAKU_SEATCHARGE               = 23  '客層別席料ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_KYAKU_SERVICE                  = 24  '客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_KYAKU_DISCOUNTPAY              = 25  '客層別値引ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TICKETTAX                      = 26  'ﾁｹｯﾄ税抜ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_KOBETSUTORIKOMI                = 27  '個別取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_KOBETSUKIGYOPATH               = 28  '個別企業受信ﾊﾟｽ
    Const P_CON_IDX_WORKKANRI_TENPOS                         = 29  'ﾃﾝﾎﾟｽﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_NECACTUSE                      = 30  'NECACT部門使用区分
    Const P_CON_IDX_WORKKANRI_JIKANMENUJISSEKI_RCV           = 31  '時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_INOUT_RCV                      = 32  'INOUT取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TAKEOUT_MENUCD                 = 33  'ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD
    Const P_CON_IDX_WORKKANRI_TAKEOUT_REPLACECD              = 34  'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD
    Const P_CON_IDX_WORKKANRI_TAKEOUT_MENUNAME               = 35  'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称
    Const P_CON_IDX_WORKKANRI_EIGYOBI_GASSAN                 = 36  '営業日合算ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_WAYOF_MENURCV                  = 37  '店舗ﾒﾆｭｰ取込方法
    Const P_CON_IDX_WORKKANRI_KOBETSUMAILADDRESS             = 38  '個別結果送信ﾒｰﾙｱﾄﾞﾚｽ
    Const P_CON_IDX_WORKKANRI_OVERWRITE                      = 39  '上書ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_MENUMASTER_DIFF                = 40  'ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_NEC401DISCOUNT                 = 41  'NEC合計値引401取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_JIKAN_RCV                      = 42  '時間別取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_MENUBETSU_RCV                  = 43  'ﾒﾆｭｰ別取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_KYAKUSOJISSEKI_RCV             = 44  '客層別取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TICKETMACHINE_COUNT            = 45  '券売機設置台数
    Const P_CON_IDX_WORKKANRI_OPENTIME                       = 46  '営業開始時刻
    Const P_CON_IDX_WORKKANRI_OPENTIME_KUBUN                 = 47  '営業時刻区分
    Const P_CON_IDX_WORKKANRI_MENUCD_SHUTOKUMOTO_KUBUN       = 48  'ﾒﾆｭｰCD取得元区分
    Const P_CON_IDX_WORKKANRI_SERVERPRIORITY                 = 49  'ｻｰﾊﾞ優先ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_JIKAN_KYAKUSO                  = 50  '時間別客層取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_MEISAI_PAY                     = 51  '支払明細取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_MEISAI_DISCOUNT                = 52  '値引明細取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TICKETURIAGE                   = 53  'チケット売上取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_CREDITURIAGE                   = 54  'クレジット売上取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TORIKESHI                      = 55  '取消明細取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_SOKUHOU                        = 56  '売上速報取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TECFREE1SHUKEIKUBUN            = 57  'TECﾌﾘｰ1集計区分
    Const P_CON_IDX_WORKKANRI_TECFREE2SHUKEIKUBUN            = 58  'TECﾌﾘｰ2集計区分
    Const P_CON_IDX_WORKKANRI_TECFREE3SHUKEIKUBUN            = 59  'TECﾌﾘｰ3集計区分
    Const P_CON_IDX_WORKKANRI_TECMENUFREESHUKEIKUBUN         = 60  'TECﾒﾆｭｰ別ﾌﾘｰ集計区分
    Const P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC            = 61  'TEC売上税抜計算
    Const P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC_HASU_KUBUN = 62  'TEC売上税抜計算端数処理区分
    Const P_CON_IDX_WORKKANRI_POSCUBE_REDUCED_TAX_RATE_FLAG  = 63  'poscube軽減税率対応ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_EXPLANATION                    = 64  '項目説明
    Const P_CON_IDX_WORKKANRI_TAX_HASUSYORI                  = 65  '消費税端数処理
    Const P_CON_IDX_WORKKANRI_MASTER_DATA_RENKEIZUMI         = 66  'ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_URIAGE_BASE_DATETIME           = 67  '売上日判断基準日時
    Const P_CON_IDX_WORKKANRI_URIAGETICKETMASTER_RCV         = 68  '売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_MENUGROUPMASTER_RCV            = 69  'ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKANRI_TANPIN_DISCOUNT_FLAG           = 70  '日報単品値割引ﾌﾗｸﾞ

    'WM_売上ﾃﾞｰﾀ取込管理_付加情報のIDX
    Const P_CON_IDX_WORKFUKA_SESSIONID               = 0   'SessionID
    Const P_CON_IDX_WORKFUKA_CREATEDATE              = 1   '作成日時
    Const P_CON_IDX_WORKFUKA_SERVERNAME              = 2   'サーバー名
    Const P_CON_IDX_WORKFUKA_KIGYOCD                 = 3   '企業CD
    Const P_CON_IDX_WORKFUKA_TENPOCD                 = 4   '店舗CD
    Const P_CON_IDX_WORKFUKA_POSTYPE                 = 5   'POS種別
    Const P_CON_IDX_WORKFUKA_MAKERCD                 = 6   'ﾒｰｶｰCD
    Const P_CON_IDX_WORKFUKA_POSNAME                 = 7   'POS機種名
    Const P_CON_IDX_WORKFUKA_KEIROCD                 = 8   '経路CD
    Const P_CON_IDX_WORKFUKA_LOGINID                 = 9   'ﾛｸﾞｲﾝID
    Const P_CON_IDX_WORKFUKA_PASSWORD                = 10  'ﾊﾟｽﾜｰﾄﾞ
    Const P_CON_IDX_WORKFUKA_FOLDERPATH              = 11  'ﾌｫﾙﾀﾞﾊﾟｽ
    Const P_CON_IDX_WORKFUKA_TENPO_EXPLANATION       = 12  '店舗説明
    Const P_CON_IDX_WORKFUKA_SHUSHINENDDAY           = 13  '集信終了日
    Const P_CON_IDX_WORKFUKA_SOKUHOUDATAPATH         = 14  '速報ﾃﾞｰﾀ受信ﾊﾟｽ
    Const P_CON_IDX_WORKFUKA_SERVERPRIORITY_TAIKEI   = 15  'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
    Const P_CON_IDX_WORKFUKA_SERVERPRIORITY_MEISHO   = 16  'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
    Const P_CON_IDX_WORKFUKA_SERVERPRIORITY_GENKA    = 17  'ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
    Const P_CON_IDX_WORKFUKA_TAX_TYPE_SET_FLAG       = 18  '税種類設定ﾌﾗｸﾞ
    Const P_CON_IDX_WORKFUKA_NEW_TAX_TYPE_START_DATE = 19  '新税種類開始日

    'M_売上ﾃﾞｰﾀ取込管理_付加情報のIDX
    Const P_CON_IDX_MASTERFUKA_KIGYOCD                 = 0   '企業CD
    Const P_CON_IDX_MASTERFUKA_TENPOCD                 = 1   '店舗CD
    Const P_CON_IDX_MASTERFUKA_POSTYPE                 = 2   'POS種別
    Const P_CON_IDX_MASTERFUKA_MAKERCD                 = 3   'ﾒｰｶｰCD
    Const P_CON_IDX_MASTERFUKA_POSNAME                 = 4   'POS機種名
    Const P_CON_IDX_MASTERFUKA_KEIROCD                 = 5   '経路CD
    Const P_CON_IDX_MASTERFUKA_LOGINID                 = 6   'ﾛｸﾞｲﾝID
    Const P_CON_IDX_MASTERFUKA_PASSWORD                = 7   'ﾊﾟｽﾜｰﾄﾞ
    Const P_CON_IDX_MASTERFUKA_FOLDERPATH              = 8   'ﾌｫﾙﾀﾞﾊﾟｽ
    Const P_CON_IDX_MASTERFUKA_TENPO_EXPLANATION       = 9   '店舗説明
    Const P_CON_IDX_MASTERFUKA_SHUSHINENDDAY           = 10  '集信終了日
    Const P_CON_IDX_MASTERFUKA_SOKUHOUDATAPATH         = 11  '速報ﾃﾞｰﾀ受信ﾊﾟｽ
    Const P_CON_IDX_MASTERFUKA_SERVERPRIORITY_TAIKEI   = 12  'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
    Const P_CON_IDX_MASTERFUKA_SERVERPRIORITY_MEISHO   = 13  'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
    Const P_CON_IDX_MASTERFUKA_SERVERPRIORITY_GENKA    = 14  'ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
    Const P_CON_IDX_MASTERFUKA_TAX_TYPE_SET_FLAG       = 15  '税種類設定ﾌﾗｸﾞ
    Const P_CON_IDX_MASTERFUKA_NEW_TAX_TYPE_START_DATE = 16  '新税種類開始日

    'フォーマット（POS種別）のIDX
    Const P_CON_IDX_FORMAT_POSTYPE               = 0
    Const P_CON_IDX_FORMAT_FORMATNAME            = 1
    Const P_CON_IDX_FORMAT_GAMEN1                = 2
    Const P_CON_IDX_FORMAT_GAMEN2                = 3
    Const P_CON_IDX_FORMAT_GAMEN3                = 4
    Const P_CON_IDX_FORMAT_GAMEN4                = 5
    Const P_CON_IDX_FORMAT_GAMEN5                = 6
    Const P_CON_IDX_FORMAT_GAMEN6                = 7
    Const P_CON_IDX_FORMAT_GAMEN7                = 8
    Const P_CON_IDX_FORMAT_GAMEN8                = 9
    Const P_CON_IDX_FORMAT_GAMEN9                = 10
    Const P_CON_IDX_FORMAT_URIAGERENKEI          = 11
    Const P_CON_IDX_FORMAT_URIAGETICKETUSE       = 12
    Const P_CON_IDX_FORMAT_URIAGEKAGEN           = 13
    Const P_CON_IDX_FORMAT_URIAGEJYOGEN          = 14
    Const P_CON_IDX_FORMAT_NEBIKIRENKEI          = 15
    Const P_CON_IDX_FORMAT_NEBIKITICKETUSE       = 16
    Const P_CON_IDX_FORMAT_NEBIKIKAGEN           = 17
    Const P_CON_IDX_FORMAT_NEBIKIJYOGEN          = 18
    Const P_CON_IDX_FORMAT_SYUSINRECORD          = 19
    Const P_CON_IDX_FORMAT_ZENTENUSE             = 20
    Const P_CON_IDX_FORMAT_POSKIGYOCDUSE         = 21
    Const P_CON_IDX_FORMAT_POSTANMATSUNOUSE      = 22
    Const P_CON_IDX_FORMAT_GAMENUSEMAX           = 23

    '固定名
    Const P_CON_IDX_FIXEDNAME_POSTYPE            = 0
    Const P_CON_IDX_FIXEDNAME_URIAGENEBIKI       = 1
    Const P_CON_IDX_FIXEDNAME_KUBUNCD            = 2
    Const P_CON_IDX_FIXEDNAME_HENSYUFLAG         = 3
    Const P_CON_IDX_FIXEDNAME_NAME               = 4

    '企業
    Const P_CON_IDX_KIGYO_KIGYOCD                 = 0
    Const P_CON_IDX_KIGYO_KIGYONAME               = 1
    Const P_CON_IDX_KIGYO_KIGYORYAKUSYO           = 2
    Const P_CON_IDX_KIGYO_KIGYOKANA               = 3

    '店舗
    Const P_CON_IDX_TENPO_KIGYOCD                 = 0
    Const P_CON_IDX_TENPO_TENPOCD                 = 1
    Const P_CON_IDX_TENPO_TENPONAME               = 2
    Const P_CON_IDX_TENPO_TENPOKANA               = 3

    'POSメーカー
    Const P_CON_IDX_MAKER_MAKERCD                 = 0
    Const P_CON_IDX_MAKER_MAKERNAME               = 1

    'POSメーカー（カウントあり）
    Const P_CON_IDX_POSNAME_MAKERCD               = 0
    Const P_CON_IDX_POSNAME_NAME                  = 1
    Const P_CON_IDX_POSNAME_HYOJIJYUN             = 2
    Const P_CON_IDX_POSNAME_USED_COUNT            = 3

    'メーカーとフォーマットの相関
    Const P_CON_IDX_MAKERFORMAT_MAKERCD           = 0
    Const P_CON_IDX_MAKERFORMAT_POSTYPE           = 1
    Const P_CON_IDX_MAKERFORMAT_MAKERNAME         = 2
    Const P_CON_IDX_MAKERFORMAT_FORMATNAME        = 3
    Const P_CON_IDX_MAKERFORMAT_PATH              = 4

    '経路のIDX
    Const P_CON_IDX_KEIRO_KEIROCD                  = 0
    Const P_CON_IDX_KEIRO_KEIRONAME                = 1
    Const P_CON_IDX_KEIRO_PUTGET                   = 2
    Const P_CON_IDX_KEIRO_TSUSHIN                  = 3
    Const P_CON_IDX_KEIRO_CONFIG                   = 4
    Const P_CON_IDX_KEIRO_IPADDRESS                = 5
    Const P_CON_IDX_KEIRO_IDPASSCHANGEFLG          = 6
    Const P_CON_IDX_KEIRO_USERID                   = 7
    Const P_CON_IDX_KEIRO_PASSWORD                 = 8
    Const P_CON_IDX_KEIRO_SERVERFOLDERCHANGEFLG    = 9
    Const P_CON_IDX_KEIRO_SERVERFOLDER             = 10
    Const P_CON_IDX_KEIRO_FOLDERCHANGEKIGYOCD      = 11
    Const P_CON_IDX_KEIRO_FOLDERCHANGETENPOCD      = 12
    Const P_CON_IDX_KEIRO_LOCALFOLDER              = 13
    Const P_CON_IDX_KEIRO_LOCALFOLDERCHANGEKIGYOCD = 14
    Const P_CON_IDX_KEIRO_LOCALFOLDERCHANGETENPOCD = 15
    Const P_CON_IDX_KEIRO_ASCIIBINARY              = 16
    Const P_CON_IDX_KEIRO_TARGETFILENAME           = 17
    Const P_CON_IDX_KEIRO_BACKUPFILENAME           = 18
    Const P_CON_IDX_KEIRO_BOOTTYPE                 = 19
    Const P_CON_IDX_KEIRO_DIRECTION                = 20
    Const P_CON_IDX_KEIRO_BACKUPTYPE               = 21
    Const P_CON_IDX_KEIRO_CHECKFILEEXT             = 22
    Const P_CON_IDX_KEIRO_GETFILEEXT               = 23
    Const P_CON_IDX_KEIRO_NOTE                     = 24
    Const P_CON_IDX_KEIROSOKAN_POSTYPE             = 25
    Const P_CON_IDX_KEIROSOKAN_KEIROCD             = 26
    Const P_CON_IDX_KEIROSOKAN_BASE_PATH           = 27
    Const P_CON_IDX_KEIROSOKAN_BASE_KIGYOSWAPCD    = 28
    Const P_CON_IDX_KEIROSOKAN_BASE_TENPOSWAPCD    = 29
    Const P_CON_IDX_KEIROSOKAN_BASE_KENGEN         = 30
    Const P_CON_IDX_KEIROSOKAN_EACH_PATH           = 31
    Const P_CON_IDX_KEIROSOKAN_EACH_KIGYOSWAPCD    = 32
    Const P_CON_IDX_KEIROSOKAN_EACH_TENPOSWAPCD    = 33
    Const P_CON_IDX_KEIROSOKAN_EACH_KENGEN         = 34
    Const P_CON_IDX_KEIROSOKAN_SOKUHOU_PATH        = 35
    Const P_CON_IDX_KEIROSOKAN_SOKUHOU_KIGYOSWAPCD = 36
    Const P_CON_IDX_KEIROSOKAN_SOKUHOU_TENPOSWAPCD = 37
    Const P_CON_IDX_KEIROSOKAN_SOKUHOU_KENGEN      = 38

    '経路のIDX(全店準拠取得時)
    Const P_CON_IDX_ZENTENKEIRO_KEIROCD               = 0
    Const P_CON_IDX_ZENTENKEIRO_KEIRONAME             = 1
    Const P_CON_IDX_ZENTENKEIRO_IDPASSCHANGEFLG       = 2
    Const P_CON_IDX_ZENTENKEIRO_USERID                = 3
    Const P_CON_IDX_ZENTENKEIRO_PASSWORD              = 4
    Const P_CON_IDX_ZENTENKEIRO_SERVERFOLDERCHANGEFLG = 5
    Const P_CON_IDX_ZENTENKEIRO_SERVERFOLDER          = 6
    Const P_CON_IDX_ZENTENKEIRO_FOLDERCHANGEKIGYOCD   = 7
    Const P_CON_IDX_ZENTENKEIRO_FOLDERCHANGETENPOCD   = 8
    Const P_CON_IDX_ZENTENKEIRO_SERVERPRIORITY_TAIKEI = 9
    Const P_CON_IDX_ZENTENKEIRO_SERVERPRIORITY_MEISHO = 10
    Const P_CON_IDX_ZENTENKEIRO_SERVERPRIORITY_GENKA  = 11

    '疎通WORKのINDEX
    Const P_CON_IDX_WORKSOTSU_SESSIONID               = 0
    Const P_CON_IDX_WORKSOTSU_CREATEDATE              = 1
    Const P_CON_IDX_WORKSOTSU_SERVERNAME              = 2
    Const P_CON_IDX_WORKSOTSU_KIGYOCD                 = 3
    Const P_CON_IDX_WORKSOTSU_TENPOCD                 = 4
    Const P_CON_IDX_WORKSOTSU_KEIROCD                 = 5
    Const P_CON_IDX_WORKSOTSU_KEIRONAME               = 6
    Const P_CON_IDX_WORKSOTSU_PUTGET                  = 7
    Const P_CON_IDX_WORKSOTSU_TSUSHIN                 = 8
    Const P_CON_IDX_WORKSOTSU_IPADDRESS               = 9
    Const P_CON_IDX_WORKSOTSU_USERID                  = 10
    Const P_CON_IDX_WORKSOTSU_PASSWORD                = 11
    Const P_CON_IDX_WORKSOTSU_SERVERFOLDER            = 12
    Const P_CON_IDX_WORKSOTSU_BACKUPTYPE              = 13
    Const P_CON_IDX_WORKSOTSU_ASCIIBINARY             = 14
    Const P_CON_IDX_WORKSOTSU_RESULT                  = 15

    '経路の固定文字
    Const P_CON_FOLDER_KIGYOCD = "__KIGYOCD__"
    Const P_CON_FOLDER_TENPOCD = "__TENPOCD__"

    '売上区分WORKのIDX
    Const P_CON_IDX_URIWK_SESSIONID               = 0
    Const P_CON_IDX_URIWK_CREATEDATE              = 1
    Const P_CON_IDX_URIWK_SERVERNAME              = 2
    Const P_CON_IDX_URIWK_KIGYOCD                 = 3
    Const P_CON_IDX_URIWK_TENPOCD                 = 4
    Const P_CON_IDX_URIWK_URIAGEKUBUNCD           = 5
    Const P_CON_IDX_URIWK_URIAGEKUBUN             = 6
    Const P_CON_IDX_URIWK_SHIHARAINAME            = 7
    Const P_CON_IDX_URIWK_POSKUBUN                = 8
    Const P_CON_IDX_URIWK_TICKETCD                = 9
    Const P_CON_IDX_URIWK_PRIORITY                = 10

    '売上区分連携(WORK)のIDX
    Const P_CON_IDX_URIRENKEIWK_SESSIONID         = 0
    Const P_CON_IDX_URIRENKEIWK_CREATEDATE        = 1
    Const P_CON_IDX_URIRENKEIWK_SERVERNAME        = 2
    Const P_CON_IDX_URIRENKEIWK_KIGYOCD           = 3
    Const P_CON_IDX_URIRENKEIWK_TENPOCD           = 4
    Const P_CON_IDX_URIRENKEIWK_URIAGEKUBUNCD     = 5
    Const P_CON_IDX_URIRENKEIWK_POSTYPE           = 6
    Const P_CON_IDX_URIRENKEIWK_GAIBUCD           = 7

    '売上実績取込設定情報のIDX【修正POINT：実績項目追加】
    Const P_CON_IDX_JISSEKI_POSTYPE               = 0
    Const P_CON_IDX_JISSEKI_KIGYOCD               = 1
    Const P_CON_IDX_JISSEKI_JIKANBETSU            = 2
    Const P_CON_IDX_JISSEKI_MENUBETSU             = 3
    Const P_CON_IDX_JISSEKI_JIKANMENUBETSU        = 4
    Const P_CON_IDX_JISSEKI_KYAKUSOBETSU          = 5
    Const P_CON_IDX_JISSEKI_JIKANKYAKUSOBETSU     = 6
    Const P_CON_IDX_JISSEKI_SHIHARAIMEISAI        = 7
    Const P_CON_IDX_JISSEKI_NEBIKIMEISAI          = 8
    Const P_CON_IDX_JISSEKI_TICKETURIAGE          = 9
    Const P_CON_IDX_JISSEKI_CREDITURIAGE          = 10
    Const P_CON_IDX_JISSEKI_INOUT                 = 11
    Const P_CON_IDX_JISSEKI_TORIKESHIMEISAI       = 12
    Const P_CON_IDX_JISSEKI_SOKUHOU               = 13
    Const P_CON_IDX_JISSEKI_MASTER_MENU           = 14
    Const P_CON_IDX_JISSEKI_MASTER_MENUBUMON      = 15
    Const P_CON_IDX_JISSEKI_MASTER_KYAKUSO        = 16
    Const P_CON_IDX_JISSEKI_MASTER_CREDIT         = 17
    Const P_CON_IDX_JISSEKI_MASTER_NEBIKI         = 18
    Const P_CON_IDX_JISSEKI_MASTER_URIAGE         = 19
    Const P_CON_IDX_JISSEKI_MASTER_URIAGETICKET   = 20
    Const P_CON_IDX_JISSEKI_MASTER_MENUGROUP      = 21

    '売上実績帳票相関のIDX【修正POINT：実績項目追加】
    Const P_CON_IDX_SOUKAN_ID                     = 0
    Const P_CON_IDX_SOUKAN_CHOHYONAME             = 1
    Const P_CON_IDX_SOUKAN_ORDERBY                = 2
    Const P_CON_IDX_SOUKAN_INITVALUE              = 3
    Const P_CON_IDX_SOUKAN_JIKANBETSU             = 4
    Const P_CON_IDX_SOUKAN_MENUBETSU              = 5
    Const P_CON_IDX_SOUKAN_JIKANBETSUMENU         = 6
    Const P_CON_IDX_SOUKAN_KYAKUSO                = 7
    Const P_CON_IDX_SOUKAN_JIKANBETSUKYAKUSO      = 8
    Const P_CON_IDX_SOUKAN_SHIHARAIMEISAI         = 9
    Const P_CON_IDX_SOUKAN_NEBIKIMEISAI           = 10
    Const P_CON_IDX_SOUKAN_TICKETURIAGE           = 11
    Const P_CON_IDX_SOUKAN_CREDITURIAGE           = 12
    Const P_CON_IDX_SOUKAN_INOUT                  = 13
    Const P_CON_IDX_SOUKAN_TORIKESHIMEISAI        = 14
    Const P_CON_IDX_SOUKAN_SOKUHOU                = 15

    '売上実績、マスタのデータ数とその名称【修正POINT：実績項目追加】
    Const P_CON_IDX_URIAGEJISSEKI_SU  = 12
    Const P_CON_IDX_MASTER_SU         = 8
    '固定値を配列として定義するため、名称を「ap…」として使用
    Dim aparrDataName(19)
    aparrDataName(0)    = "時間別売上"
    aparrDataName(1)    = "メニュー別売上"
    aparrDataName(2)    = "時間別メニュー売上"
    aparrDataName(3)    = "客層別売上"
    aparrDataName(4)    = "時間別客層売上"
    aparrDataName(5)    = "支払明細"
    aparrDataName(6)    = "値引明細"
    aparrDataName(7)    = "チケット売上"
    aparrDataName(8)    = "クレジット売上"
    aparrDataName(9)    = "テイクアウト売上"
    aparrDataName(10)   = "取消明細"
    aparrDataName(11)   = "売上速報"
    aparrDataName(12)   = "店舗メニューマスタ"
    aparrDataName(13)   = "店舗メニュー部門マスタ"
    aparrDataName(14)   = "客層マスタ"
    aparrDataName(15)   = "売上区分マスタ"
    aparrDataName(16)   = "値引区分マスタ"
    aparrDataName(17)   = "クレジット会社マスタ"
    aparrDataName(18)   = "売上チケットマスタ"
    aparrDataName(19)   = "メニューグループマスタ"

    '詳細設定のIDX
    Const P_CON_IDX_DETAIL_POSTYPE                        = 0
    Const P_CON_IDX_DETAIL_KIGYOCD                        = 1
    Const P_CON_IDX_DETAIL_JIKANBETSUZEINUKI              = 2
    Const P_CON_IDX_DETAIL_JIKANBETSUTANNEBIKI            = 3
    Const P_CON_IDX_DETAIL_JIKANBETSUKAINEBIKI            = 4
    Const P_CON_IDX_DETAIL_JIKANBETSUSEKIRYO              = 5
    Const P_CON_IDX_DETAIL_JIKANBETSUSERVICE              = 6
    Const P_CON_IDX_DETAIL_MENUBETSUZEINUKI               = 7
    Const P_CON_IDX_DETAIL_MENUBESTUTANNEBIKI             = 8
    Const P_CON_IDX_DETAIL_KYAKUSOBETSUZEINUKI            = 9
    Const P_CON_IDX_DETAIL_KYAKUSOBETSUTANNEBIKI          = 10
    Const P_CON_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI          = 11
    Const P_CON_IDX_DETAIL_KYAKUSOBETSUSEKIRYO            = 12
    Const P_CON_IDX_DETAIL_KYAKUSOBETSUSERVICE            = 13
    Const P_CON_IDX_DETAIL_TICKETZEINUKI                  = 14
    Const P_CON_IDX_DETAIL_KOBETSUTORIKOMI                = 15
    Const P_CON_IDX_DETAIL_KOBETSUPATH                    = 16
    Const P_CON_IDX_DETAIL_TENPOSFLAG                     = 17
    Const P_CON_IDX_DETAIL_NECACTKUBUN                    = 18
    Const P_CON_IDX_DETAIL_TAKEOUTMENUBASECD              = 19
    Const P_CON_IDX_DETAIL_TAKEOUTMENUSWAPCD              = 20
    Const P_CON_IDX_DETAIL_TAKEOUTMENUSWAPNAME            = 21
    Const P_CON_IDX_DETAIL_EIGYOBIGASSAN                  = 22
    Const P_CON_IDX_DETAIL_TENPOMENUFETCH                 = 23
    Const P_CON_IDX_DETAIL_KOBETSUMAILADDRESS             = 24
    Const P_CON_IDX_DETAIL_OVERWRITEFLAG                  = 25
    Const P_CON_IDX_DETAIL_MENUDIFF                       = 26
    Const P_CON_IDX_DETAIL_NEC401NEBIKI                   = 27
    Const P_CON_IDX_DETAIL_SERVERPRIORITY                 = 28
    Const P_CON_IDX_DETAIL_SERVERPRIORITY_TAIKEI          = 29
    Const P_CON_IDX_DETAIL_SERVERPRIORITY_MEISHO          = 30
    Const P_CON_IDX_DETAIL_SERVERPRIORITY_GENKA           = 31
    Const P_CON_IDX_DETAIL_EIGYOKAISHITIME                = 32
    Const P_CON_IDX_DETAIL_EIGYOKAISHIKUBUN               = 33
    Const P_CON_IDX_DETAIL_SHOHIZEIHASUSHORI              = 34
    Const P_CON_IDX_DETAIL_TECFREE1SHUKEIKUBUN            = 35
    Const P_CON_IDX_DETAIL_TECFREE2SHUKEIKUBUN            = 36
    Const P_CON_IDX_DETAIL_TECFREE3SHUKEIKUBUN            = 37
    Const P_CON_IDX_DETAIL_TECMENUFREESHUKEIKUBUN         = 38
    Const P_CON_IDX_DETAIL_TEC_URIAGE_TAX_CALC            = 39  'TEC売上税抜計算
    Const P_CON_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN = 40  'TEC売上税抜計算端数処理区分
    Const P_CON_IDX_DETAIL_POSCUBE_REDUCED_TAX_RATE_FLAG  = 41  'poscube軽減税率対応ﾌﾗｸﾞ
    Const P_CON_IDX_DETAIL_URIAGE_BASE_DATETIME           = 42  '売上日判断基準日時
    Const P_CON_IDX_DETAIL_TANPIN_DISCOUNT_FLAG           = 43  '日報単品値割引ﾌﾗｸﾞ

    '詳細設定のIDX(配列用)【修正POINT：詳細項目追加】
    '※上記の詳細設定のIDXは「P_CON_IDX_DETAIL_POSTYPE」と「P_CON_IDX_DETAIL_KIGYOCD」の分が配列のインデックスとずれているため
    Const P_CON_ARR_IDX_DETAIL_JIKANBETSUZEINUKI              = 0
    Const P_CON_ARR_IDX_DETAIL_JIKANBETSUTANNEBIKI            = 1
    Const P_CON_ARR_IDX_DETAIL_JIKANBETSUKAINEBIKI            = 2
    Const P_CON_ARR_IDX_DETAIL_JIKANBETSUSEKIRYO              = 3
    Const P_CON_ARR_IDX_DETAIL_JIKANBETSUSERVICE              = 4
    Const P_CON_ARR_IDX_DETAIL_MENUBETSUZEINUKI               = 5
    Const P_CON_ARR_IDX_DETAIL_MENUBESTUTANNEBIKI             = 6
    Const P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI            = 7
    Const P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUTANNEBIKI          = 8
    Const P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI          = 9
    Const P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSEKIRYO            = 10
    Const P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSERVICE            = 11
    Const P_CON_ARR_IDX_DETAIL_TICKETZEINUKI                  = 12
    Const P_CON_ARR_IDX_DETAIL_KOBETSUTORIKOMI                = 13
    Const P_CON_ARR_IDX_DETAIL_KOBETSUPATH                    = 14
    Const P_CON_ARR_IDX_DETAIL_TENPOSFLAG                     = 15
    Const P_CON_ARR_IDX_DETAIL_NECACTKUBUN                    = 16
    Const P_CON_ARR_IDX_DETAIL_TAKEOUTMENUBASECD              = 17
    Const P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPCD              = 18
    Const P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPNAME            = 19
    Const P_CON_ARR_IDX_DETAIL_EIGYOBIGASSAN                  = 20
    Const P_CON_ARR_IDX_DETAIL_TENPOMENUFETCH                 = 21
    Const P_CON_ARR_IDX_DETAIL_KOBETSUMAILADDRESS             = 22
    Const P_CON_ARR_IDX_DETAIL_OVERWRITEFLAG                  = 23
    Const P_CON_ARR_IDX_DETAIL_MENUDIFF                       = 24
    Const P_CON_ARR_IDX_DETAIL_NEC401NEBIKI                   = 25
    Const P_CON_ARR_IDX_DETAIL_MENUCD_SHUTOKUMOTO_KUBUN       = 26
    Const P_CON_ARR_IDX_DETAIL_SERVERPRIORITY                 = 27
    Const P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_TAIKEI          = 28
    Const P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_MEISHO          = 29
    Const P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_GENKA           = 30
    Const P_CON_ARR_IDX_DETAIL_EIGYOKAISHITIME                = 31
    Const P_CON_ARR_IDX_DETAIL_EIGYOKAISHIKUBUN               = 32
    Const P_CON_ARR_IDX_DETAIL_SHOHIZEIHASUSHORI              = 33
    Const P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN            = 34
    Const P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN            = 35
    Const P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN            = 36
    Const P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN         = 37
    Const P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC            = 38  'TEC売上税抜計算
    Const P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN = 39  'TEC売上税抜計算端数処理区分
    Const P_CON_ARR_IDX_DETAIL_POSCUBE_REDUCED_TAX_RATE_FLAG  = 40  'poscube軽減税率対応ﾌﾗｸﾞ
    Const P_CON_ARR_IDX_DETAIL_URIAGE_BASE_DATETIME           = 41  '売上日判断基準日時
    Const P_CON_ARR_IDX_DETAIL_TANPIN_DISCOUNT_FLAG           = 42  '日報単品値割引ﾌﾗｸﾞ

    '各詳細フラグのデータ数とその名称
    Const P_CON_DETAIL_TYPE_RADIO  = 0
    Const P_CON_DETAIL_TYPE_TEXT   = 1
    Const P_CON_DETAIL_TYPE_TEXTZENKAKU = 2
    Const P_CON_DETAIL_TYPE_SELECT = 3


    Const P_CON_IDX_DETAIL_SU  = 43
    '固定値を配列として定義するため、名称を「ap…」として使用【修正POINT：詳細項目追加】
    Dim aparrDetailName(42)
    aparrDetailName(P_CON_ARR_IDX_DETAIL_JIKANBETSUZEINUKI             ) = "【時間別】時間別税抜ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_JIKANBETSUTANNEBIKI           ) = "【時間別】時間別単品値引ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_JIKANBETSUKAINEBIKI           ) = "【時間別】時間別値引ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_JIKANBETSUSEKIRYO             ) = "【時間別】時間別席料ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_JIKANBETSUSERVICE             ) = "【時間別】時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_MENUBETSUZEINUKI              ) = "【メニュー別】ﾒﾆｭｰ別税ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_MENUBESTUTANNEBIKI            ) = "【メニュー別】ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI           ) = "【客層別】客層別税ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUTANNEBIKI         ) = "【客層別】客層別単品値引ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI         ) = "【客層別】客層別値引ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSEKIRYO           ) = "【客層別】客層別席料ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSERVICE           ) = "【客層別】客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TICKETZEINUKI                 ) = "ﾁｹｯﾄ税抜ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_KOBETSUTORIKOMI               ) = "個別取込ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_KOBETSUPATH                   ) = "個別企業受信ﾊﾟｽ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TENPOSFLAG                    ) = "ﾃﾝﾎﾟｽﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_NECACTKUBUN                   ) = "NECACT部門使用区分"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUBASECD             ) = "ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPCD             ) = "ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPNAME           ) = "ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_EIGYOBIGASSAN                 ) = "営業日合算ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TENPOMENUFETCH                ) = "店舗ﾒﾆｭｰ取込方法"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_KOBETSUMAILADDRESS            ) = "個別結果送信ﾒｰﾙｱﾄﾞﾚｽ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_OVERWRITEFLAG                 ) = "上書ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_MENUDIFF                      ) = "ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_NEC401NEBIKI                  ) = "NEC合計値引401取込ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_MENUCD_SHUTOKUMOTO_KUBUN      ) = "ﾒﾆｭｰCD取得元"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY                ) = "ｻｰﾊﾞ優先ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_TAIKEI         ) = "　ﾒﾆｭｰ体系"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_MEISHO         ) = "　ﾒﾆｭｰ名称"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_GENKA          ) = "　原価"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_EIGYOKAISHITIME               ) = "営業開始時刻"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_EIGYOKAISHIKUBUN              ) = "営業時刻区分"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_SHOHIZEIHASUSHORI             ) = "消費税端数処理区分"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN           ) = "【客層別】TECﾌﾘｰ1集信区分"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN           ) = "【客層別】TECﾌﾘｰ2集信区分"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN           ) = "【客層別】TECﾌﾘｰ3集信区分"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN        ) = "【ﾒﾆｭｰ別】TECﾌﾘｰ1～3集信区分"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC           ) = "【ﾒﾆｭｰ別】内税商品の税抜計算"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN) = "【ﾒﾆｭｰ別】内税商品の税抜計算端数処理区分"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_POSCUBE_REDUCED_TAX_RATE_FLAG ) = "poscube軽減税率対応ﾌﾗｸﾞ"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_URIAGE_BASE_DATETIME          ) = "売上日判断基準日時"
    aparrDetailName(P_CON_ARR_IDX_DETAIL_TANPIN_DISCOUNT_FLAG          ) = "【日報】単品値割引ﾌﾗｸﾞ"

	'【修正POINT：詳細項目追加】
    Dim aparrDetailMemo(42)
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_JIKANBETSUZEINUKI             ) = ""    '"【時間別】時間別税抜ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_JIKANBETSUTANNEBIKI           ) = ""    '"【時間別】時間別単品値引ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_JIKANBETSUKAINEBIKI           ) = ""    '"【時間別】時間別値引ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_JIKANBETSUSEKIRYO             ) = ""    '"【時間別】時間別席料ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_JIKANBETSUSERVICE             ) = ""    '"【時間別】時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_MENUBETSUZEINUKI              ) = ""    '"【メニュー別】ﾒﾆｭｰ別税ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_MENUBESTUTANNEBIKI            ) = ""    '"【メニュー別】ﾒﾆｭｰ別単品値引ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI           ) = ""    '"【客層別】客層別税ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUTANNEBIKI         ) = ""    '"【客層別】客層別単品値引ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI         ) = ""    '"【客層別】客層別値引ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSEKIRYO           ) = ""    '"【客層別】客層別席料ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSERVICE           ) = ""    '"【客層別】客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TICKETZEINUKI                 ) = ""    '"ﾁｹｯﾄ税抜ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_KOBETSUTORIKOMI               ) = ""    '"個別取込ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_KOBETSUPATH                   ) = ""    '"個別企業受信ﾊﾟｽの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TENPOSFLAG                    ) = ""    '"ﾃﾝﾎﾟｽﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_NECACTKUBUN                   ) = ""    '"NECACT部門使用区分の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUBASECD             ) = ""    '"ﾃｲｸｱｳﾄ用ﾒﾆｭｰCDの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPCD             ) = ""    '"ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CDの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPNAME           ) = ""    '"ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_EIGYOBIGASSAN                 ) = ""    '"営業日合算ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TENPOMENUFETCH                ) = ""    '"店舗ﾒﾆｭｰ取込方法の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_KOBETSUMAILADDRESS            ) = ""    '"個別結果送信ﾒｰﾙｱﾄﾞﾚｽの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_OVERWRITEFLAG                 ) = ""    '"上書ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_MENUDIFF                      ) = ""    '"ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_NEC401NEBIKI                  ) = ""    '"NEC合計値引401取込ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_MENUCD_SHUTOKUMOTO_KUBUN      ) = "商品価格識別番号=PLUメモリ番号のことを指します"    '"ﾒﾆｭｰCD取得元区分の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY                ) = "レジの情報から取得：旧ローカル優先" & vbCrLf & "ASPIT上のマスタから取得：旧サーバ優先" '"ｻｰﾊﾞ優先ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_TAIKEI         ) = "ﾒﾆｭｰ部門、ﾒﾆｭｰｸﾞﾙｰﾌﾟの体系をどちらから取得するかを選択します(名称含む)"    '"ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_MEISHO         ) = "ﾒﾆｭｰ名称をどちらから取得するかを選択します"                                '"ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_GENKA          ) = "原価をどちらから取得するかを選択します"                                    '"ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_EIGYOKAISHITIME               ) = ""    '"営業開始時刻の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_EIGYOKAISHIKUBUN              ) = ""    '"営業時刻区分の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_SHOHIZEIHASUSHORI             ) = ""    '"消費税端数処理区分の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN           ) = ""    '"TECﾌﾘｰ1集信区分の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN           ) = ""    '"TECﾌﾘｰ2集信区分の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN           ) = ""    '"TECﾌﾘｰ3集信区分の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN        ) = "「ﾒﾆｭｰデータ対象」を選択すると売上データダウンロードの" & vbCrLf & "「商品別フリー集計データ（TEC）」の対象データが作成されます"   '"TECﾒﾆｭｰ別ﾌﾘｰ集計区分の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC           ) = "「税抜で計算」を選択した場合、各メニューごとの売上額を税抜き金額で計算します" & vbCrLf & "ASPIT上のマスタが存在する場合のみ、「税抜で計算」が有効となります"   '"TEC売上税抜計算端数処理区分の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN) = "売上を税抜計算する場合の、端数処理方法を選択します" & vbCrLf & "指定の方法で小数点第一位を端数処理し、結果を整数で表示します"   '"TEC売上税抜計算の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_POSCUBE_REDUCED_TAX_RATE_FLAG ) = "poscubeから送られてくるデータ内容が軽減税率に対応しているか否かを選択します"   '"poscube軽減税率対応ﾌﾗｸﾞの説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_URIAGE_BASE_DATETIME          ) = ""   '"売上日判断基準日時の説明"
    aparrDetailMemo(P_CON_ARR_IDX_DETAIL_TANPIN_DISCOUNT_FLAG          ) = ""   '"【日報】単品値割引ﾌﾗｸﾞの説明"

    '詳細の各設定（0：ラジオボタン、1：テキストボックス、2：テキストボックス全角可、3：時分セレクトボックス）
    '固定値を配列として定義するため、名称を「ap…」として使用【修正POINT：詳細項目追加】
    Dim aparrDetailStyle(42)
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_JIKANBETSUZEINUKI             ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_JIKANBETSUTANNEBIKI           ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_JIKANBETSUKAINEBIKI           ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_JIKANBETSUSEKIRYO             ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_JIKANBETSUSERVICE             ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_MENUBETSUZEINUKI              ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_MENUBESTUTANNEBIKI            ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI           ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUTANNEBIKI         ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI         ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSEKIRYO           ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSERVICE           ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TICKETZEINUKI                 ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_KOBETSUTORIKOMI               ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_KOBETSUPATH                   ) = 1    '個別企業受信ﾊﾟｽ
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TENPOSFLAG                    ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_NECACTKUBUN                   ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUBASECD             ) = 1    'ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPCD             ) = 1    'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPNAME           ) = 2    'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_EIGYOBIGASSAN                 ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TENPOMENUFETCH                ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_KOBETSUMAILADDRESS            ) = 1    '個別結果送信ﾒｰﾙｱﾄﾞﾚｽ
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_OVERWRITEFLAG                 ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_MENUDIFF                      ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_NEC401NEBIKI                  ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_MENUCD_SHUTOKUMOTO_KUBUN      ) = 0    'ﾒﾆｭｰCD取得元区分
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY                ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_TAIKEI         ) = 0    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_MEISHO         ) = 0    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_GENKA          ) = 0    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_EIGYOKAISHITIME               ) = 3    '営業開始時刻
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_EIGYOKAISHIKUBUN              ) = 0
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_SHOHIZEIHASUSHORI             ) = 0    '消費税端数処理区分
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN           ) = 0    'TECﾌﾘｰ1集計区分
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN           ) = 0    'TECﾌﾘｰ2集計区分
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN           ) = 0    'TECﾌﾘｰ3集計区分
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN        ) = 0    'TECﾒﾆｭｰ別ﾌﾘｰ集計区分
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC           ) = 0    'TEC売上税抜計算
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN) = 0    'TEC売上税抜計算端数処理区分
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_POSCUBE_REDUCED_TAX_RATE_FLAG ) = 0    'poscube軽減税率対応ﾌﾗｸﾞ
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_URIAGE_BASE_DATETIME          ) = 0    '売上日判断基準日時
    aparrDetailStyle(P_CON_ARR_IDX_DETAIL_TANPIN_DISCOUNT_FLAG          ) = 0    '日報単品値割引ﾌﾗｸﾞ

    '詳細の各設定サイズ（ラジオボタンはボタンの個数、他は「テキストボックスのサイズ」）
    '固定値を配列として定義するため、名称を「ap…」として使用【修正POINT：詳細項目追加】
    Dim aparrDetailSize(42)
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_JIKANBETSUZEINUKI             ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_JIKANBETSUTANNEBIKI           ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_JIKANBETSUKAINEBIKI           ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_JIKANBETSUSEKIRYO             ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_JIKANBETSUSERVICE             ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_MENUBETSUZEINUKI              ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_MENUBESTUTANNEBIKI            ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI           ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUTANNEBIKI         ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI         ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSEKIRYO           ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSERVICE           ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TICKETZEINUKI                 ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_KOBETSUTORIKOMI               ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_KOBETSUPATH                   ) = 50   '個別企業受信ﾊﾟｽ
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TENPOSFLAG                    ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_NECACTKUBUN                   ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUBASECD             ) = 100  'ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPCD             ) = 20   'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPNAME           ) = 50   'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_EIGYOBIGASSAN                 ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TENPOMENUFETCH                ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_KOBETSUMAILADDRESS            ) = 50   '個別結果送信ﾒｰﾙｱﾄﾞﾚｽ
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_OVERWRITEFLAG                 ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_MENUDIFF                      ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_NEC401NEBIKI                  ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_MENUCD_SHUTOKUMOTO_KUBUN      ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY                ) = 3
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_TAIKEI         ) = 2    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_MEISHO         ) = 2    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_GENKA          ) = 2    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_EIGYOKAISHITIME               ) = 5    '営業開始時刻
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_EIGYOKAISHIKUBUN              ) = 2
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_SHOHIZEIHASUSHORI             ) = 3    '消費税端数処理区分
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN           ) = 2    'TECﾌﾘｰ1集計区分
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN           ) = 2    'TECﾌﾘｰ2集計区分
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN           ) = 2    'TECﾌﾘｰ3集計区分
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN        ) = 2    'TECﾒﾆｭｰ別ﾌﾘｰ集計区分
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC           ) = 2    'TEC売上税抜計算
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN) = 3    'TEC売上税抜計算端数処理区分
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_POSCUBE_REDUCED_TAX_RATE_FLAG ) = 2    'poscube軽減税率対応ﾌﾗｸﾞ
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_URIAGE_BASE_DATETIME          ) = 2    '売上日判断基準日時
    aparrDetailSize(P_CON_ARR_IDX_DETAIL_TANPIN_DISCOUNT_FLAG          ) = 2    '日報単品値割引ﾌﾗｸﾞ

    '詳細設定のラジオボタン用表示名
    '固定値を配列として定義するため、名称を「ap…」として使用【修正POINT：詳細項目追加】
    Dim aparrDetailContents(42)
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_JIKANBETSUZEINUKI             ) = Array("税込", "税抜")                          '【時間別】時間別税抜ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_JIKANBETSUTANNEBIKI           ) = Array("値引後", "値引前")                      '【時間別】時間別単品値引ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_JIKANBETSUKAINEBIKI           ) = Array("値引後", "値引前")                      '【時間別】時間別値引ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_JIKANBETSUSEKIRYO             ) = Array("席料減額後", "席料減額前")              '【時間別】時間別席料ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_JIKANBETSUSERVICE             ) = Array("ｻｰﾋﾞｽ料減額後", "ｻｰﾋﾞｽ料減額前")        '【時間別】時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_MENUBETSUZEINUKI              ) = Array("税込", "税抜")                          '【メニュー別】ﾒﾆｭｰ別税ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_MENUBESTUTANNEBIKI            ) = Array("値引後", "値引前")                      '【メニュー別】ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI           ) = Array("税込", "税抜")                          '【客層別】客層別税ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUTANNEBIKI         ) = Array("値引後", "値引前")                      '【客層別】客層別単品値引ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI         ) = Array("値引後", "値引前")                      '【客層別】客層別値引ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSEKIRYO           ) = Array("席料減額後", "席料減額前")              '【客層別】客層別席料ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSERVICE           ) = Array("ｻｰﾋﾞｽ料減額後", "ｻｰﾋﾞｽ料減額前")        '【客層別】客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TICKETZEINUKI                 ) = Array("税込", "税抜")                          'ﾁｹｯﾄ税抜ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_KOBETSUTORIKOMI               ) = Array("なし", "あり")                          '個別取込ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_KOBETSUPATH                   ) = Array("", "")                                  '個別企業受信ﾊﾟｽ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TENPOSFLAG                    ) = Array("ﾃﾝﾎﾟｽﾕｰｻﾞｰでない", "ﾃﾝﾎﾟｽﾕｰｻﾞｰ")        'ﾃﾝﾎﾟｽﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_NECACTKUBUN                   ) = Array("NECACT中分類", "NECACT小分類")          'NECACT部門使用区分
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUBASECD             ) = Array("", "")                                  'ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPCD             ) = Array("", "")                                  'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPNAME           ) = Array("", "")                                  'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_EIGYOBIGASSAN                 ) = Array("合算しない", "合算する")                '営業日合算ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TENPOMENUFETCH                ) = Array("全店ﾒﾆｭｰ使用無し", "全店ﾒﾆｭｰ使用")      '店舗ﾒﾆｭｰ取込方法
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_KOBETSUMAILADDRESS            ) = Array("", "")                                  '個別結果送信ﾒｰﾙｱﾄﾞﾚｽ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_OVERWRITEFLAG                 ) = Array("上書なし", "上書あり")                  '上書ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_MENUDIFF                      ) = Array("全置換", "差分取込")                    'ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_NEC401NEBIKI                  ) = Array("ﾚｼﾞﾚﾎﾟｰﾄなし", "ﾚｼﾞﾚﾎﾟｰﾄあり")          'NEC合計値引401取込ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_MENUCD_SHUTOKUMOTO_KUBUN      ) = Array("商品価格識別番号から取得", "スキャニングコードから取得")    'ﾒﾆｭｰCD取得元区分
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY                ) = Array("レジの情報から取得", "ASPIT上のマスタから取得", "ASPIT上のマスタから取得") 'ｻｰﾊﾞ優先ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_TAIKEI         ) = Array("レジの情報から取得", "ASPIT上のマスタから取得") 'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_MEISHO         ) = Array("レジの情報から取得", "ASPIT上のマスタから取得") 'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_GENKA          ) = Array("レジの情報から取得", "ASPIT上のマスタから取得") 'ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_EIGYOKAISHITIME               ) = Array("", "")                                  '営業開始時刻
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_EIGYOKAISHIKUBUN              ) = Array("当日＝売上日", "前日＝売上日")          '営業時刻区分
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_SHOHIZEIHASUSHORI             ) = Array("四捨五入", "切上げ", "切捨て")          '消費税端数処理区分
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN           ) = Array("客層データ対象外", "客層データ対象")    'TECﾌﾘｰ1集計区分
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN           ) = Array("客層データ対象外", "客層データ対象")    'TECﾌﾘｰ2集計区分
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN           ) = Array("客層データ対象外", "客層データ対象")    'TECﾌﾘｰ3集計区分
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN        ) = Array("ﾒﾆｭｰデータ対象外", "ﾒﾆｭｰデータ対象")    'TECﾒﾆｭｰ別ﾌﾘｰ集計区分
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC           ) = Array("レジの情報のまま取込", "税抜で計算")    'TEC売上税抜計算
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN) = Array("切り捨て", "四捨五入", "切り上げ")      'TEC売上税抜計算端数処理区分
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_POSCUBE_REDUCED_TAX_RATE_FLAG ) = Array("軽減税率未対応", "軽減税率対応")        'poscube軽減税率対応ﾌﾗｸﾞ
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_URIAGE_BASE_DATETIME          ) = Array("注文日時", "会計日時")                  '売上日判断基準日時
    aparrDetailContents(P_CON_ARR_IDX_DETAIL_TANPIN_DISCOUNT_FLAG          ) = Array("値引後", "値引前")                     '【日報】単品値割引ﾌﾗｸﾞ

    '売上区分(MASTER)のIDX
    Const P_CON_IDX_URIAGEKUBUN_KIGYOCD          = 0
    Const P_CON_IDX_URIAGEKUBUN_TENPOCD          = 1
    Const P_CON_IDX_URIAGEKUBUN_URIAGEKUBUNCD    = 2
    Const P_CON_IDX_URIAGEKUBUN_URIAGEKUBUN      = 3
    Const P_CON_IDX_URIAGEKUBUN_SHIHARAINAME     = 4
    Const P_CON_IDX_URIAGEKUBUN_POSKUBUN         = 5
    Const P_CON_IDX_URIAGEKUBUN_TICKETCD         = 6
    Const P_CON_IDX_URIAGEKUBUN_PRIORITY         = 7
    '売上区分と売上区分２の境（売上区分の上限）
    Const P_CON_URIAGEKUBUNCD_MAX          = 20

    '売上区分連携(MASTER)のIDX
    Const P_CON_IDX_URIAGERENKEI_KIGYOCD          = 0
    Const P_CON_IDX_URIAGERENKEI_TENPOCD          = 1
    Const P_CON_IDX_URIAGERENKEI_URIAGEKUBUNCD    = 2
    Const P_CON_IDX_URIAGERENKEI_POSTYPE          = 3
    Const P_CON_IDX_URIAGERENKEI_GAIBUCD          = 4

    '表示用売上区分＆売上区分連携一括取得時IDX
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_SESSIONID     = 0
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_CREATEDATE    = 1
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_SERVERNAME    = 2
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_KIGYOCD       = 3
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_TENPOCD       = 4
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_URIAGEKUBUNCD = 5
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_URIAGEKUBUN   = 6
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_SHIHARAINAME  = 7
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_POSKUBUN      = 8
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_TICKETCD      = 9
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_PRIORITY      = 10
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_GAIBUCD       = 11
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_GETFROM       = 12   'どのテーブルから取得するかの追加項目
    Const P_CON_IDX_URIWK_KUBUN_RENKEI_EDITABLE      = 13   '編集可不可（1で編集可）

    '値引区分(MASTER)のIDX
    Const P_CON_IDX_NEBIKIKUBUN_KIGYOCD          = 0
    Const P_CON_IDX_NEBIKIKUBUN_TENPOCD          = 1
    Const P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUNCD    = 2
    Const P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUN      = 3
    Const P_CON_IDX_NEBIKIKUBUN_NAME             = 4
    Const P_CON_IDX_NEBIKIKUBUN_POSKUBUN         = 5
    Const P_CON_IDX_NEBIKIKUBUN_TICKETCD         = 6
    Const P_CON_IDX_NEBIKIKUBUN_PRIORITY         = 7
    '値引区分と値引区分２の境（値引区分の上限）
    Const P_CON_NEBIKIKUBUNCD_MAX          = 20

    '値引区分連携(MASTER)のIDX
    Const P_CON_IDX_NEBIKIRENKEI_KIGYOCD          = 0
    Const P_CON_IDX_NEBIKIRENKEI_TENPOCD          = 1
    Const P_CON_IDX_NEBIKIRENKEI_NEBIKIKUBUNCD    = 2
    Const P_CON_IDX_NEBIKIRENKEI_GAIBUCD          = 3

    '表示用値引区分＆値引区分連携一括取得時IDX
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_SESSIONID     = 0
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_CREATEDATE    = 1
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_SERVERNAME    = 2
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_KIGYOCD       = 3
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_TENPOCD       = 4
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_NEBIKIKUBUNCD = 5
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_NEBIKIKUBUN   = 6
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_NAME          = 7
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_POSKUBUN      = 8
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_TICKETCD      = 9
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_PRIORITY      = 10
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_GAIBUCD       = 11
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_GETFROM       = 12   'どのテーブルから取得するかの追加項目
    Const P_CON_IDX_HIKIWK_KUBUN_RENKEI_EDITABLE      = 13   '編集可不可（1で編集可）

    'GETFROMの種類 （1：MNT_売上ﾃﾞｰﾀ取込売上値引固定名称、2：WM_売上区分）
    Const P_CON_GETFROM_FIX  = 1    
    Const P_CON_GETFROM_WORK = 2

    'EDTIABLEの種類 （1：編集可、0：編集不可）
    Const P_CON_EDITABLE_OK  = 1    
    Const P_CON_EDITABLE_NOT = 0

    '売上チケットのIDX
    Const P_CON_IDX_TICKET_KIGYOCD     = 0
    Const P_CON_IDX_TICKET_TICKETCD    = 1
    Const P_CON_IDX_TICKET_TICKETKUBUN = 2
    Const P_CON_IDX_TICKET_NAME        = 3

    '売上区分CD、値引区分CD全体での下限上限（POS種別によらない最小値最大値）
    Const P_CON_URIAGEKUBUN_CD_MIN = 0
    Const P_CON_URIAGEKUBUN_CD_MAX = 99
    Const P_CON_NEBIKIKUBUN_CD_MIN = 1
    Const P_CON_NEBIKIKUBUN_CD_MAX = 91

    '売上区分、値引区分それぞれの区分値（区分CDではない）の下限上限
    Const P_CON_URIAGE_KUBUN_MIN = 0
    Const P_CON_URIAGE_KUBUN_MAX = 6
    Const P_CON_NEBIKI_KUBUN_MIN = 1
    Const P_CON_NEBIKI_KUBUN_MAX = 3

    '売上区分の区分名
    '固定値を配列として定義するため、名称を「ap…」として使用
    Dim aparrUriageKubunName(6)
    aparrUriageKubunName(0)  = "現金"
    aparrUriageKubunName(1)  = "クレジット"
    aparrUriageKubunName(2)  = "金券"
    aparrUriageKubunName(3)  = "クーポン釣有"
    aparrUriageKubunName(4)  = "クーポン釣無"
    aparrUriageKubunName(5)  = "掛売"
    aparrUriageKubunName(6)  = "その他"

    '値引区分の区分名
    '固定値を配列として定義するため、名称を「ap…」として使用
    Dim aparrNebikiKubunName(3)
    aparrNebikiKubunName(1)  = "割引"
    aparrNebikiKubunName(2)  = "値引"
    aparrNebikiKubunName(3)  = "販促券"

    '税種類(MASTER)のIDX
    Const P_CON_IDX_TAX_TYPE_KIGYO_CD                = 0     '企業CD
    Const P_CON_IDX_TAX_TYPE_TENPO_CD                = 1     '店舗CD
    Const P_CON_IDX_TAX_TYPE_POS_TYPE                = 2     'POS種別
    Const P_CON_IDX_TAX_TYPE_TAX_TYPE_CD             = 3     '税種類CD
    Const P_CON_IDX_TAX_TYPE_TAX_TYPE_NAME           = 4     '税種類名称
    Const P_CON_IDX_TAX_TYPE_TAX_KUBUN               = 5     '消費税区分
    Const P_CON_IDX_TAX_TYPE_TAX_RATE_KUBUN          = 6     '消費税率区分
    Const P_CON_IDX_TAX_TYPE_TAX_KUBUN_NEW           = 7     '新消費税区分
    Const P_CON_IDX_TAX_TYPE_TAX_RATE_KUBUN_NEW      = 8     '新消費税率区分
    Const P_CON_IDX_TAX_TYPE_SET_FLAG                = 9     '税種類設定ﾌﾗｸﾞ
    Const P_CON_IDX_TAX_TYPE_NEW_TAX_TYPE_START_DATE = 10    '新税種類開始日

    '税種類(WORK)のIDX
    Const P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_CD             = 0     '税種類CD
    Const P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME           = 1     '税種類名称
    Const P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN               = 2     '消費税区分
    Const P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN          = 3     '消費税率区分
    Const P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW           = 4     '新消費税区分
    Const P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW      = 5     '新消費税率区分
    Const P_CON_IDX_WK_TAX_TYPE_SET_FLAG                = 6     '税種類設定ﾌﾗｸﾞ
    Const P_CON_IDX_WK_TAX_TYPE_NEW_TAX_TYPE_START_DATE = 7     '新税種類開始日

    '税種類固有情報
    Const P_CON_TAX_TYPE_NOT_SET = 0     'メーカーの推奨設定を使用する
    Const P_CON_TAX_TYPE_SET     = 1     '税種類を設定する

    Const P_CON_TAX_KUBUN_SOTOZEI = 0     '外税
    Const P_CON_TAX_KUBUN_UCHIZEI = 1     '内税
    Const P_CON_TAX_KUBUN_HIKAZEI = 2     '非課税

    Const P_CON_TAX_RATE_KUBUN_REDUCED  = 0     '軽減税率
    Const P_CON_TAX_RATE_KUBUN_STANDARD = 1     '標準税率

    Const P_CON_TAX_TYPE_MAX_TEC = 5     '東芝TEC、JSPの税種類設定の最大値
    Const P_CON_TAX_TYPE_MAX_CXD = 4     'CXDネクスト、カシオBT-4000の税種類設定の最大値

    '【検索画面固有情報】
    Const P_CON_YOUTO_ALL           = 0     '全検索
    Const P_CON_YOUTO_KIGYO         = 1     '企業のみ（１企業POS種別に対して１件）

    Const P_CON_SERCH_CONFIG        = 0     '設定値で検索
    Const P_CON_SERCH_RECEIVE       = 1     '最終集信情報で検索

    Const P_CON_SHUSHIN_BEFORE      = 0     '指定日以前を検索
    Const P_CON_SHUSHIN_AFTER       = 1     '指定日以後を検索

    Const P_CON_FREE_SHUSHINEND     = 0     '集信終了店を含まない
    Const P_CON_INCLUDE_SHUSHINEND  = 1     '集信終了店を含む

    Const P_CON_ORDER_KIGYO_TENPO           = 0 'ソート順（ASC）企業、店舗
    Const P_CON_ORDER_POS_KIGYO_TENPO       = 1 'ソート順（ASC）POS種別、企業、店舗
    Const P_CON_ORDER_RCVPOS_KIGYO_TENPO    = 2 'ソート順（ASC）最終集信POS種別、企業、店舗

    '検索WORKテーブルのIDX【修正POINT：実績項目追加】【修正POINT：詳細項目追加】
    Const P_CON_IDX_WORKKENSAKU_SESSIONID                            = 0   'SESSIONID
    Const P_CON_IDX_WORKKENSAKU_CREATEDATE                           = 1   '作成日時
    Const P_CON_IDX_WORKKENSAKU_SERVERNAME                           = 2   'サーバー名
    Const P_CON_IDX_WORKKENSAKU_KIGYOCD                              = 3   '企業CD
    Const P_CON_IDX_WORKKENSAKU_TENPOCD                              = 4   '店舗CD
    Const P_CON_IDX_WORKKENSAKU_KIGYONAME                            = 5   '企業名称
    Const P_CON_IDX_WORKKENSAKU_TENPONAME                            = 6   '店舗名称
    Const P_CON_IDX_WORKKENSAKU_STATUS                               = 7   'ｽﾃｰﾀｽ
    Const P_CON_IDX_WORKKENSAKU_MAKERCD                              = 8   'ﾒｰｶｰCD
    Const P_CON_IDX_WORKKENSAKU_MAKERNAME                            = 9   'ﾒｰｶｰ名称
    Const P_CON_IDX_WORKKENSAKU_POSTYPE                              = 10  'POS種別
    Const P_CON_IDX_WORKKENSAKU_FORMATNAME                           = 11  'ﾌｫｰﾏｯﾄ名称
    Const P_CON_IDX_WORKKENSAKU_POSNAME                              = 12  'POS機種名
    Const P_CON_IDX_WORKKENSAKU_KEIROCD                              = 13  '経路CD
    Const P_CON_IDX_WORKKENSAKU_KEIRONAME                            = 14  '経路名称
    Const P_CON_IDX_WORKKENSAKU_SOTSU_UMU                            = 15  '疎通要否
    Const P_CON_IDX_WORKKENSAKU_JIKAN_RCV                            = 16  '売上実績_時間別
    Const P_CON_IDX_WORKKENSAKU_TIME_TAX                             = 17  '時間別_税抜ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_TIME_DISCOUNTSEPARATE                = 18  '時間別_単品値引ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_TIME_DISCOUNTPAY                     = 19  '時間別_値引ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_TIME_SEATCHARGE                      = 20  '時間別_席料ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_TIME_SERVICE                         = 21  '時間別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_MENU_RCV                             = 22  '売上実績_ﾒﾆｭｰ別
    Const P_CON_IDX_WORKKENSAKU_MENU_TAX                             = 23  'ﾒﾆｭｰ別_税ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_MENU_DISCOUNTSEPARATE                = 24  'ﾒﾆｭｰ別_単品値引ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_MENU_TEC_URIAGE_TAX_CALC             = 25  'ﾒﾆｭｰ別_TEC売上税抜計算
    Const P_CON_IDX_WORKKENSAKU_MENU_TEC_URIAGE_TAX_CALC_HASU_KUBUN  = 26  'ﾒﾆｭｰ別_TEC売上税抜計算端数処理区分
    Const P_CON_IDX_WORKKENSAKU_JIKANMENUJISSEKI_RCV                 = 27  '売上実績_時間別ﾒﾆｭｰ
    Const P_CON_IDX_WORKKENSAKU_KYAKUSOJISSEKI_RCV                   = 28  '売上実績_客層別
    Const P_CON_IDX_WORKKENSAKU_KYAKU_TAX                            = 29  '客層別_税ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_KYAKU_DISCOUNTSEPARATE               = 30  '客層別_単品値引ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_KYAKU_DISCOUNTPAY                    = 31  '客層別_値引ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_YAKU_SEATCHARGE                      = 32  '客層別_席料ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_YAKU_SERVICE                         = 33  '客層別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_KYAKU_TECFREE1SHUKEIKUBUN            = 34  '客層別_TECﾌﾘｰ1集計区分
    Const P_CON_IDX_WORKKENSAKU_KYAKU_TECFREE2SHUKEIKUBUN            = 35  '客層別_TECﾌﾘｰ2集計区分
    Const P_CON_IDX_WORKKENSAKU_KYAKU_TECFREE3SHUKEIKUBUN            = 36  '客層別_TECﾌﾘｰ3集計区分
    Const P_CON_IDX_WORKKENSAKU_MENU_TECFREESHUKEIKUBUN              = 37  'ﾒﾆｭｰ別_TECﾌﾘｰ集計区分
    Const P_CON_IDX_WORKKENSAKU_JIKAN_KYAKUSO                        = 38  '売上実績_時間別客層
    Const P_CON_IDX_WORKKENSAKU_MEISAI_PAY                           = 39  '売上実績_支払明細
    Const P_CON_IDX_WORKKENSAKU_MEISAI_DISCOUNT                      = 40  '売上実績_値引明細
    Const P_CON_IDX_WORKKENSAKU_TICKETURIAGE                         = 41  '売上実績_ﾁｹｯﾄ売上
    Const P_CON_IDX_WORKKENSAKU_TICKETTAX                            = 42  'ﾁｹｯﾄ_税抜ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_CREDITURIAGE                         = 43  '売上実績_ｸﾚｼﾞｯﾄ売上
    Const P_CON_IDX_WORKKENSAKU_INOUT_RCV                            = 44  '売上実績_ﾃｲｸｱｳﾄ売上
    Const P_CON_IDX_WORKKENSAKU_TORIKESHI                            = 45  '売上実績_取消明細
    Const P_CON_IDX_WORKKENSAKU_SOKUHOU                              = 46  '売上実績_売上速報
    Const P_CON_IDX_WORKKENSAKU_MENUMASTER_RCV                       = 47  'ﾏｽﾀ_店舗ﾒﾆｭｰ
    Const P_CON_IDX_WORKKENSAKU_MENUBUMONMASTER_RCV                  = 48  'ﾏｽﾀ_店舗ﾒﾆｭｰ部門
    Const P_CON_IDX_WORKKENSAKU_KYAKUSOMASTER_RCV                    = 49  'ﾏｽﾀ_客層
    Const P_CON_IDX_WORKKENSAKU_URIAGEMASTER_RCV                     = 50  'ﾏｽﾀ_売上区分
    Const P_CON_IDX_WORKKENSAKU_NEBIKIMASTER_RCV                     = 51  'ﾏｽﾀ_値引区分
    Const P_CON_IDX_WORKKENSAKU_CREDITMASTER_RCV                     = 52  'ﾏｽﾀ_ｸﾚｼﾞｯﾄ会社
    Const P_CON_IDX_WORKKENSAKU_URIAGETICKETMASTER_RCV               = 53  'ﾏｽﾀ_売上ﾁｹｯﾄ
    Const P_CON_IDX_WORKKENSAKU_MENUGROUPMASTER_RCV                  = 54  'ﾏｽﾀ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ
    Const P_CON_IDX_WORKKENSAKU_POSCUBE_REDUCED_TAX_RATE_FLAG        = 55  'poscube軽減税率対応ﾌﾗｸﾞ
    Const P_CON_IDX_WORKKENSAKU_URIAGE_BASE_DATETIME                 = 56  '売上日判断基準日時
    Const P_CON_IDX_WORKKENSAKU_LASTRCV_MAKERCD                      = 57  '最終集信ﾒｰｶｰCD
    Const P_CON_IDX_WORKKENSAKU_LASTRCV_MAKERNAME                    = 58  '最終集信ﾒｰｶｰ名称
    Const P_CON_IDX_WORKKENSAKU_LASTRCV_POSTYPE                      = 59  '最終集信POS種別
    Const P_CON_IDX_WORKKENSAKU_LASTRCV_FORMATNAME                   = 60  '最終集信ﾌｫｰﾏｯﾄ名称
    Const P_CON_IDX_WORKKENSAKU_LASTRCV_TIME                         = 61  '最終集信日時
    Const P_CON_IDX_WORKKENSAKU_SHUSHIN_END_DAY                      = 62  '集信終了日
    Const P_CON_IDX_WORKKENSAKU_ROWNUMBER                            = 63  '行番号
    Const P_CON_IDX_WORKKENSAKU_RIREKI_TAIOU_FLAG                    = 64  '集信履歴対応フラグ
    Const P_CON_IDX_TANPIN_DISCOUNT_FLAG                             = 65  '日報単品値割引ﾌﾗｸﾞ

    '検索WORKテーブルタイトル（配列定義のためConstではなくDim使用）【修正POINT：実績項目追加】【修正POINT：詳細項目追加】
    Dim aparrCsvTitle(64)
    aparrCsvTitle( 0) = "SESSIONID"
    aparrCsvTitle( 1) = "作成日時"
    aparrCsvTitle( 2) = "サーバー名"
    aparrCsvTitle( 3) = "企業CD"
    aparrCsvTitle( 4) = "店舗CD"
    aparrCsvTitle( 5) = "企業名称"
    aparrCsvTitle( 6) = "店舗名称"
    aparrCsvTitle( 7) = "ｽﾃｰﾀｽ"
    aparrCsvTitle( 8) = "ﾒｰｶｰCD"
    aparrCsvTitle( 9) = "ﾒｰｶｰ名称"
    aparrCsvTitle(10) = "ﾌｫｰﾏｯﾄ番号"      '※POS種別
    aparrCsvTitle(11) = "ﾌｫｰﾏｯﾄ名称"
    aparrCsvTitle(12) = "POS機種名"
    aparrCsvTitle(13) = "経路CD"
    aparrCsvTitle(14) = "経路名称"
    aparrCsvTitle(15) = "疎通要否"
    aparrCsvTitle(16) = "売上実績_時間別"
    aparrCsvTitle(17) = "時間別_税抜ﾌﾗｸﾞ"
    aparrCsvTitle(18) = "時間別_単品値引ﾌﾗｸﾞ"
    aparrCsvTitle(19) = "時間別_値引ﾌﾗｸﾞ"
    aparrCsvTitle(20) = "時間別_席料ﾌﾗｸﾞ"
    aparrCsvTitle(21) = "時間別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
    aparrCsvTitle(22) = "売上実績_ﾒﾆｭｰ別"
    aparrCsvTitle(23) = "ﾒﾆｭｰ別_税ﾌﾗｸﾞ"
    aparrCsvTitle(24) = "ﾒﾆｭｰ別_単品値引ﾌﾗｸﾞ"
    aparrCsvTitle(25) = "ﾒﾆｭｰ別_TEC売上税抜計算"
    aparrCsvTitle(26) = "ﾒﾆｭｰ別_TEC売上税抜計算端数処理区分"
    aparrCsvTitle(27) = "売上実績_時間別ﾒﾆｭｰ"
    aparrCsvTitle(28) = "売上実績_客層別"
    aparrCsvTitle(29) = "客層別_税ﾌﾗｸﾞ"
    aparrCsvTitle(30) = "客層別_単品値引ﾌﾗｸﾞ"
    aparrCsvTitle(31) = "客層別_値引ﾌﾗｸﾞ"
    aparrCsvTitle(32) = "客層別_席料ﾌﾗｸﾞ"
    aparrCsvTitle(33) = "客層別_ｻｰﾋﾞｽ料ﾌﾗｸﾞ"
    aparrCsvTitle(34) = "客層別_TECﾌﾘｰ1集計区分"
    aparrCsvTitle(35) = "客層別_TECﾌﾘｰ2集計区分"
    aparrCsvTitle(36) = "客層別_TECﾌﾘｰ3集計区分"
    aparrCsvTitle(37) = "ﾒﾆｭｰ別_TECﾌﾘｰ集計区分"
    aparrCsvTitle(38) = "売上実績_時間別客層"
    aparrCsvTitle(39) = "売上実績_支払明細"
    aparrCsvTitle(40) = "売上実績_値引明細"
    aparrCsvTitle(41) = "売上実績_ﾁｹｯﾄ売上"
    aparrCsvTitle(42) = "ﾁｹｯﾄ_税抜ﾌﾗｸﾞ"
    aparrCsvTitle(43) = "売上実績_ｸﾚｼﾞｯﾄ売上"
    aparrCsvTitle(44) = "売上実績_ﾃｲｸｱｳﾄ売上"
    aparrCsvTitle(45) = "売上実績_取消明細"
    aparrCsvTitle(46) = "売上実績_売上速報"
    aparrCsvTitle(47) = "ﾏｽﾀ_店舗ﾒﾆｭｰ"
    aparrCsvTitle(48) = "ﾏｽﾀ_店舗ﾒﾆｭｰ部門"
    aparrCsvTitle(49) = "ﾏｽﾀ_客層"
    aparrCsvTitle(50) = "ﾏｽﾀ_売上区分"
    aparrCsvTitle(51) = "ﾏｽﾀ_値引区分"
    aparrCsvTitle(52) = "ﾏｽﾀ_ｸﾚｼﾞｯﾄ会社"
    aparrCsvTitle(53) = "ﾏｽﾀ_売上ﾁｹｯﾄ"
    aparrCsvTitle(54) = "ﾏｽﾀ_ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
    aparrCsvTitle(55) = "poscube軽減税率対応ﾌﾗｸﾞ"
    aparrCsvTitle(56) = "売上日判断基準日時"
    aparrCsvTitle(57) = "最終集信ﾒｰｶｰCD"
    aparrCsvTitle(58) = "最終集信ﾒｰｶｰ名称"
    aparrCsvTitle(59) = "最終集信ﾌｫｰﾏｯﾄ番号"  '※POS種別
    aparrCsvTitle(60) = "最終集信ﾌｫｰﾏｯﾄ名称"
    aparrCsvTitle(61) = "最終集信日時"
    aparrCsvTitle(62) = "集信終了日"
    aparrCsvTitle(63) = "行番号"
    aparrCsvTitle(64) = "日報単品値割引ﾌﾗｸﾞ"

    'CSVダウンロード時のファイル名
    Const P_CON_CSV_FILENAME = "uriage_config.csv"
    'CSVダウンロードのエラー終了ステータス
    Const P_CON_CSVDOWNLOAD_OK      = 0
    Const P_CON_CSVDOWNLOAD_ERROR   = 9901
    'CSVダウンロードのエラー時表示メッセージ
    Const P_CON_CSVDOWNLOAD_MSG_ERROR   = "CSVファイルのダウンロードに失敗しました"

    '検索条件に対するCONST
    Const P_CON_CONDITION_NOT_SET       = 0
    Const P_CON_CONDITION_CONFIGURED    = 1
    Const P_CON_CONDITION_RESERVATION   = 2
    Const P_CON_CONDITION_ALL           = 3

    '設定ｽﾃｰﾀｽに対するCONST
    Const P_CON_STATUS_NOT_SET          = 0
    Const P_CON_STATUS_CONFIGURED       = 1
    Const P_CON_STATUS_RESERVATION      = 2
    Const P_CON_STATUS_FOLLOW_ZENTEN    = 3
    Const P_CON_STATUS_ZENTEN_RESERVE   = 4
    Dim aparrStatusName(4)
    aparrStatusName(0) = "未設定"
    aparrStatusName(1) = "設定済"
    aparrStatusName(2) = "保留"
    aparrStatusName(3) = "全店準拠"
    aparrStatusName(4) = "保留"

    Dim aparrStatusName_Condition(3)
    aparrStatusName_Condition(0) = "未設定"
    aparrStatusName_Condition(1) = "設定済"
    aparrStatusName_Condition(2) = "保留"
    aparrStatusName_Condition(3) = "全て"

    'MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞに設定されている、フラグ値
    Const P_CON_MASTER_NOT_COVERED = 0
    Const P_CON_MASTER_SELECTABLE  = 1
    Const P_CON_MASTER_ESSENTIAL   = 2

    '表示フラグ値に対するCONST
    Const P_CON_KUBUN_NO_USE      = 0
    Const P_CON_KUBUN_USE         = 1
    Const P_CON_KUBUN_ESSENTIAL   = 2
    Const P_CON_KUBUN_NOT_COVERED = 9

    Dim aparrKubunName(9)    '実際に使用するのは「0,1,2,9」
    aparrKubunName(0) = "×"
    aparrKubunName(1) = "○"
    aparrKubunName(2) = "○"
    aparrKubunName(3) = ""
    aparrKubunName(4) = ""
    aparrKubunName(5) = ""
    aparrKubunName(6) = ""
    aparrKubunName(7) = ""
    aparrKubunName(8) = ""
    aparrKubunName(9) = ""

    Dim aparrKubunName_CSV(9)    'CSV出力用
    aparrKubunName_CSV(0) = "×"
    aparrKubunName_CSV(1) = "○"
    aparrKubunName_CSV(2) = "○"
    aparrKubunName_CSV(3) = ""
    aparrKubunName_CSV(4) = ""
    aparrKubunName_CSV(5) = ""
    aparrKubunName_CSV(6) = ""
    aparrKubunName_CSV(7) = ""
    aparrKubunName_CSV(8) = ""
    aparrKubunName_CSV(9) = ""

    '基本情報取得のIDX
    Const P_CON_TARGET_IDX_KIGYOCD      = 0   ' 0：企業CD
    Const P_CON_TARGET_IDX_TENPOCD      = 1   ' 1：店舗CD
    Const P_CON_TARGET_IDX_MAKERCD      = 2   ' 2：ﾒｰｶｰCD
    Const P_CON_TARGET_IDX_POSTYPE      = 3   ' 3：POS種別
    Const P_CON_TARGET_IDX_KEIROCD      = 4   ' 4：経路CD
    Const P_CON_TARGET_IDX_POSNAME      = 5   ' 5：POS機種名
    Const P_CON_TARGET_IDX_KIGYONAME    = 6   ' 6：企業名称
    Const P_CON_TARGET_IDX_TENPONAME    = 7   ' 7：店舗名称
    Const P_CON_TARGET_IDX_MAKERNAME    = 8   ' 8：ﾒｰｶｰ名称
    Const P_CON_TARGET_IDX_FORMATNAME   = 9   ' 9：ﾌｫｰﾏｯﾄ名称
    Const P_CON_TARGET_IDX_KEIRONAME    = 10  '10：経路名称
    Const P_CON_TARGET_IDX_STATUS       = 11  '11：ステータス
    Const P_CON_TARGET_IDX_POSKIGYOCD   = 12  '12：POS企業CD
    Const P_CON_TARGET_IDX_POSKIGYOUSE  = 13  '13：POS企業CD使用ﾌﾗｸﾞ
    Const P_CON_TARGET_IDX_POSTENPOUSE  = 14  '14：POS店舗CD端末番号使用ﾌﾗｸﾞ
    Const P_CON_TARGET_IDX_KEIRO_PUTGET  = 15 '15：経路PUTGET種類
    Const P_CON_TARGET_IDX_KEIRO_TSUSHIN = 16 '16：経路通信種類
    Const P_CON_TARGET_IDX_KEIRO_CONFIG  = 17 '17：経路設定単位

    Const P_CON_SERCH_YET_MODE_OFF    = 0   ' 0：検索画面を「検索前」で表示
    Const P_CON_SERCH_YET_MODE_ON     = 1   ' 1：検索画面を「検索済み」で表示
    Const P_CON_SERCH_YET_MODE_READY  = 2   ' 2：検索画面を検索実施済み（検索済みで表示するスタンバイ）
    '複写レイヤ用Const

    '複写レイヤ処理モード
    Const P_CON_COPY_SYORIMODE_NORMAL = 0   '複写レイヤ処理モード：通常（初期）
    Const P_CON_COPY_SYORIMODE_SEARCH = 1   '複写レイヤ処理モード：検索
    Const P_CON_COPY_SYORIMODE_COMMIT = 2   '複写レイヤ処理モード：更新

    '複写レイヤの検索店舗ラジオ値
    Const P_CON_TENPO_CHOICES_SOLO         = 0  '値指定
    Const P_CON_TENPO_CHOICES_MULTI        = 1  '複数指定
    Const P_CON_TENPO_CHOICES_FORWARDMATCH = 2  '前方一致
    Const P_CON_TENPO_CHOICES_RANGE        = 3  '範囲指定

    '複写レイヤの検索範囲
    Const P_CON_SCOPE_NOT_EXISTING         = 0  '設定済みデータ除外
    Const P_CON_SCOPE_INCLUDE_EXISTING     = 1  '設定済みデータも含む

%>
