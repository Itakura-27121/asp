<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.2.4   No.14_045 新在庫棚卸管理システム 新規作成 by 吉村
'*              : Rev 18.11.14 No.18_006 同一食材の棚卸入力同時更新(s-784) by 石川
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.3.31  No.227 棚卸入力タイムアウトエラーの改善（s-1099） by 松尾
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 23.8.07  V2A9-482 棚卸関連機能の改修（s-1172）※２次着手分 by 山下
'*              : Rev 23.8.18  V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'*              : Rev 25.9.5  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by川﨑
'************************************************************************

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TG_CSS '画面に合わせて'
    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        'PCの場合
        apstrProgramCss = "../tgf200/default.css?20150204c"
    End If
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        'スマートフォンの場合
        apstrProgramCss = "../tgf200/default.css_smartp.css?20250905c"
    End If
    If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
        'タブレットの場合
        apstrProgramCss = "../tgf200/default.css_tablet.css?Rev=20.1.20"
    End If
    apstrProgramJs  = "../tgf200/default.js?20150204b"


'【タイトル】
Const P_CON_TITLE_BROWSER = "棚卸入力"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 7003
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
apintLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)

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
Const P_CON_SORT_ORDER_HACCHU_BUNRUI                = 1    '発注分類優先順位順
Const P_CON_SORT_ORDER_SHOKUZAI_CODE                = 2    '食材コード順
Const P_CON_SORT_ORDER_DAI_CHU_BUNRUI               = 3    '食材大分類/中分類順
'食材コード表示区分
Const P_CON_SHOW_SHOKUZAI_CODE_HIDE                 = 0    '表示しない
Const P_CON_SHOW_SHOKUZAI_CODE_SHOW                 = 1    '表示する
'半製品区分
Const P_CON_HANSEIHIN_KUBUN_SHOKUZAI_ONLY           = 1    '食材のみ
Const P_CON_HANSEIHIN_KUBUN_HANSEIHIN_ONLY          = 2    '半製品のみ
Const P_CON_HANSEIHIN_KUBUN_ALL                     = 9    '全て
'経費科目食材包含区分
Const P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_EXCLUDE   = 0    '含まない
Const P_CON_INCLUDE_KEIHI_KAMOKU_SHOKUZAI_INCLUDE   = 1    '含む
'棚卸入力状況別表示区分
Const P_CON_TANAOROSHI_INPUT_STATUS_NOT_INPUT       = 1    '未入力食材を表示
Const P_CON_TANAOROSHI_INPUT_STATUS_INPUT           = 2    '入力済み食材を表示
Const P_CON_TANAOROSHI_INPUT_STATUS_ALL             = 9    '全て表示


'自動生産の処理種別
Const P_CON_CLEAR_NYUKO             = 1 '入庫消込
Const P_CON_CLEAR_SYUKKO            = 2 '出庫消込
Const P_CON_SEISAN_NYUKO            = 3 '生産入庫
Const P_CON_SEISAN_SYUKKO           = 4 '生産出庫


'M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分
Const P_CON_TANKA_CALC_KUBUN_LAST_SHIIRE_TANKA      = 0    '最終仕入単価
Const P_CON_TANKA_CALC_KUBUN_AVERAGE_TANKA          = 1    '月別総平均単価
Const P_CON_TANKA_CALC_KUBUN_MASTER_TANKA           = 2    'マスタ単価
Const P_CON_TANKA_CALC_KUBUN_FIRST_IO               = 3    '先入先出法単価

'M_在庫ｺﾝﾄﾛｰﾙ.月末棚卸区分
Const P_CON_MONTH_END_TANA_KUBUN_NONE               = 0    '実施しない
Const P_CON_MONTH_END_TANA_KUBUN_EXEC               = 1    '実施する
Const P_CON_MONTH_END_TANA_KUBUN_EXEC_END_ONLY      = 2    '月末のみ実施する

'M_在庫ｺﾝﾄﾛｰﾙ.棚卸日表示区分
Const P_CON_TANA_DAY_DISPLAY_KUBUN_HIDE             = 0     '初期表示しない
Const P_CON_TANA_DAY_DISPLAY_KUBUN_SHOW             = 1     '初期表示する

'M_在庫ｺﾝﾄﾛｰﾙ.単価単位使用区分
Const P_CON_TANKA_TANI_USE_KUBUN_USE                = 1     '使用する
Const P_CON_TANKA_TANI_USE_KUBUN_TANA_PRIORITY      = 2     '棚卸単位優先

'M_在庫ｺﾝﾄﾛｰﾙ.分類別棚卸区分
Const P_CON_BUNRUI_BETSU_TANA_KUBUN_SHOKUZAI        = 0     '食材単位
Const P_CON_BUNRUI_BETSU_TANA_KUBUN_HACCHU_BUNRUI   = 1     '発注分類単位
Const P_CON_BUNRUI_BETSU_TANA_KUBUN_LOCATION        = 2     'ロケーション単位

'M_在庫ｺﾝﾄﾛｰﾙ.棚卸金額計算方法区分
Const P_CON_TANA_MONEY_CALC_KUBUN_NORMAL            = 1     '全単位分の数量集計後に棚卸単価を乗算
Const P_CON_TANA_MONEY_CALC_KUBUN_GCYUKAN_ADD       = 2     'G_中間棚卸F.棚卸金額を集計

'M_在庫ｺﾝﾄﾛｰﾙ.経費科目在庫計上区分
Const P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_NONE    = 0     '計上しない
Const P_CON_KEIHI_KAMOKU_ZAIKO_KEIJOU_KUBUN_EXEC    = 1     '計上する

'M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分2
Const P_CON_TANKA_CALC_KUBUN_BT_BUMON               = 0     '部門単位
Const P_CON_TANKA_CALC_KUBUN_BT_TENPO               = 1     '店舗単位

'M_在庫ｺﾝﾄﾛｰﾙ.棚卸理論値使用区分
Const P_CON_TANA_RIRON_USE_KUBUN_ZERO               = 0     '棚卸数=0とする
Const P_CON_TANA_RIRON_USE_KUBUN_RIRON              = 1     '棚卸数=理論数とする

'M_在庫ｺﾝﾄﾛｰﾙ.棚卸ｶﾚﾝﾀﾞｰ使用区分
Const P_CON_TANA_CALENDER_USE_KUBUN_NONE            = 0     '使用しない
Const P_CON_TANA_CALENDER_USE_KUBUN_USE_KIGYO       = 1     '使用する（企業単位）
Const P_CON_TANA_CALENDER_USE_KUBUN_USE_TENPO       = 2     '使用する（店舗単位）

'M_在庫ｺﾝﾄﾛｰﾙ.棚卸実施区分
Const P_CON_TANAOROSHI_EXEC_KUBUN_BUMON             = 1     '部門単位
Const P_CON_TANAOROSHI_EXEC_KUBUN_TENPO             = 2     '店舗単位

'M_在庫ｺﾝﾄﾛｰﾙ.週棚卸区分
Const P_CON_WEEK_TANA_EXEC_KUBUN_NONE               = 0     '曜日指定しない
Const P_CON_WEEK_TANA_EXEC_KUBUN_WEEKLY_FIXED       = 1     '曜日指定する（固定）
Const P_CON_WEEK_TANA_EXEC_KUBUN_WEEKLY             = 2     '曜日指定する（任意）

'M_在庫ｺﾝﾄﾛｰﾙ.棚卸日直近表示区分
Const P_CON_DEFAULT_TANA_DAY_KUBUN_PREV_DAY_BEFORE  = 0     '前日以前の直近
Const P_CON_DEFAULT_TANA_DAY_KUBUN_TODAY_BEFORE     = 1     '当日を含む直近

'M_在庫ｺﾝﾄﾛｰﾙ.単価計算区分_半製品
Const P_CON_TANKA_CALC_KUBUN_HAN_NORMAL          = 1     '食材の設定に準拠する
Const P_CON_TANKA_CALC_KUBUN_HAN_MASTER          = 2     'マスタ単価

'【ResultCode値】
Const P_CON_RESULT_CODE_ZAIKO_SHIME_WORK_IN_PROCESSING  = 1001  '"yyyy年mm月度の在庫締め処理中です。<br>時間をおいて再度実行してください。"
Const P_CON_RESULT_CODE_EXIST_HACCHU_BUNRUI_TANAOROSHI  = 1002  '"発注分類単位での入力実績があるため、食材単位での入力はできません。"
Const P_CON_RESULT_CODE_EXIST_SHOKUZAI_TANAOROSHI       = 1003  '"食材単位での入力実績があるため、発注分類単位での入力はできません。"
Const P_CON_RESULT_CODE_SUCCESSFUL_EXIST_DIFFERENCE     = 1004  '"更新が終了しました。<br>発注分類CD違いで単価の異なる食材が存在します。更新処理を行ってください。"
Const P_CON_RESULT_CODE_COUNT_OVER                      = 1005  '"表示件数が、1万件 を超えました。条件を絞って検索からやり直してください。"
Const P_CON_RESULT_CODE_NOT_UPDATE                      = 1006  '"入力不可レコードを更新"

Const P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT           = 6   'バッチが処理中である場合

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+0)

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

'【タイムアウト秒数】
Const P_CON_DB_COMMAND_TIMEOUT = 180

'【抽出上限数】
Const P_CON_MAX_COUNT_OVER = 10000
'【抽出時間範囲（何分前まで）】
Const P_CON_TIME_RANGE_MINUTES = 60

'【他ユーザ重複入力中メッセージ】
Const P_CON_MSG_EDITCAUTION_01 = "他ユーザも入力中です。"
Const P_CON_MSG_EDITCAUTION_02 = "該当の発注分類は他ユーザも入力中です。"

%>
