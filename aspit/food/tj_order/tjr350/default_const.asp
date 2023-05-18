<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.9.2 新規作成 by 藤本
'*              :Rev 23.5.09 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TJ_CSS '画面に合わせて'
    apstrProgramCss = "../tjr350/default.css?20141211a"
    apstrProgramJs  = "../tjr350/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "受注予定確認履歴"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 10010
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION							（[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI							（[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO							（[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION					（[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	（[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim aplngMstReferType
aplngMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO

Dim apstrProgramId
apstrProgramId = Session("PROCID")

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【営業所無しユーザ全営業所操作フラグ】
Dim apblnEigyoshoResultFlg

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim aplngLogonEigyoshoCd
aplngLogonEigyoshoCd	= cfTryCLng(Trim(Session("wk_BrcCd")), 0)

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
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE     = 103       '受注基本マスタが登録されていません。


'【区分値】
'○ファイル区分
Const P_CON_OUTPUT_EXTENSION_KUBUN_PDF = 1           'PDFﾌｧｲﾙ(ﾌﾟﾚﾋﾞｭｰ)
Const P_CON_OUTPUT_EXTENSION_KUBUN_CSV = 2           'CSVﾌｧｲﾙ(ﾀﾞｳﾝﾛｰﾄﾞ)

'○処理区分(L_受注予定出力ログ)
Const P_CON_SHORI_KUBUN_ZENKEN     = 1  '1:全件
Const P_CON_SHORI_KUBUN_SABUN      = 2  '2:差分
Const P_CON_SHORI_KUBUN_SNAPSHOT   = 3  '3:スナップショット
Const P_CON_SHORI_KUBUN_RIREKI     = 4  '4:履歴

'○L_受注予定検索実行履歴_検索条件.表示ID の定数値
Const P_CON_HYOJI_ID_NOHIN_YOTEI_DATE = 1      '納品予定日
Const P_CON_HYOJI_ID_KIGYO_NAME       = 2      '企業名称
Const P_CON_HYOJI_ID_DISP_JOKEN       = 3      '表示条件
Const P_CON_HYOJI_ID_OUTPUT_KUBUN     = 4      '出力条件
Const P_CON_HYOJI_ID_DISP_TANNI       = 5      '表示単位
Const P_CON_HYOJI_ID_SABUN_OUTPUT     = 6      '差分出力
Const P_CON_HYOJI_ID_GYOSHA_SHOKUZAI_CODE = 7  '業者食材コード
Const P_CON_HYOJI_ID_GYOSHA_SHOKUZAI_NAME = 8  '業者食材名称
Const P_CON_HYOJI_ID_HAISOU_ROUTE_GROUP   = 9  '配送ルートグループ
Const P_CON_HYOJI_ID_HAISOU_ROUTE         = 10 '配送ルート
Const P_CON_HYOJI_ID_SHIWAKE_GROUP        = 11 '仕分グループ
Const P_CON_HYOJI_ID_HAISOU_PATTERN       = 12 '配送パターン
Const P_CON_HYOJI_ID_KAI_PAGE             = 13 '改ページ区分

'○画面区分
Const P_CON_SCREEN_KUBUN_KENSAKU         = 0  '初期画面(検索条件表示部分)
Const P_CON_SCREEN_KUBUN_EXECUTE_HISTORY = 1  '検索実行履歴レイヤ表示画面
Const P_CON_SCREEN_KUBUN_JOKEN_CHANGE    = 2  '履歴確認/条件変更レイヤ表示画面

'----------
'検索条件部
'----------
'○表示条件
Const P_CON_DISP_JOKEN_TENPO    = 1   '店舗別
Const P_CON_DISP_JOKEN_SHOKUZAI = 2   '食材別
Const P_CON_DISP_JOKEN_BUNRUI   = 3   '分類別

'○出力区分
Const P_CON_OUTPUT_KUBUN_KIGYO  = 1   '企業単位
Const P_CON_OUTPUT_KUBUN_TENPO  = 2   '店舗単位

'○表示単位
Const P_CON_DISP_TANNI_TANKA   = 1   '単価単位
Const P_CON_DISP_TANNI_HACCHU  = 2   '発注単位

'○検索条件オプションの表示可否ﾌﾗｸﾞ
Const P_CON_DISP_SEARCH_OPTION_OFF = 0  '非表示
Const P_CON_DISP_SEARCH_OPTION_ON  = 1  '表示

'○差分出力
Const P_CON_SABUN_OUTPUT_ALL        = 1   '全件を出力し差分を合計欄に出力
Const P_CON_SABUN_OUTPUT_SABUN_ONLY = 2   '差分のある食材のみを出力

'○業者食材コード  指定区分
Const P_CON_SHITEI_METHOD_NO_SHITEI = 0   '指定無し

'○配送パターン毎の改ページ可否
Const P_CON_KAI_PAGE_HAISOU_PATTERN_OFF = 1   '配送パターンごとに改ページしない
Const P_CON_KAI_PAGE_HAISOU_PATTERN_ON  = 2   '配送パターンごとに改ページする

'○配送ﾊﾟﾀｰﾝｾﾚｸﾄ内の選択無しのコード
Const P_CON_HAISOU_SELECT_NO_SELECT_CODE = -999

'----------
'検索実行履歴レイヤ
'----------
'○履歴レイヤ展開イベント発生元区分
Const P_CON_MODE_HISTORY_OPEN_TRIGGER_INITIALIZE  = 1  '初期表示時
Const P_CON_MODE_HISTORY_OPEN_TRIGGER_CMD_HISTORY = 2  'ｺﾏﾝﾄﾞﾎﾞﾀﾝの「履歴検索」クリック時
Const P_CON_MODE_HISTORY_OPEN_TRIGGER_SUB_RETURN  = 3  '履歴確認/条件変更レイヤから「戻る」クリック時

'○参照期間
Const P_CON_REFERENCE_NO_DISP_AFTER_NOHIN_DATE = 0    '納品予定日を過ぎた履歴を表示しない
Const P_CON_REFERENCE_DISP_A_MONTH             = 1    '納品日を過ぎた履歴を表示する(1ヶ月まで)

'L_受注予定検索実行履歴 登録可否ﾌﾗｸﾞ
Const P_CON_CREATE_HISTORY_ON  = 1
Const P_CON_CREATE_HISTORY_OFF = 0

'翌週分履歴登録 登録可否ﾌﾗｸﾞ
Const P_CON_CREATE_HISTORY_NEXT_WEEK_ON  = 1
Const P_CON_CREATE_HISTORY_NEXT_WEEK_OFF = 0

'【処理ｽﾃｰﾀｽ】L_受注予定出力ログ
Const P_CON_SHORI_STATUS_SUCCESS = 100
Const P_CON_SHORI_STATUS_DATA_NONE = 998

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

'■帳票設定画面
Const P_CON_FORMAT_PAGE_PAGENUM_AND_ALLPAGENUM = 2
Const P_CON_FORMAT_DATE_NENGAPPI = 3
Const P_CON_FORMAT_TIME_HH24MM = 1

%>
