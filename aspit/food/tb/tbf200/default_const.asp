<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.10.24 新規作成 by 藤本
'*              : Rev 18.1.22  No.17_070  勤怠データダウンロードの検索条件追加（s-762）
'************************************************************************
    
Const P_CON_LOG_NAME = "tbf200"
Const P_CON_CSS_PATH = "../tbf200/tbf200.css?20161228"

'表示モード(DispMode)
Const P_CON_DISP_MODE_INITIAL         = 9       'ﾒﾆｭｰ画面からの遷移(初期表示)
Const P_CON_DISP_MODE_DL_JOKEN        = 0       '勤怠データダウンロード画面
Const P_CON_DISP_MODE_PATTERN_SETTING = 1       '勤怠データパターン設定画面
Const P_CON_DISP_MODE_CONVERT_SETTING = 2       '勤怠データ変換表設定画面

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
apstrComType    = Trim(Session("ComType"))                      '※非ajaxではセッションチェック後に再設定
apstrWkComType  = Trim(Session("wk_ComType"))                   '※非ajaxではセッションチェック後に再設定
apblnIsAspit    = (apstrComType = CON_ASPIT)                    '※非ajaxではセッションチェック後に再設定
apblnIsTenpo    = (apstrWkComType = CON_TENPO)                  '※非ajaxではセッションチェック後に再設定

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)   '※非ajaxではセッションチェック後に再設定

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)   '※非ajaxではセッションチェック後に再設定

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))                  '※非ajaxではセッションチェック後に再設定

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

'【区分値】
'○検索条件画面
'--- 対象ﾃﾞｰﾀ
Const P_CON_RDO_TARGET_DATA_KINTAI_JISSEKI  = 1     '勤怠実績
Const P_CON_RDO_TARGET_DATA_JUGYOIN_INFO    = 2     '従業員情報
Const P_CON_RDO_TARGET_DATA_JUGYOIN_HISTORY = 3     '従業員履歴
'--- 検索条件
Const P_CON_RDO_SEARCH_JOKEN_GATSUDO = 1            '月度
Const P_CON_RDO_SEARCH_JOKEN_HIDUKE  = 2            '日付
'--- 対象期間指定
Const P_CON_RDO_TARGET_KIKAN_SINGLE = 1             '単日(単月)指定
Const P_CON_RDO_TARGET_KIKAN_RANGE  = 2             '範囲指定
'--- 表示対象ﾃﾞｰﾀ
Const P_CON_RDO_HYOJI_TAISHO_SHOZOKU_TENPO = 1      '現在の所属店舗
Const P_CON_RDO_HYOJI_TAISHO_INPUT_TENPO   = 2      '入力店舗
'--- 退職者
Const P_CON_RDO_TAISHOKUSHA_DISP_ON  = 1            '表示
Const P_CON_RDO_TAISHOKUSHA_DISP_OFF = 2            '非表示
'--- 従業員区分
Const P_CON_JUGYOIN_CODE_SHITEI_METHOD_VALUE = 1    '値指定
Const P_CON_JUGYOIN_CODE_SHITEI_METHOD_RANGE = 2    '範囲指定
'--- DL対象
Const P_CON_RDO_DOWNLOAD_ALL = 0                '全て
Const P_CON_RDO_DOWNLOAD_ERR = 1                '絞り込む
'--- 圧縮形式
Const P_CON_RDO_ARCHIVE_TYPE_CAB = 1                'CAB形式
Const P_CON_RDO_ARCHIVE_TYPE_ZIP = 2                'ZIP形式
Const P_CON_RDO_ARCHIVE_TYPE_NON = 3                '非圧縮

'--- DLパターン内の勤怠ﾊﾟﾀｰﾝ
Const P_CON_K_PATTERN_OUEN                     = 0   'VTB_給与連携DL_応援
Const P_CON_K_PATTERN_KINTAI                   = 1   'VTB_給与連携DL_勤怠
Const P_CON_K_PATTERN_SHUKEI                   = 2   'VTB_給与連携DL_勤怠集計
Const P_CON_K_PATTERN_SHUKEI_NENGETU           = 3   'VTB_給与連携DL_勤怠集計_年月
Const P_CON_K_PATTERN_SHIFT                    = 4   'VTB_給与連携DL_ｼﾌﾄﾃﾞｰﾀ
Const P_CON_K_PATTERN_OUEN_SHIFT               = 5   'VTB_給与連携DL_応援ｼﾌﾄﾃﾞｰﾀ
Const P_CON_K_PATTERN_KAIRI                    = 6   'VTB_給与連携DL_勤怠_乖離時間
Const P_CON_K_PATTERN_ZENTEKIYOKBN             = 7   'VTB_給与連携DL_勤怠集計_全適用区分
Const P_CON_K_PATTERN_ZENTEKIYOKBN_M           = 8   'VTB_給与連携DL_勤怠集計_全適用区分まとめ
Const P_CON_K_PATTERN_ZANGYOJIKAN              = 9   'VTB_給与連携DL_勤怠集計_算出残業時間
Const P_CON_K_PATTERN_SHUKEI_OUENTENPOBETU     = 10  'VTB_給与連携DL_勤怠_応援店舗別集計

'[L_ﾀﾞｳﾝﾛｰﾄﾞ検索条件F].[表示順]における定数値
Const P_CON_HYOJIJUN_TARGET_DATA   = 1       '対象ﾃﾞｰﾀ
Const P_CON_HYOJIJUN_TARGET_KIKAN  = 2       '対象期間
Const P_CON_HYOJIJUN_KIGYO_NAME    = 3       '企業名称
Const P_CON_HYOJIJUN_TENPO_NAME    = 4       '店舗名称
Const P_CON_HYOJIJUN_HYOJI_TAISHO  = 5       '表示対象ﾃﾞｰﾀ
Const P_CON_HYOJIJUN_BUSHO_NAME    = 6       '部署名称
Const P_CON_HYOJIJUN_SHAIN_KUBUN   = 7       '従業員区分
Const P_CON_HYOJIJUN_TAISHOKU_DISP = 8       '退職者表示
Const P_CON_HYOJIJUN_KANRI_KUBUN   = 9       '管理区分
Const P_CON_HYOJIJUN_JUGYOIN_CODE  = 10      '従業員コード
Const P_CON_HYOJIJUN_JUGYOIN_NAME  = 11      '従業員氏名
Const P_CON_HYOJIJUN_DL_TAISHO     = 12      'DL対象
Const P_CON_HYOJIJUN_DL_PATTERN    = 13      'DLパターン
Const P_CON_HYOJIJUN_DL_FILENAME   = 14      'DLファイル名
Const P_CON_HYOJIJUN_ARCHIVE_TYPE  = 15      '圧縮形式

'履歴レイヤ
Const P_CON_HISTORY_DISP_LIMIT = 3           '履歴は３日前まで表示
%>
