<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.11.15 新規作成 by 力久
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
apstrProgramCss = "../tafb80/default.css?20141211a"
apstrProgramJs  = "../tafb80/default.js?20141211a"
'【タイトル】
Const P_CON_TITLE_BROWSER = "POSデータ再取込"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 1006
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)
apblnIsTenpo    = (apstrComType = CON_TENPO) 

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("ComCd")), 0)                      '※管理者利用不可画面かつ「wk_ComCd」に値が入ってないので、「ComCd」で代用する

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("BrcCd")), 0)                      '※管理者利用不可画面かつ「wk_BrcCd」に値が入ってないので、「BrcCd」で代用する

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


'【区分値】
'処理ｽﾃｰﾀｽ
Const P_CON_PROCESS_STATUS_ALL              = 1 '全て
Const P_CON_PROCESS_STATUS_NOT_PROCESS      = 2 '未処理
Const P_CON_PROCESS_STATUS_WAIT_PROCESS     = 3 '処理待ち
Const P_CON_PROCESS_STATUS_SUCCESS_PROCESS  = 4 '正常処理
Const P_CON_PROCESS_STATUS_ERROR_PROCESS    = 5 '異常終了
    
Const P_CON_TABLE_VALUE_PROCESS_STATUS_NOT_PROCESS      = 0    '未処理
Const P_CON_TABLE_VALUE_PROCESS_STATUS_WAIT_PROCESS     = 1    '処理待ち
Const P_CON_TABLE_VALUE_PROCESS_STATUS_SUCCESS_PROCESS  = 100  '正常処理
Const P_CON_TABLE_VALUE_PROCESS_STATUS_ERROR_PROCESS    = 999  '異常終了
    
'出力順
Const P_CON_OUTPUT_ORDER_POS                = 1 'POS種別順
Const P_CON_OUTPUT_ORDER_KIGYO_TENPO        = 2 '企業CD、店舗CD
Const P_CON_OUTPUT_ORDER_ERROR_DATE         = 3 'エラー発生日時

'再取込方法区分
Const P_CON_RE_FETCH_METHOD_KUBUN_KIGYO_TENPO = 1   '企業店舗指定

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15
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

'ファイル未存在時のメッセージ
Const P_CON_MSG_NO_FILE = "対象ファイルが存在しませんでした"

%>
