<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'*              : Rev 20.3.3   No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031）by 藤本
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
    apstrProgramCss = "../tafb50/default.css?20200303a"
    apstrProgramJs  = "../tafb50/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "取消レシート照会"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 99999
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
aplngTenpoKbn = G_CON_TENPO_KBN_ALL

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面


'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_KIGYO_SYUSEI_MASTER_NONE    = 103       '企業修正マスタが登録されていません。


'【区分値】
'指定日時の形式
Const P_CON_DATE_TYPE_NENDO = "1"       '年度指定
Const P_CON_DATE_TYPE_GATSUDO = "2"     '月度指定
Const P_CON_DATE_TYPE_DAY = "3"         '日指定

'指定日時の期間
Const P_CON_DATE_KIKAN_SINGLE = "1"     '単日指定、単月指定
Const P_CON_DATE_KIKAN_MULTI = "2"      '範囲指定

'遷移元取消項目
Const P_CON_TORIKESHI_HANDY = "1"         'ﾊﾝﾃﾞｨﾒﾆｭｰ取消
Const P_CON_TORIKESHI_POS = "2"           'POSﾒﾆｭｰ取消
Const P_CON_TORIKESHI_BEFORE_KAIKEI = "3" '会計前一括取消
Const P_CON_TORIKESHI_AFTER_KAIKEI = "4"  '会計後一括取消
Const P_CON_TORIKESHI_ALL = "5"           '取消項目全て

'表示順
Const P_CON_DISP_ORDER_URIAGE = 1       '売上日、会計日時
Const P_CON_DISP_ORDER_TANTOUSHA = 2    'レジ担当者、会計日時
Const P_CON_DISP_ORDER_RECEIPT_NO = 3   'レシートNo

'理由
Const P_CON_REASON_ALL = 1          '全て
Const P_CON_REASON_EXIST = 2        '入力あり
Const P_CON_REASON_NOT_EXIST = 3    '入力なし

'レシート詳細タブ
Const P_CON_TAB_RECEIPTINFO = 1 'レシート詳細タブ
Const P_CON_TAB_MEISAI = 2      '明細タブ
Const P_CON_TAB_REASON = 3      '理由タブ

'抽出取消レシートHF.取消区分 取消項目
Const P_CON_MENU_TORIKESHI = 1      'ﾒﾆｭｰ取消
Const P_CON_BEFORE_KAIKEI = 2       '会計前一括取消
Const P_CON_AFTER_KAIKEI = 3        '会計後一括取消
Const P_CON_ALL_TORIKESHI = 4       '一括取消復旧
Const P_CON_CHANGE_URIAGE_KBN = 5   '売上区分変更

'抽出取消レシートMF.ﾒﾆｭｰ取消区分 取消項目
Const P_CON_MENU_TORIKESHI_HANDY = "2"         'ﾊﾝﾃﾞｨﾒﾆｭｰ取消
Const P_CON_MENU_TORIKESHI_POS = "3"           'POSﾒﾆｭｰ取消

Const P_CON_MSG_WARNING_POS_MODEL = "注）　POSの機種によっては、取消レシートのデータが存在しない場合があります。"

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 20
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-3)
P_CON_MAX_YEAR = (Year(Now))

'【表示件数リスト】
Dim aparrMaxCount(4)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA


%>
