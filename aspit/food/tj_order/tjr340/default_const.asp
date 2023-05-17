<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.5.20 新規作成 by 力久
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
Dim apblnIsShiire   '仕入先ユーザログインの場合True
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)
apblnIsTenpo    = (apstrWkComType = CON_TENPO)
apblnIsShiire   = (apstrWkComType = CON_SIIRE)

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    If apstrWkComType = CON_SIIRE Then
        apstrSystemCss = TJ_CSS '画面に合わせて'
    Else
        apstrSystemCss = TH_CSS '画面に合わせて'
    End If
    apstrProgramCss = "../tjr340/default.css?20141211b"
    apstrProgramJs  = "../tjr340/default.js?20141211c"


'【タイトル】
Const P_CON_TITLE_BROWSER = "発注書兼納品書"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 10009
Const P_CON_SUB_TITLE_NO = 0

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)
    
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
    
'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION							（[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI							（[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO							（[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION					（[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	（[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim aplngMstReferType
aplngMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO
    
'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【営業所無しユーザ全営業所操作フラグ】
Dim apblnEigyoshoResultFlg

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
Const P_CON_ONLY_KIGYO            = 1    '企業のみ

Const P_CON_GET_MEISAI_SQL        = 1    '明細取得時SQL作成
Const P_CON_GET_PREVIEW_SQL       = 2    '帳票取得時SQL作成

Const P_CON_BEFORE_SHIME     = 1         '未締
Const P_CON_BEFORE_SHUKKA    = 2         '締済み出荷前
Const P_CON_AFTER_SHUKKA1    = 3         '出荷済み1
Const P_CON_AFTER_SHUKKA2    = 4         '出荷済み2(ｿﾌﾒﾘ)

'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_TARGET_NONE                 = 103       '対象企業ではありません。
Const P_CON_RESULT_CODE_SHIIRESAKI_NONE             = 104       '仕入先マスタが登録されていません。
Const P_CON_RESULT_CODE_TARGET_KIGYO_NONE           = 105       'ソフトメリット連携の対象企業がありません。


'【区分値】
Const P_CON_PDF_TYPE_PREVIEW1   = "tjr340_1"    '控え無し用帳票
Const P_CON_PDF_TYPE_PREVIEW2   = "tjr340_2"    '控え有り用帳票


'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-1)
P_CON_MAX_YEAR = (Year(Now)+1)

'最大帳票行数
Const P_CON_MAX_PDF_LINE_NUMBER = 18

'最大管理数値
Const P_CON_CONTROL_NUMBER = 999999999999

'最大管理文字列
Const P_CON_CONTROL_SENTENCE = "ZZZZZZZZZZZZZ"
    
'最大明細表示レコード件数
Const P_CON_MAX_RECORD_COUNT = 5000
Const P_CON_RESULT_MAX_RECORD_COUNT_OVER = 5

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
        
'日付指定ラジオボタン用定数
Const P_CON_DATE_SHITEI_SINGLE          = 1 '単日指定
Const P_CON_DATE_SHITEI_MULTIPLE        = 2 '範囲指定

'控えの出力
Const P_CON_HIKAE_OUTPUT_OFF        = 0 '無し
Const P_CON_HIKAE_OUTPUT_ON         = 1 '有り

%>
