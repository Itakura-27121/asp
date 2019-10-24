<!-- default_const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.1.19  新規作成 by 江崎
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) ドキュメントモード：Edge対応 by 吉村
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900)  by 松尾み
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tafb40"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_URIAGE                 'ポータルシステムID
    apSpec.strTitleBrowser   = "営業コメント照会"                   'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TA_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../tafb40/default.css?20141211a"    'プログラム固有CSS'
    apSpec.strProgramJs      = "../tafb40/default.js?20141211a"     'プログラム固有JS'


'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 1002
Const P_CON_SUB_TITLE_NO = 0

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
Dim apintLogonTenpoCd
apintLogonTenpoCd   = cfTryCInt(Trim(Session("wk_BrcCd")), 0)   '※非ajaxではセッションチェック後に再設定

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))                  '※非ajaxではセッションチェック後に再設定

'【サーバー名】
Dim apstrServerName
apstrServerName     = cfGetServerName()

'【店舗区分】※定数はfood/common_t/vbs_const.aspで定義
'0:G_CON_TENPO_KBN_TENPO（店舗）
'1:G_CON_TENPO_KBN_TENPO_HONBU（店舗+本部）
'2:G_CON_TENPO_KBN_TENPO_HAISOU（店舗+配送）
'3:G_CON_TENPO_KBN_HONBU_HAISOU（本部+配送）
'4:G_CON_TENPO_KBN_HAISOU（配送）
'9:G_CON_TENPO_KBN_ALL（全て）
'※店舗関連共通部品の未使用時は不要
Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_TENPO

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面


'【区分値】
'検索内容
Const P_CON_SEARCH_CONTENT_ITIRAN        = 0        '状況一覧
Const P_CON_SEARCH_CONTENT_JISSEKI       = 1        '実績項目集計
Const P_CON_SEARCH_CONTENT_COMMENT_ITIRAN = 2       'コメント一覧
'検索条件
Const P_CON_SEARCH_CONDITION_URIAGE      = 0        '売上日
Const P_CON_SEARCH_CONDITION_TENPO       = 1        '店舗
'対象期間
Const P_CON_TAISHO_KIKAN_VALUE           = 0        '単日指定
Const P_CON_TAISHO_KIKAN_RANGE           = 1        '範囲指定
'出力区分
Const P_CON_OUTPUT_KUBUN_CHIKU           = 0        '地区別
Const P_CON_OUTPUT_KUBUN_GYOTAI          = 1        '業態別
Const P_CON_OUTPUT_KUBUN_TENPO           = 2        '店舗別
Const P_CON_OUTPUT_KUBUN_KEI             = 3        '総合計
'地区計選択
Const P_CON_OUTPUT_CHIKU_SELECT_MEISAI   = 0        '店舗明細
Const P_CON_OUTPUT_CHIKU_SELECT_KEI      = 1        '地区計
'地区計選択
Const P_CON_OUTPUT_GYOTAI_SELECT_MEISAI  = 0        '店舗明細
Const P_CON_OUTPUT_GYOTAI_SELECT_KEI     = 1        '業態計
'コメント状態
Const P_CON_COMMENT_NO_KAKUNIN           = 0        '未確認のみ
Const P_CON_COMMENT_NO_KAITOU            = 1        '未回答のみ
Const P_CON_COMMENT_ALL                  = 2        '全て
'コメント入力
Const P_CON_COMMENT_EXIST                = 0        '有
Const P_CON_COMMENT_NO_EXIST             = 1        '無
Const P_CON_COMMENT_INPUT_ALL            = 2        '全て




'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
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

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

Const P_CON_IMG_ICON_TRANSITION  	 = "../tafb30/images/icon_Transition.gif"        '遷移

'遷移先/遷移元ウインドウ
Const P_CON_MOVE_WINDOW = "tafb30"


%>
