<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.11.1 新規作成 by 力久
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tmff60"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_URIAGE                 'ポータルシステムID
    apSpec.strTitleBrowser   = "店休日マスタ"                       'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TM_CSS '画面に合わせて'              '機能別スタイルCSS'
    If Not cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then 'スマートフォンのサブタイトル文字サイズ変更用
        apSpec.strProgramCss     = "../tmff60/default.css?20141211s"               'プログラム固有CSS'
    Else
        apSpec.strProgramCss     = "../tmff60/default_smartphone.css?Rev=20.1.20"    'プログラム固有CSS'
    End If
    apSpec.strProgramJs      = "../tmff60/default.js?20141211a"     'プログラム固有JS'
    


'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "350px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13048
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

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面

Const P_CON_CALENDAR_DISPLAY_MODE_INSERT = 1 '店休日登録時
Const P_CON_CALENDAR_DISPLAY_MODE_DELETE = 2 '店休日削除時
Const P_CON_CALENDAR_DISPLAY_MODE_MOVE   = 3 '年月遷移時

Const P_CON_KENSAKU_MODE_KENSAKU    = 1 '検索ボタン押下時
Const P_CON_KENSAKU_MODE_CALENDAR   = 2 'カレンダー日付押下時

Const P_CON_TENKYUBI_SETTEI_MODE_DELINS   = 1 '削除/登録処理 
Const P_CON_TENKYUBI_SETTEI_MODE_DELETE   = 2 '削除処理


'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。


'【区分値】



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

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA


%>
