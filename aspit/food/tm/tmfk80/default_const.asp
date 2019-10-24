<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tmfk80"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_SEISAN_KANRI           'ポータルシステムID
    apSpec.strTitleBrowser   = "調理工程表レイアウト登録"           'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TM_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../tmfk80/default.css?20161115a"    'プログラム固有CSS'
    apSpec.strProgramJs      = "../tmfk80/default.js?20161115a"     'プログラム固有JS'


'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 0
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


'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_LAYOUT_USED                 = 102       'レイアウト「(レイアウト名)」は使用中のため削除できません。


'【区分値】
'・表示位置
Const P_CON_POSITION_FIXED  = 0 '指定不可
Const P_CON_POSITION_LEFT   = 2 '左詰め
Const P_CON_POSITION_CENTER = 3 '中央割付
Const P_CON_POSITION_RIGHT  = 1 '右詰め
'・端数処理区分はG_CON_HASU_SHORI_METHOD_XXXXX
'・端数処理有効桁数
Const P_CON_ROUNDING_DIGIT_0        = 0 '小数部有効桁数０（小数第一位を端数処理）
Const P_CON_ROUNDING_DIGIT_1        = 1 '小数部有効桁数１（小数第二位を端数処理）
Const P_CON_ROUNDING_DIGIT_2        = 2 '小数部有効桁数２（小数第三位を端数処理）
Const P_CON_ROUNDING_DIGIT_3        = 3 '小数部有効桁数３（小数第四位を端数処理）
'・出力形式
Const P_CON_OUTPUT_FORMAT_YYYYMMDD      = 1 'yyyy/mm/dd
Const P_CON_OUTPUT_FORMAT_NENGAPPI      = 2 'yyyy年mm月dd日
Const P_CON_OUTPUT_FORMAT_YYYYMMDD_HHMM = 3 'yyyy/mm/dd hh:nn
Const P_CON_OUTPUT_FORMAT_NENGAPPI_HHMM = 4 'yyyy年mm月dd日 hh:nn



'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE
Dim P_CON_IMG_BTN_OPEN
    P_CON_IMG_BTN_CLOSE = G_CON_IMG_BTN_TOGGLE_BASE_LAYOUT_CLOSE
    P_CON_IMG_BTN_OPEN  = G_CON_IMG_BTN_TOGGLE_BASE_LAYOUT_OPEN


%>
