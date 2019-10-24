<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 新規作成 by 力久
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tcf110"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_SEISAN_KANRI           'ポータルシステムID
    apSpec.strTitleBrowser   = "調理工程表　公開先設定"             'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TC_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../tcf110/default.css?20141211a"    'プログラム固有CSS'
    apSpec.strProgramJs      = "../tcf110/default.js?20141211a"     'プログラム固有JS'


'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 3010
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
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_NG_GET_POST_VALUE           = 103       '情報の取得に失敗しました。調理工程表一覧画面から検索しなおしてください。
Const P_CON_RESULT_CODE_NG_DELETE_MENU_INFO         = 104       '他ユーザにより対象のメニューが削除されています。調理工程表一覧画面から検索しなおしてください。
Const P_CON_RESULT_CODE_NG_DELETE_HANSEIHIN_INFO    = 105       '他ユーザにより対象の半製品が削除されています。調理工程表一覧画面から検索しなおしてください。
Const P_CON_RESULT_CODE_NG_DELETE_CHOURI_KOUTEIHYO  = 106       '他ユーザにより対象の調理工程表が削除されています。調理工程表一覧画面から検索しなおしてください。

Const P_CON_RESULT_CODE_DATA_NONE                   = 201       'ユーザによりデータが削除されています。<br>検索をやり直してください。
Const P_CON_RESULT_CODE_EXPOSE_TENPO_NONE           = 202       '公開先となる店舗は存在しません。
Const P_CON_RESULT_CODE_FAILED_EXE_KICK             = 203       '公開処理バッチの起動に失敗しました。再度公開処理を行ってください。 
Const P_CON_RESULT_CODE_NOW_EXPOSE                  = 204       '他ユーザにより公開処理中です。調理工程表一覧画面から検索しなおしてください。
Const P_CON_RESULT_CODE_AFTER_UPDATE                = 205       '調理工程表が他ユーザにより変更されています。調理工程表一覧画面から検索しなおしてください。
'【区分値】
'店舗検索　公開設定
Const P_CON_EXPOSE_SETTEI_METHOD_EXPOSE         = 0 '公開
Const P_CON_EXPOSE_SETTEI_METHOD_NOT_EXPOSE     = 1 '非公開
Const P_CON_EXPOSE_SETTEI_METHOD_ALL            = 2 '全て

'調理工程区分
Const P_CON_CHOURI_KOUTEI_KUBUN_ERROR       = -1    'POST値取得失敗用
Const P_CON_CHOURI_KOUTEI_KUBUN_HANSEIHIN   = 1     '半製品
Const P_CON_CHOURI_KOUTEI_KUBUN_GYOTAI      = 2     '業態ﾒﾆｭｰ

'新旧区分
Const P_CON_NEW_OLD_KUBUN_ERROR     = -1    'POST値取得失敗用
Const P_CON_NEW_OLD_KUBUN_OLD       = 0     '現在
Const P_CON_NEW_OLD_KUBUN_NEW       = 2     '新

'公開ステータス
Const P_CON_EXPOSE_STATUS_NOT_EXPOSE                        = 0 '未公開
Const P_CON_EXPOSE_STATUS_NOW_EXPOSE                        = 1 '公開中
Const P_CON_EXPOSE_STATUS_NOT_EXPOSE_A_PART                 = 2 '一部非公開
Const P_CON_EXPOSE_STATUS_NOW_EXPOSE_EXIST_NEW_DATA         = 3 '公開中(最新未公開データ有)
Const P_CON_EXPOSE_STATUS_NOT_EXPOSE_A_PART_EXIST_NEW_DATA  = 4 '一部非公開(最新未公開データ有)
Const P_CON_EXPOSE_STATUS_STOP_EXPOSE_EXIST_NEW_DATA        = 5 '公開停止(最新未公開データ有)
Const P_CON_EXPOSE_STATUS_STOP_EXPOSE                       = 6 '公開停止

'レシピ区分
Const P_CON_RECIPE_KUBUN_GYOTAI         = 0 '業態
Const P_CON_RECIPE_KUBUN_GYOTAI_TENPO   = 1 '業態店舗

'コマンドボタン値
Const P_CON_COMMAND_BUTTON_EXPOSE          = 1 '公開
Const P_CON_COMMAND_BUTTON_EXPOSE_NEW_DATA = 2 '最新データで公開
Const P_CON_COMMAND_BUTTON_EXPOSE_RESUME   = 3 '公開再開

'処理ｽﾃｰﾀｽ
Const P_CON_PROCESS_STATUS_SUCCESS              = 100 '成功
Const P_CON_PROCESS_STATUS_FAILED_ALL_TENPO     = 999 '全ての店舗失敗
Const P_CON_PROCESS_STATUS_TARGET_DATA_NONE     = 998 '対象店舗なし
Const P_CON_PROCESS_STATUS_FAILED_PART_TENPO    = 997 '一部の店舗失敗
Const P_CON_PROCESS_STATUS_FAILED_EXE_KICK      = 900 'Exe起動失敗

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10

'【文字列設定】
Const P_CON_MSG_ERR_TENPO_DATA_NONE  = "公開先となる店舗は存在しません。"
Const P_CON_MSG_ERR_TARGET_DELETE    = "他ユーザにより対象の{0}が削除されています。調理工程表一覧画面から検索しなおしてください。"
Const P_CON_MSG_COMF_START_PROCESS   = "{0}処理を実施します。よろしいですか？"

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
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_ICON_TREE_CLOSE
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_ICON_TREE_OPEN

%>
