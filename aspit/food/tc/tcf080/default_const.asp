<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tcf080"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_SEISAN_KANRI           'ポータルシステムID
    apSpec.strTitleBrowser   = "調理工程表"                         'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TC_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../tcf080/default.css?20170522a"    'プログラム固有CSS'
    apSpec.strProgramJs      = "../tcf080/default.js?20170130a"     'プログラム固有JS'


'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 3007
Const P_CON_SUB_TITLE_NO_HONBU = 0
Const P_CON_SUB_TITLE_NO_TENPO = 1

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
aplngTenpoKbn = G_CON_TENPO_KBN_TENPO

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面


'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_KOTEIHYO_NONE               = 102       '調理工程表レイアウトマスタが登録されていません。
Const P_CON_RESULT_CODE_GYOTAI_MASTER_NONE          = 103       '業態マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 104       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_MENU_DATA_NONE              = 105       '参照するメニューがありませんでした。
Const P_CON_RESULT_CODE_OTHER_EXECUTE               = 106       '他ユーザにより処理中のデータが存在します。時間をおいて、再度検索実行から行ってください。
Const P_CON_RESULT_CODE_TARGET_DATA_UPDATED         = 107       '処理対象の調理工程表が変更または削除されています。再度検索実行から行ってください。
Const P_CON_RESULT_CODE_TARGET_DATA_KOUKAI_STOPPED  = 108       '処理対象の調理工程表が既に公開停止されています。再度検索実行から行ってください。
Const P_CON_RESULT_CODE_PREVIEW_CHECK_NG            = 109       '対象の調理工程表が削除されています。/対象の調理工程表が公開停止または削除されています。
Const P_CON_RESULT_CODE_OTHER_DEL                   = 200       '他ユーザによりデータが削除されています。調理工程表一覧画面から検索しなおしてください。
Const P_CON_RESULT_CODE_NO_COPY_FROM                = 201       '複写元となる調理工程表が存在しません。複写元対象を再度選択してください。
Const P_CON_RESULT_CODE_KOTEIHYO_EXIST              = 202       '調理工程表は既に存在します。調理工程表一覧画面から検索しなおしてください。
Const P_CON_RESULT_CODE_EXISTS_COPY_FAILED          = 203       '複写に一部失敗しました。処理に失敗した業態／店舗については、時間をおいて再度実行してください。
Const P_CON_RESULT_CODE_ALL_COPY_FAILED             = 204       '複写に失敗しました。時間をおいて再度実行してください。


'【調理工程表検索対象_区分値】
Const P_CON_KOUTEIHYO_SEARCH_TARGET_ALL             = 0 '全て
Const P_CON_KOUTEIHYO_SEARCH_TARGET_NOT_CREATED     = 1 '未作成
Const P_CON_KOUTEIHYO_SEARCH_TARGET_ALREADY_CREATED = 2 '作成済

'【調理工程表検索対象_未作成の一時保存区分】
Const P_CON_TEMPORARY_SAVE_KUBUN_INCLUDE_TEMP       = 0 '一時保存含む
Const P_CON_TEMPORARY_SAVE_KUBUN_NOT_INCLUDE_TEMP   = 1 '一時保存含まない
Const P_CON_TEMPORARY_SAVE_KUBUN_TEMP_ONLY          = 2 '一時保存のみ


'【調理工程区分】
Const P_CON_CHOURI_KBN_HANSEIHIN    = 1 '半製品食材
Const P_CON_CHOURI_KBN_GYOTAI       = 2 '業態メニュー
Const P_CON_CHOURI_KBN_TENPO        = 3 '店舗メニュー

'【新区分値】
Const P_CON_NEWOLD_KBN_OLD          = 0 '現
Const P_CON_NEWOLD_KBN_NEW          = 2 '新

'【税表示区分】
Const P_CON_ZEIHYOJI_KBN_ZEINUKI    = 1 '税抜
Const P_CON_ZEIHYOJI_KBN_ZEIKOMI    = 2 '税込

'【検索ワード_検索条件区分】
Const P_CON_KEY_WORD_SEARCH_METHOD_AND  = 0 'AND検索
Const P_CON_KEY_WORD_SEARCH_METHOD_OR   = 1 'OR検索

'【作成ステータス】
Const P_CON_CREATE_STATUS_NOT_CREATED           = 0   '未作成
Const P_CON_CREATE_STATUS_TEMP_CREATED          = 1   '一時保存
Const P_CON_CREATE_STATUS_CREATED               = 2   '作成完了
Const P_CON_CREATE_STATUS_CREATED_EXIST_TEMP    = 3   '作成完了（一時保存データ有）

'【公開ステータス】
Const P_CON_KOUKAI_STATUS_MIKOUKAI                  = 0   '未公開
Const P_CON_KOUKAI_STATUS_KOUKAI                    = 1   '公開中
Const P_CON_KOUKAI_STATUS_KOUKAI_EXIST_LATEST       = 2   '公開中（最新未公開データ有）
Const P_CON_KOUKAI_STATUS_STOP_KOUKAI_EXIST_LATEST  = 3   '公開停止（最新未公開データ有）
Const P_CON_KOUKAI_STATUS_STOP_KOUKAI               = 4   '公開停止

'【公開処理_押下ボタン区分】
Const P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_START       = 1     '公開ボタン
Const P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_LATEST_DATA = 2     '最新データで公開ボタン
Const P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_RESUME      = 3     '公開再開ボタン
Const P_CON_EXECUTE_KOUKAI_KUBUN_KOUKAI_STOP        = 4     '公開停止ボタン

'【公開処理_処理ステータス】
Const P_CON_TCP130_STATUS_SUCCESS           = 100     '正常終了
Const P_CON_TCP130_STATUS_FAILED_PART_TENPO = 997     '店舗用履歴データ作成で一部失敗
Const P_CON_TCP130_STATUS_TARGET_DATA_NONE  = 998     '処理対象データ無し
Const P_CON_TCP130_STATUS_FAILED            = 999     '異常終了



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

Const P_CON_TCP130_EXECUTE_INTERVAL_MINUTES = 30     '他ユーザ処理中チェックの指定時間（分）

'【表示件数リスト】
Dim aparrMaxCount(4)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
'レイヤ用
Dim aparrLayerMaxCount(6)
aparrLayerMaxCount(0) = 5
aparrLayerMaxCount(1) = 10
aparrLayerMaxCount(2) = 15
aparrLayerMaxCount(3) = 20
aparrLayerMaxCount(4) = 25
aparrLayerMaxCount(5) = 50
aparrLayerMaxCount(6) = 100


'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA


%>
