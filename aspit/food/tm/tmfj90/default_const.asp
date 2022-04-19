<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.01.27 新規作成 by八太
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.4.18 No.362 営業コメント入力設定マスタ明細増対応（help-7651） by 川上
'************************************************************************


'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TM_CSS '画面に合わせて'
    apstrProgramCss = "../tmfj90/default.css?Rev=21.12.24"
    apstrProgramJs  = "../tmfj90/default.js"


'【タイトル】
Const P_CON_TITLE_BROWSER = "営業コメント入力設定マスタ"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13036
Const P_CON_SUB_TITLE_NO_DEFAULT  = 0
Const P_CON_SUB_TITLE_NO_RECORD   = 4
Const P_CON_SUB_TITLE_NO_RESULT   = 1
Const P_CON_SUB_TITLE_NO_COMMENT  = 2
Const P_CON_SUB_TITLE_NO_CATEGORY = 3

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
Dim apintLogonTenpoCd
apintLogonTenpoCd   = cfTryCInt(Trim(Session("wk_BrcCd")), 0)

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
Dim apintTenpoKbn
apintTenpoKbn = G_CON_TENPO_KBN_TENPO

'【処理モード】
Const P_CON_SHORI_MODE_DEFAULT      = 0    '初期画面
Const P_CON_SHORI_MODE_CATEGORY     = 1    '見出し設定画面
Const P_CON_SHORI_MODE_COMMENT      = 2    '売上コメント設定画面
Const P_CON_SHORI_MODE_DESCRIPTION  = 3    '売上明細設定画面
Const P_CON_SHORI_MODE_ACHIEVEMENTS = 4    '実績項目設定画面

'【区分値】



'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-1)
P_CON_MAX_YEAR = (Year(Now)+1)

'【表示件数リスト】
Dim aparrMaxCount(4)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
'aparrMaxCount(5) = 50
'aparrMaxCount(6) = 100

'【表示件数リスト（メニュー検索用）】
Dim aparrMenuSearchMaxCount(6)
aparrMenuSearchMaxCount(0) = 5
aparrMenuSearchMaxCount(1) = 10
aparrMenuSearchMaxCount(2) = 15
aparrMenuSearchMaxCount(3) = 20
aparrMenuSearchMaxCount(4) = 25
aparrMenuSearchMaxCount(5) = 50
aparrMenuSearchMaxCount(6) = 100

'【明細グループ詳細設定画面での検索時チェックボックス】
Dim apintDefaultKigyoKyotsu
Dim apintDefaultGyotaiKyotsu
Dim apintDefaultTenpoKobetsu


'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

'コマンドボタン
Const P_CON_IMG_CMD_SAMPLE      = "../tmfj90/images/cmd_sample.gif"     'サンプル
Const P_CON_IMG_CMD_CAPTION          = "../tmfj90/images/EigyoNippoCategory.gif"     '見出し
Const P_CON_IMG_CMD_COMMENT          = "../tmfj90/images/EigyoNippoComment.gif"      'コメント
Const P_CON_IMG_CMD_ACHIEVEMENTS     = "../tmfj90/images/EigyoNippoAchievements.gif" '明細
Const P_CON_IMG_CMD_DESCRIPTION      = "../tmfj90/images/EigyoNippoDescription.gif"  '実績



'～～固有Const値～～
'共通：各画面でデフォルト値を取る際の企業コード（0）
Const P_CON_PUBLIC_COMPANY_CODE      = 0

'共通：ログ出力用
Const P_CON_INS_UPD_DEL = 1                        'InsLog用処理区分(登録・更新・削除)

'**********************************************
'****見出し設定画面（旧：カテゴリ設定画面）****
'**********************************************
'見出し設定画面の明細タイトル行
Const P_CON_CATEGORY_TITLE_MIDASHI      = ""
Const P_CON_CATEGORY_TITLE_MIDASHINAME  = "見出し名称"
Const P_CON_CATEGORY_TITLE_HYOJI        = "表示順"
Const P_CON_CATEGORY_TITLE_HYOJICONTROL = "表示制御"

'見出し設定画面の明細見出しの表示文言
Const P_CON_CATEGORY_MIDASHI_GROUP0 = "明細グループ"
Const P_CON_CATEGORY_MIDASHI_GROUP1 = "実績グループ1"
Const P_CON_CATEGORY_MIDASHI_GROUP2 = "実績グループ2"
Const P_CON_CATEGORY_MIDASHI_GROUP3 = "実績グループ3"

'見出し設定画面の明細表示行数
Const P_CON_CATEGORY_MEISAI_LINECOUNT = "4"

'******************************************************
'****コメント入力見出し設定画面（コメント設定画面）****
'******************************************************
'コメント画面の明細タイトル行：列設定テーブル
Const P_CON_COMMENT_COL_TITLE_MIDASHI      = ""
Const P_CON_COMMENT_COL_TITLE_MIDASHINAME  = "表示名称"
Const P_CON_COMMENT_COL_TITLE_HYOJI        = "表示順"
Const P_CON_COMMENT_COL_TITLE_HYOJICONTROL = "表示制御"

'コメント画面の明細見出しの表示文言：列設定テーブル
Const P_CON_COMMENT_COL_MIDASHI_1 = "日次コメント"
Const P_CON_COMMENT_COL_MIDASHI_2 = "週次コメント"
Const P_CON_COMMENT_COL_MIDASHI_3 = "月次コメント"

'コメント画面の明細タイトル行：行設定テーブル
Const P_CON_COMMENT_ROW_TITLE_MIDASHI      = ""
Const P_CON_COMMENT_ROW_TITLE_MIDASHINAME  = "表示名称"
Const P_CON_COMMENT_ROW_TITLE_HYOJI        = "表示順"
Const P_CON_COMMENT_ROW_TITLE_HYOJICONTROL = "表示制御"

'コメント設定画面：列区分
Const P_CON_COMMENT_COL_KUBUN_0 = "0"      '列設定用（≠0が行設定用）
Const P_CON_COMMENT_ROW_KUBUN_0 = "0"      '行設定用（≠0が列設定用）

'コメント設定画面の：テーブルの明細表示行数
Const P_CON_COMMENT_COL_MEISAI_LINECOUNT = "3"
Const P_CON_COMMENT_ROW_MEISAI_LINECOUNT = "6"

'コメント設定画面の：列設定テーブル、業設定テーブルのPrefix
Const P_CON_COMMENT_COL_PREFIX = "Col"
Const P_CON_COMMENT_ROW_PREFIX = "Row"

'コメント設定画面のエラーメッセージ
Const P_CON_COMMENT_MSG_ROWCHECK_MISSING = "列項目を設定してください"
Const P_CON_COMMENT_MSG_COLCHECK_MISSING = "行項目を設定してください"

'****************************************************
'****実績グループ表示設定画面（実績グループ画面）****
'****************************************************
'実績グループ画面のカテゴリ選択個所のタイトル文言
Const P_CON_ACHIEVEMENTS_TITLE_CATEGORY     = "実績グループ"

'実績グループ画面の明細見出しのタイトル文言
Const P_CON_ACHIEVEMENTS_TITLE_ITEM         = "実績項目"
Const P_CON_ACHIEVEMENTS_TITLE_DISPLAY_NAME = "表示名称"
Const P_CON_ACHIEVEMENTS_TITLE_POTISION     = "表示位置"
Const P_CON_ACHIEVEMENTS_TITLE_LINK         = "リンク先"

'実績グループ画面で使用するカテゴリ区分の種類（１～３）
Const P_CON_ACHIEVEMENTS_USE_CATEGORY_1     = "1"
Const P_CON_ACHIEVEMENTS_USE_CATEGORY_2     = "2"
Const P_CON_ACHIEVEMENTS_USE_CATEGORY_3     = "3"

'実績グループ画面で設定する、実績の１行表示項目数MAX
Const P_CON_ACHIEVEMENTS_MAXCOL_AT_LINE     = "6"

'実績グループ画面の表示位置MAX
Const P_CON_ACHIEVEMENTS_POSITION_MAX       = "99"

'実績グループ画面で使用する、カテゴリデータ無し時のコード
Const P_CON_RESULT_CODE_CATEGORY_NONE       = 11

'明細グループ画面で使用する、全データ登録済み（新規登録のあまりがない）状態
Const P_CON_RESULT_CODE_NO_ALL_REGISTERED   = 21

'実績グループ画面で使用する確認メッセージ
Const P_CON_CONFIRM_MESSAGE                  = "表示位置が設定されていない場合、\n対象の実績項目は登録されませんがよろしいですか？"
Const P_CON_CONFIRM_MESSAGE_CANCEL_ACHIEVE   = "編集内容は破棄されますがよろしいですか？"

'実績グループ画面用の検索モード
CONST P_CON_SEARCHMODE_DEFAULT        = "0"
CONST P_CON_SEARCHMODE_CATEGORYCHANGE = "1"
CONST P_CON_SEARCHMODE_PORTALBUTTON   = "2"

'実績グループ画面での独自エラーメッセージ（画面表示用）
CONST P_CON_MESSAGE_HEADWORD_NONE     = "先に見出し設定を行ってください。"

'****************************************************
'****明細グループ詳細設定画面（明細グループ画面）****
'****************************************************
'明細グループ設定での検索時エラーメッセージ
Const P_CON_ERROR_MESSAGE_NOCHECK            = "設定単位をどれか一つ以上選択してください"
Const P_CON_ERROR_MESSAGE_NOTENPO            = "店舗をどれか一つ以上選択してください"

'明細グループ設定での検索ラジオボタン順番、VALUE
Const P_CON_SETUP_RADIO_FINISHED            = "1"
Const P_CON_SETUP_RADIO_NOTSET              = "2"
Const P_CON_SETUP_RADIO_ALL                 = "3"

'明細グループ設定での検索ラジオボタン順番、VALUE
Const P_CON_SETUP_RADIONAME_FINISHED            = "設定済"
Const P_CON_SETUP_RADIONAME_NOTSET              = "未設定"
Const P_CON_SETUP_RADIONAME_ALL                 = "全て"

'明細グループ設定でのレコードの種類（企業、業態、店舗）
Const P_CON_DATA_KUBUN_KIGYO               = 1 '企業
Const P_CON_DATA_KUBUN_GYOTAI              = 2 '業態
Const P_CON_DATA_KUBUN_TENPO               = 3 '店舗

'明細グループの分類プルダウン・ラベルに使用する入力のラベルの名前、ID
Const P_CON_BUNRUI_COUNT = 5
Dim aparrSelectBunruiName(5)
aparrSelectBunruiName(0) = ""
aparrSelectBunruiName(1) = "ﾒﾆｭｰｸﾞﾙｰﾌﾟ"
aparrSelectBunruiName(2) = "ﾒﾆｭｰ部門"
aparrSelectBunruiName(3) = "ﾒﾆｭｰ"
aparrSelectBunruiName(4) = "入力項目"
Dim aparrSelectBunruiID(5)
aparrSelectBunruiID(0) = "0"
aparrSelectBunruiID(1) = "1"
aparrSelectBunruiID(2) = "2"
aparrSelectBunruiID(3) = "3"
aparrSelectBunruiID(4) = "4"

'明細グループの１パターンにおける表示行数（20）
Const P_CON_MAX_AT_PATTERN               = 20 '２０行を表示最大とする

'明細グループの登録時独自ステータス
Const P_CON_DUPLICATE_DAYS               = 101  '別パターンと日付が重複

'明細グループの、データ登録のパターン（新規、更新、複写）
Const P_CON_REGIST_MODE_NEW        = 1
Const P_CON_REGIST_MODE_UPD        = 2
Const P_CON_REGIST_MODE_CPY        = 3

'明細グループのメニュー検索時の検索モード（新規、更新、複写）
Const P_CON_SEARCH_MENU_MODE_BUTTON   = 0  '検索ボタン押下
Const P_CON_SEARCH_MENU_MODE_ENTER    = 1  'TextBox内でEnter押下

'明細グループの、検索時のメニューコード指定モード
Const P_CON_SEARCH_MODE_FROM      = 0  '値指定
Const P_CON_SEARCH_MODE_MULTI     = 1  '複数指定
Const P_CON_SEARCH_MODE_MATCHLEFT = 2  '前方一致
Const P_CON_SEARCH_MODE_SCOPE     = 3  '範囲指定

'明細グループの、二重レイヤでの検索時モード（業態／店舗）
Const P_CON_SEARCH_MODE_GYOTAI     = 0  '業態
Const P_CON_SEARCH_MODE_TENPO      = 1  '店舗

'明細グループ画面での変更確認メッセージ
Const P_CON_CONFIRM_MESSAGE_SELCHANGE  = "ﾒﾆｭｰｸﾞﾙｰﾌﾟ・ﾒﾆｭｰ部門・ﾒﾆｭｰは、\n変更先で選択しているｺｰﾄﾞが存在しない場合\n引き継がれませんが、よろしいですか？"
Const P_CON_CONFIRM_MESSAGE_CANCEL     = "編集内容は破棄されますがよろしいですか？"
Const P_CON_CONFIRM_MESSAGE_UPDWITHDEL = "表示項目の未入力行は削除されます。更新してもよろしいですか？"

'明細グループ画面での、全データ登録済みメッセージ
Const P_CON_INFO_MESSAGE_REGISTERED   = "登録先が存在しません。</br>全ての設定単位で登録済となっていますので、</br>更新もしくは、削除を行ってください。"



%>
