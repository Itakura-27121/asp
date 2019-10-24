<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'*              : Rev 16.11.7  [No.16_054] 仕入アップロード機能強化対応 在庫ｺﾝﾄﾛｰﾙﾏｽﾀの存在ﾁｪｯｸ⇒締年月ﾁｪｯｸに変更 by 江崎
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TS_CSS '画面に合わせて'
    apstrProgramCss = "../tsf280/default.css?20160404a"
    apstrProgramJs  = "../tsf280/default.js?20160404a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "仕入ファイルアップロード"  'ブラウザのタイトルバーに表示されるタイトル
Const P_CON_TITLE_PATTERN = "仕入ファイルアップロードパターン設定"
Const P_CON_TITLE_CONVERT = "仕入ファイルアップロード変換表設定"

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 18009
Const P_CON_SUB_TITLE_BROWSER = 0
Const P_CON_SUB_TITLE_PATTERN = 1
Const P_CON_SUB_TITLE_CONVERT = 2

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
Const P_CON_SHORI_MODE_KENSAKU  = 1     '検索画面
Const P_CON_SHORI_MODE_PATTERN  = 2	    'パターン設定
Const P_CON_SHORI_MODE_CONVERT  = 3     '変換表設定

Const P_CON_SHORI_TYPE_UPDATE   = 1     '更新モード
Const P_CON_SHORI_TYPE_DELETE   = 2     '削除モード


'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_KAMOKU_MASTER_NONE          = 103       '科目マスタが登録されていません。
Const P_CON_RESULT_CODE_ZAIKO_SIME_NONE             = 104       '在庫基本マスタの締年月が設定されていません。
Const P_CON_RESULT_CODE_KIGYO_SHIIRESAKI_MASTER_NONE= 105       '企業仕入先マスタが登録されていません。

'【区分値】
'ダウンロード区分
Const P_CON_DOWNLOAD_FILE_BACKUP    = 1 'バックアップファイルダウンロード
Const P_CON_DOWNLOAD_FILE_RESULT    = 2 '更新結果ファイルダウンロード

Const P_CON_KBN_PATTEN_KUGIRI_MOJI_DEFAULT  = 1 '列区切り文字標準ﾊﾟﾀｰﾝ
Const P_CON_KBN_PATTEN_HEADER_DEFAULT       = 1 'ﾍｯﾀﾞ出力有無標準ﾊﾟﾀｰﾝ

Const P_CON_KBN_FORMAT_TYPE_DATE    = 8 'フォーマット形式区分

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA


%>
