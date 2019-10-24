<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.2.25 新規作成 by 藤本
'*  更新履歴    : Rev 18.4.27  No.18_028 取引終了仕入先の買掛締データ自動作成(s-860) by 土井
'************************************************************************

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_ZAIKO

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TG_CSS '画面に合わせて'
    apstrProgramCss = "../tgf490/default.css?20150318a"
    apstrProgramJs  = "../tgf490/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "在庫締・評価単価再計算処理"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 7005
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
apintTenpoKbn = G_CON_TENPO_KBN_ALL

'【処理モード】
Const P_CON_SHORI_MODE_ZAIKOSHIME      = 0    '在庫締画面
Const P_CON_SHORI_MODE_TANKA_ARAIGAE   = 1    '単価再計算画面

'【バッチ引き渡し処理モード】
Const P_CON_BATCH_PARAMETER_ZAIKOSHIME      = 2    '在庫締処理モード
Const P_CON_BATCH_PARAMETER_TANKA_ARAIGAE   = 1    '単価再計算モード


'【区分値】
	'締処理ステータス値
Const P_CON_SHIME_STATUS_PROCESSING = 1   '締実行中
Const P_CON_SHIME_STATUS_SUCCESS    = 2   '締成功
Const P_CON_SHIME_STATUS_FAILUED    = 9   '締失敗

	'締実行可否(赤文字メッセージの表示のために使用)
Const P_CON_SHIME_NOT_EXECUTE = 5			'～年～月度の締処理は実行出来ません

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'バッチ終了制御(タイムアウト:秒単位指定)
Const P_CON_BATCH_PROCESS_TIMEOUT = 3600
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+1)

'【実行EXE名称】
Const P_CON_EXECUTE_NAME    = "tgp490.exe"

'【配列 カラム インデックス】
	'★G_在庫締管理F(前回実行結果の詳細)
Const P_CON_COL_ZAIKO_CONTROL_SHIMENENGETU    = 0
Const P_CON_COL_ZAIKO_CONTROL_SHORI_STATUS    = 1
Const P_CON_COL_ZAIKO_CONTROL_SHORI_MSG       = 2
Const P_CON_COL_ZAIKO_CONTROL_SHORI_KAISHIBI  = 3
Const P_CON_COL_ZAIKO_CONTROL_SHORI_SYURYOBI  = 4
Const P_CON_COL_ZAIKO_CONTROL_GAMEN_SENNI_KBN = 5

	'★L_在庫締結果ｴﾗｰ詳細(前回実行結果エラーの詳細)
Const P_CON_COL_SHIME_ERR_DETAIL_MSG    = 0

'【URLパス】
Const P_CON_URL_TKF110 = "/food/kaikake/tkf110"
Const P_CON_URL_TGK480 = "../../tg/tgf480/default.asp"




%>
