<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.10.8 新規作成 by 安田
'************************************************************************

'【デバッグモードフラグ】
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True

'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "廃棄一覧"	'ブラウザのタイトルバーに表示されるタイトル

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【利用者区分(管理者も)】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrwkComType
apstrwkComType		 = Trim(Session("wk_ComType"))


'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTempoCd
aplngLogonTempoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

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
Const P_CON_SHORI_MODE_MEISAI	 = 0	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_AUTOMATIC = 1	'明細検索・表示画面表示(廃棄入力から遷移時)
Const P_CON_SHORI_MODE_SEARCH	 = 2	'明細検索・表示画面表示(在庫照会から遷移時)

'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15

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
'コマンドボタン
Const P_CON_IMG_CMD_Haiki_NYURYOKU = "../tgf440/images/cmd_haikinyuuryoku.gif"	'廃棄入力

'【明細表示Index】
Const P_CON_MEISAI_HAIKIDAY 		= 0	'廃棄日
Const P_CON_MEISAI_TEMPO_CD    		= 1	'店舗CD
Const P_CON_MEISAI_TEMPO_NAME    	= 2	'店舗名
Const P_CON_MEISAI_BUMON_CD   		= 3	'部門CD
Const P_CON_MEISAI_BUMON_NAME   	= 4	'部門名
Const P_CON_MEISAI_MENU 			= 5	'メニュー廃棄金額
Const P_CON_MEISAI_HANSEIHIN    	= 6	'半製品廃棄金額
Const P_CON_MEISAI_SYOKUZAI   		= 7	'食材廃棄金額
Const P_CON_MEISAI_GOUKEI		 	= 8	'合計

'【明細廃棄合計金額表示Index】
Const P_CON_MEISAI_MENU_GOUKEI 		= 0	'メニュー廃棄金額
Const P_CON_MEISAI_HANSEIHIN_GOUKEI = 1	'半製品廃棄金額
Const P_CON_MEISAI_SYOKUZAI_GOUKEI  = 2	'食材廃棄金額
Const P_CON_MEISAI_GOUKEI_GOUKEI	= 3	'合計

'【食材コード区分値】
Const P_CON_MEISAI_SYOKUZAI_VALUE 		= 1	'値指定
Const P_CON_MEISAI_SYOKUZAI_VALUES		= 2	'複数指定
Const P_CON_MEISAI_SYOKUZAI_FRONTMATCH	= 3	'前方一致
Const P_CON_MEISAI_SYOKUZAI_FANGE		= 4	'範囲指定

'【メニューコード区分値】
Const P_CON_MEISAI_MENU_VALUE 			= 1	'値指定
Const P_CON_MEISAI_MENU_VALUES			= 2	'複数指定
Const P_CON_MEISAI_MENU_FRONTMATCH		= 3	'前方一致
Const P_CON_MEISAI_MENU_FANGE			= 4	'範囲指定

%>
