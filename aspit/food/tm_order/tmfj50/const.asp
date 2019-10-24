<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【タイトル】
Const P_CON_TITLE_BROWSER = "プロトタイプ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 99999
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
Call apDescriptionIdList.Add("PrototypeCode", 1)
Call apDescriptionIdList.Add("PrototypeName", 1)
Call apDescriptionIdList.Add("PrototypeCodeSecond", 1)
Call apDescriptionIdList.Add("PrototypeNameSecond", 1)

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION							（[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI							（[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO							（[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION					（[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	（[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim apintLogonEigyoshoCd
apintLogonEigyoshoCd	= cfTryCInt(Trim(Session("wk_BrcCd")), 0)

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
Const P_CON_SHORI_MODE_MEISAI	 = 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_PATTERN	 = 2	'パターン設定
Const P_CON_SHORI_MODE_SAMPLE	 = 3	'共通部品使用サンプル画面
Const P_CON_SHORI_MODE_SAMPLE_2	 = 4	'共通部品使用サンプル画面2
Const P_CON_SHORI_MODE_KOKUBU	 = 5	'共通部品使用サンプル(仕入先発注用)画面


'【区分値】
'帳票種別
Const P_CON_PDF_TYPE_PREVIEW0					= "tmf730_2"	'縦の帳票(受注条件一覧)
Const P_CON_PDF_TYPE_PREVIEW1					= "tjr080"		'横の帳票(納品明細書)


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
P_CON_MAX_YEAR = (Year(Now)+2)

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
Const P_CON_IMG_CMD_PATTERN		= "../prototype/images/cmd_pattern.gif"			'パターン設定
Const P_CON_IMG_CMD_SHOHIN		= "../prototype/images/cmd_shohin.gif"			'商品検索
Const P_CON_IMG_CMD_SAMPLE		= "../prototype/images/cmd_sample.gif"			'サンプル
Const P_CON_IMG_CMD_KOKUBU		= "../../common_t/images/portal/ico_sm_sf2.gif"	'サンプル(仕入先発注用)
Const P_CON_IMG_CMD_PREVIEW0	= "../prototype/images/cmd_Preview0.gif"		'プレビュー（縦）
Const P_CON_IMG_CMD_PREVIEW1	= "../prototype/images/cmd_Preview1.gif"		'プレビュー（縦）


%>
