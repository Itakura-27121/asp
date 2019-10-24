<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【タイトル】
Const P_CON_TITLE_BROWSER = "発注営業所選択マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13028
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
'不要

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION			（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI			（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO			（M_仕入先営業所設定を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION	（M_店舗仕入先選択を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI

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

Dim apstrLogonEigyosyoMei
if Session("wk_BrcCD") = 0 then
	apstrLogonEigyosyoMei = "営業所無し"
else
	apstrLogonEigyosyoMei = Session("wk_BrcName")
end if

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
Const P_CON_SHORI_MODE_MEISAI	 							= 1	'検索画面表示
Const P_CON_SHORI_MODE_SEARCH	 							= 2	'明細画面表示
Const P_CON_SHORI_MODE_PAGE_MOVE         					= 3 'ページ遷移
Const P_CON_SHORI_MODE_UPDATE								= 4 '更新実行


'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS      			= 1		'処理成功
Const P_CON_MEISAI_KENSAKU_NONE         			= 2		'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR        			= 3		'処理エラー
Const P_CON_MEISAI_UPDATE_DATA_NONE   				= 4		'アップデートデータ無し
Const P_CON_TENPO_EIGYOSYO_RELATION_DATA_NONE   	= 5		'店舗-営業所関連データ無し
Const P_CON_EIGYOSYO_EIGYOSYO_RELATION_DATA_NONE   	= 6		'営業所-営業所関連データ無し
Const P_CON_MEISAI_OTHER_UPDATE_ERROR   			= 10	'他ユーザ更新エラー
Const P_CON_DEFAULT_ERRCD_SQLERROR 					= 99  	'SQLエラー

'取引設定(検索条件)
Const P_CON_HACHUSAKI_EIGYOSYO_SENTAKU_ALL      = 0	'全て
Const P_CON_HACHUSAKI_EIGYOSYO_SENTAKU_EXISTS   = 1	'有り
Const P_CON_HACHUSAKI_EIGYOSYO_SENTAKU_NONE     = 2	'無し

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 20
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

'検索区分(コード)
Const P_CON_SEARCH_KUBUN_CODE_SINGLE  = 0	'値指定
Const P_CON_SEARCH_KUBUN_CODE_MULTI   = 1	'複数指定
Const P_CON_SEARCH_KUBUN_CODE_FORWARD = 2	'前方一致
Const P_CON_SEARCH_KUBUN_CODE_RANGE   = 3	'範囲指定

'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 1000

'【画像パス】
Const P_CON_IMG_BTN_SENTAKU           = "../tmf710/images/sentaku.gif"				'選択
Const P_CON_IMG_BTN_SENTAKU_ON        = "../tmf710/images/sentaku_on.gif"			'選択on
Const P_CON_IMG_BTN_KAIJO             = "../tmf710/images/kaijo.gif"				'解除
Const P_CON_IMG_BTN_KAIJO_ON          = "../tmf710/images/kaijo_on.gif"				'解除on
Const P_CON_IMG_YAJIRUSHI             = "../tmf710/images/yajirushi.gif"			'矢印(発注ルート部)

CONST P_CON_INS_UPD_DEL = 1						'登録・更新・削除

%>
