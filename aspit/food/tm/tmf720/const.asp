<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.2.17  No.12_012 国分(受発注) 新規作成 by 吉村
'*              : Rev 17.1.10  No.16_073 国分直送システム利用部署追加対応 by 江崎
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
Const P_CON_TITLE_BROWSER = "仕入先食材マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13021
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


'【区分値】
'直倉区分
Const P_CON_CHOKU_KURA_KUBUN_CHOKUSOU			= 1		'直送
Const P_CON_CHOKU_KURA_KUBUN_KURADASHI			= 2		'倉出
Const P_CON_CHOKU_KURA_KUBUN_ALL				= 9		'全て
'指定条件
Const P_CON_SHITEI_METHOD_VALUE					= 1		'値指定
Const P_CON_SHITEI_METHOD_MULTIPLE				= 2		'複数指定
Const P_CON_SHITEI_METHOD_PREFIX_SEARCH 		= 3		'前方一致
Const P_CON_SHITEI_METHOD_RANGE					= 4		'範囲指定
'検索モード
Const P_CON_SEARCH_MODE_NEW						= 1		'新規登録時
Const P_CON_SEARCH_MODE_UPDATE					= 2		'更新時
'表示順
Const P_CON_SORT_ORDER_SHOKUZAI					= 1		'食材コード
Const P_CON_SORT_ORDER_SHIIRESAKI				= 2		'仕入先コード
Const P_CON_SORT_ORDER_STATUS					= 3		'商品情報取得結果
'登録対象区分
Const P_CON_RECORD_STATUS_REGISTERED			= 1		'食材登録済み
Const P_CON_RECORD_STATUS_NO_SHOHIN				= 2		'商品情報無し
Const P_CON_RECORD_STATUS_NO_MASTER				= 3		'マスタ無し
Const P_CON_RECORD_STATUS_OTHER_SHIIRE			= 7		'指定仕入先以外
Const P_CON_RECORD_STATUS_CHOICE_SHIIRE			= 8		'発注先仕入先未選択
Const P_CON_RECORD_STATUS_REGISTRABLE			= 9		'登録対象
Const P_CON_RECORD_STATUS_ALL					= 99	'全て（表示対象指定用）

'【発注先仕入先紐付項目区分】
Const P_CON_HACCHU_SIIRE_KUBUN_MAKER			= 0		'メーカーコード
Const P_CON_HACCHU_SIIRE_KUBUN_SIIRESAKI		= 1		'仕入先コード

'【仕入先新旧区分】
Const P_CON_SIIRE_OLD			                = 0		'旧
Const P_CON_SIIRE_NEW		                    = 1		'新

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 1000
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

'【画像パス】
%>
