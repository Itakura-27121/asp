<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.3.13 新規作成 by 原田
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True

'  デバッグ情報コレクション
Dim apDebugInformation

'【セッションID】
'Ajax呼出時に設定
Dim apstrSessionID

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【タイトル】
Const P_CON_TITLE_BROWSER = "店舗営業所設定マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13029
Const P_CON_SUB_TITLE_NO_SIIRE = 0
Const P_CON_SUB_TITLE_NO_HONBU = 1
Dim apstrSubTitle

'【項目説明】
'不要


'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("wk_ComType"))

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

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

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
Const P_CON_SHORI_MODE_SIIRE = 1	'店舗営業所設定画面
Const P_CON_SHORI_MODE_HONBU = 2    '店舗仕入先営業所設定画面 

'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー
Const P_CON_MEISAI_KENSAKU_EIGYOSHO_NONE = 4  '営業所なし

Const P_CON_MEISAI_UPDATE_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_UPDATE_ERROR   = 3	'処理エラー

Const P_CON_SETTEI_NASI     = 1 '未設定
Const P_CON_SETTEI_ZUMI     = 2 '設定済
Const P_CON_SETTEI_EIGYOU   = 3 '設定済（他営業所）
Const P_CON_SETTEI_ALL      = 4 '全て
Const P_CON_SETTEI_DEFAULT  = 4 'デフォルト値

Const P_CON_MEISAI_TENPO_CD             = 0 '店舗CD
Const P_CON_MEISAI_TENPO_NM             = 1 '店舗名称
Const P_CON_MEISAI_EIGYOUSYO_CD         = 2 '営業所CD
Const P_CON_MEISAI_EIGYOUSYO_NM         = 3 '営業所略称
Const P_CON_MEISAI_EIGYOUSYO_CD_AFTER   = 4 '更新後営業所CD
Const P_CON_MEISAI_EIGYOUSYO_NM_AFTER   = 5 '更新後営業所略称
Const P_CON_MEISAI_TORIHIKI             = 6 '取引設定有無
Const P_CON_MEISAI_MIKAKUTEI            = 7 '未確定伝票有無
Const P_CON_MEISAI_KOUSIN               = 8 '更新区分

'店舗コード（検索範囲）
Const P_CON_TENPORANGE_VALUE        = 1    '値指定
Const P_CON_TENPORANGE_MULTI        = 2    '複数指定
Const P_CON_TENPORANGE_FRONTMATCH   = 3    '前方一致
Const P_CON_TENPORANGE_FANGE        = 4    '範囲指定
Const P_CON_TENPORANGE_DEFAULT      = 1    'デフォルト値

Const P_CON_MAX_JYOKEN_MULTI = 500  '複数指定最大値

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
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
Const P_CON_IMG_STEP = "../tmf460/images/step.gif"			'ステップ画像
%>
