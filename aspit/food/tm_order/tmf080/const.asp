<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.9.11 新規作成 by安田
'************************************************************************

'【デバッグモードフラグ】
Dim apblnConst_DebugMode
apblnConst_DebugMode = False


'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "科目マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13005
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("Kamoku_TotalKubun", 1)
Call apDescriptionIdList.Add("Kamoku_TotalKamoku", 1)
Call apDescriptionIdList.Add("Kamoku_HyoujiGyoumuKubun", 1)
Call apDescriptionIdList.Add("Kamoku_KeihiKubun", 1)
Call apDescriptionIdList.Add("Kamoku_YosanKubun", 1)
Call apDescriptionIdList.Add("Kamoku_Hiritu", 1)
Call apDescriptionIdList.Add("Kamoku_KanrihiKubun", 1)
Call apDescriptionIdList.Add("Kamoku_GyoNumber", 1)


'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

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
Const P_CON_SHORI_MODE_MEISAI = 1		'明細検索・表示画面表示


'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー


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

'【明細の列INDEX】
Const P_CON_COL_KAMOKU_CD = 0			'科目CD
Const P_CON_COL_KAMOKU_Nm = 1			'科目名称
Const P_CON_COL_JUNBAN = 2				'順番1
Const P_CON_COL_SYUKEI_KAMOKU = 3		'集計科目
Const P_CON_COL_KAI_KAMOKU = 4			'下位科目

'【レイヤーの列INDEX】
Const P_CON_COL_KAMOKU_Nm_L = 0			'科目名称
Const P_CON_COL_SYUKEI_KUBUN_L = 1		'集計区分
Const P_CON_COL_SYUKEI_KAMOKU_CD_L = 2	'集計科目CD
Const P_CON_COL_KEIHI_KUBUN_L = 3		'経費区分
Const P_CON_COL_YOSAN_KUBUN_L = 4		'予算区分
Const P_CON_COL_RIRITU_L = 5			'比率
Const P_CON_COL_JINKENHI_KUBUN_L = 6	'人権費区分
Const P_CON_COL_GYO_NO_L = 7			'行番号
Const P_CON_COL_HYOJI_KAMOKU_KUBUN_L = 8'表示業務区分

'【「選択無し」の値】
Const P_CON_NO_SELECT = 99999			'コードの最大値(4桁＋1桁)

'【削除前チェック時の列INDEX】
Const P_CON_COL_KEY_KOUMOKU1 = 0		'Key項目1
Const P_CON_COL_TABLE_NAME = 1			'テーブル名
Const P_CON_COL_HYOUJI_NAME = 2			'表示名称

'【エラー定数】
Const P_CON_ERR_TOUROKU = 0
Const P_CON_ERR_KOUSIN_SAKUJO = 1
Const P_CON_ERR_SYUKEIKAMOKU = 2
Const P_CON_ERR_SAKUJO_JOKEN = 3

'【L_ログ用】
CONST P_CON_INS_UPD_DEL = 1						'登録・更新・削除

%>
