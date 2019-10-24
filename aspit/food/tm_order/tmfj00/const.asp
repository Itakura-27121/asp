<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.8.29 新規作成 by安田
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False


'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "ロス管理対象選択"	'ブラウザのタイトルバーに表示されるタイトル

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
Const P_CON_SHORI_MODE_MEISAI = 1	'明細検索・表示画面表示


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
Const P_CON_COL_ROSUKANRI = 0		'ロス管理対象
Const P_CON_COL_DAIBUNRUI_NM = 3	'大分類名
Const P_CON_COL_SHOKUZAI_CD = 1		'食材コード
Const P_CON_COL_SHOKUZAI_NM = 2		'食材名称
Const P_CON_COL_KIKAKU = 4		    '規格
Const P_CON_COL_SHIIRESAKI = 5		'仕入先名
Const P_CON_COL_SESSIONID = 6		'SESSIONID
Const P_CON_COL_SAKUSEI_NITIJI = 7		'作成日時

'【明細の列INDEX】
Const P_CON_COL_UPDATE_KIGYOU_CD = 0		    '企業CD
Const P_CON_COL_UPDATE_KIGYOUSYOKUZAI_CD = 1	'企業食材CD
Const P_CON_COL_UPDATE_ROSUKANRI = 2			'ロス管理対象区分
Const P_CON_COL_UPDATE_HNSEIHIN = 3			    '半製品区分

Const P_CON_MAX_JYOKEN_MULTI = 500

'【L_ログ用】
CONST P_CON_INS_UPD_DEL = 1						'登録・更新・削除

'【選択なし】
CONST P_CON_NO_SELECT = 0						'大分類、中分類、仕入先
%>
