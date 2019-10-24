<!-- const.asp -->
<%
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数宣言
'*  備考        :
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'************************************************************************
Response.Charset = "Shift_JIS"

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False


'【ポータルシステムID(仕入)】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【ログ出力用名称】
Dim apstrLogName

'【タイトル】
Const P_CON_TITLE_BROWSER = "科目変換設定マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Const P_CON_TITLE_LAYER   = "科目変換設定"			'レイヤーのタイトルバーに表示されるタイトル


'【処理モード】
Const P_CON_SHORI_MODE_MEISAI = 1	'明細検索・表示画面表示


'【区分値】
'表示順
Const P_CON_MEISAI_NONE_HENKAN  = 1	'部門、店舗、大分類、中分類
Const P_CON_MEISAI_ADD_HENKAN   = 2	'変換前科目、部門、店舗、大分類、中分類

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000

'【「選択無し」の値】
Const P_CON_NO_SELECT = 99999			'コードの最大値(4桁＋1桁)

'【エラー定数】
Const P_CON_NO_EXIST_KIGYO      = 1		'企業
Const P_CON_NO_EXIST_TENPO      = 2		'店舗
Const P_CON_NO_EXIST_BUMON      = 3		'部門
Const P_CON_NO_EXIST_DAIBUNRUI  = 4		'大分類
Const P_CON_NO_EXIST_CHUBUNRUI  = 5		'中分類
Const P_CON_NO_EXIST_KAMOKU     = 6		'科目
Const P_CON_INSERT_ERROR        = 7		'既に登録されている
Const P_CON_UPDATE_ERROR        = 8		'未登録

'【明細列】
Const P_CON_COL_TENPO_CD        = 0		'店舗CD
Const P_CON_COL_TENPO_NAME      = 1		'店舗名
Const P_CON_COL_BUMON_CD        = 2		'部門CD
Const P_CON_COL_BUMON_NAME      = 3		'部門名
Const P_CON_COL_DAIBUNRUI_CD    = 4		'大分類CD
Const P_CON_COL_DAIBUNRUI_NAME  = 5		'大分類名
Const P_CON_COL_CHUBUNRUI_CD    = 6		'中分類CD
Const P_CON_COL_CHUBUNRUI_NAME  = 7		'中分類名
Const P_CON_COL_KAMOKU1_CD      = 8		'変換前科目CD
Const P_CON_COL_KAMOKU1_NAME    = 9		'変換前科目名
Const P_CON_COL_KAMOKU2_CD      = 10	'変換後科目CD
Const P_CON_COL_KAMOKU2_NAME    = 11	'変換後科目名

'【明細列(レイヤー：更新時)】
Const P_CON_COL_LAYER_TENPO_CD        = 0		'店舗CD
Const P_CON_COL_LAYER_TENPO_NAME      = 1		'店舗名
Const P_CON_COL_LAYER_BUMON_CD        = 2		'部門CD
Const P_CON_COL_LAYER_BUMON_NAME      = 3		'部門名
Const P_CON_COL_LAYER_DAIBUNRUI_CD    = 4		'大分類CD
Const P_CON_COL_LAYER_DAIBUNRUI_NAME  = 5		'大分類名
Const P_CON_COL_LAYER_CHUBUNRUI_CD    = 6		'中分類CD
Const P_CON_COL_LAYER_CHUBUNRUI_NAME  = 7		'中分類名
Const P_CON_COL_LAYER_KAMOKU_CD       = 8		'変換前科目CD

'【店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)】
Const P_CON_TENPOKBN    = 9				'全て
'【FC区分(0:通常、1:ｼﾞｰ企業本部、2:ｻﾞｰ企業本部、3:SVR)】
Const P_CON_FCKBN       = 0				'通常

'【レイヤーモード(1:登録、2:更新、3:削除)】
Const P_CON_LAYER_MODE_INSERT       = 1				'登録
Const P_CON_LAYER_MODE_UPDATE       = 2				'更新
Const P_CON_LAYER_MODE_DELETE       = 3				'削除

'【登録時のメッセージ】
Const P_CON_INSERT_ERR_MSG = "店舗「{0}」、大分類「{1}」、中分類「{2}」、科目「{3}」は登録済みです。"

'【L_ログ引数】
Const P_CON_INS_UPD_DEL = 1

%>
