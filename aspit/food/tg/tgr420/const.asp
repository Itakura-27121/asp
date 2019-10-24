<!-- const.asp -->
<%
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数宣言
'*  備考        :
'*  更新履歴    : Rev 13.7.4 新規作成 by 佐藤
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'*              : Rev 14.10.20 ログインユーザーがアメイズの場合、月別総平均単価の計算方法をアメイズ仕様に変更 by 佐藤
'************************************************************************
Response.Charset = "Shift_JIS"

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True


'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_ZAIKO


'【タイトル】
Const P_CON_TITLE_BROWSER = "棚卸分析比較表"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle
	apstrTitle = P_CON_TITLE_BROWSER	'単一画面の為

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 99999
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle
	apstrSubTitle = ""	'サブタイトルなし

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

Const P_CON_KIGYOCD_AMAZE = 6342502  'アメイズの企業CD


'【処理モード】
Const P_CON_SHORI_MODE_MEISAI = 1	'明細検索・表示画面表示


'【区分値】
'対象期間
Const P_CON_KIKAN_GATSUDO		= 0	'月度
Const P_CON_KIKAN_DATE_RANGE	= 1	'日付範囲
'表示順
Const P_CON_ORDER_SHOKUZAI_CODE	= 0	'食材コード(昇順)
Const P_CON_ORDER_USE_KINGAKU	= 1	'使用量(金額降順)
Const P_CON_ORDER_KAITENSU		= 2	'回転数(降順)


'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000

Const P_CON_TENPO_ALL = "9"


'【画像パス】

'【明細のテーブル幅】
Const P_CON_MEISAI_TABLE_WIDTH = "1100px"

'【明細の列INDEX】
Const P_CON_COL_DAIBUNRUI_CD		= 0		'大分類CD
Const P_CON_COL_DAIBUNRUI_NM		= 1		'大分類名称
Const P_CON_COL_CHUBUNRUI_CD		= 2		'中分類CD
Const P_CON_COL_CHUBUNRUI_NM		= 3		'中分類名称
Const P_CON_COL_SHOKUZAI_CD			= 4		'企業食材CD
Const P_CON_COL_SHOKUZAI_NM			= 5		'企業食材名称
Const P_CON_COL_TANI				= 6		'単位名称
Const P_CON_COL_ZENKAI_TANKA		= 7		'前回単価
Const P_CON_COL_KONKAI_TANKA		= 8		'今回単価
Const P_CON_COL_ZENKAI_SURYO		= 9		'前回棚卸数
Const P_CON_COL_ZENKAI_KINGAKU		= 10	'前回棚卸金額
Const P_CON_COL_TAISHO_SURYO		= 11	'対象期間入荷
Const P_CON_COL_TAISHO_KINGAKU		= 12	'対象期間入荷金額
Const P_CON_COL_KONKAI_SURYO		= 13	'今回棚卸数
Const P_CON_COL_KONKAI_KINGAKU		= 14	'今回棚卸金額
Const P_CON_COL_JISSAI_SURYO		= 15	'実際使用量
Const P_CON_COL_KJISSAI_KINGAKU		= 16	'実際使用金額
Const P_CON_COL_KAITENSU			= 17	'回転数
Const P_CON_COL_JISSEKI				= 18	'実績
Const P_CON_COL_CHUBUNRUI_FLG		= 19	'中分類計フラグ
Const P_CON_COL_DAIBUNRUI_FLG		= 20	'大分類計フラグ
Const P_CON_COL_GOKEI_FLG			= 21	'合計フラグ
Const P_CON_COL_TAISHOKIKAN			= 22	'対象期間
Const P_CON_COL_ZENKAI_TANAOROSHIBI	= 23	'前回棚卸日
Const P_CON_COL_KONKAI_TANAOROSHIBI	= 24	'今回棚卸日
Const P_CON_COL_ZAIKO_SHIME			= 25	'在庫締表示
Const P_CON_COL_ZENTANA_IS_BLANK	= 26	'前回棚卸未入力
Const P_CON_COL_KONTANA_IS_BLANK	= 27	'今回棚卸未入力

'【食材コード複数指定時最大数】
Const P_CON_MAX_JYOKEN_MULTI = 500


%>
