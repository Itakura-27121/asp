<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14. 9. 9 商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）

'※===================================================================※
'  Rev 16.1.7_メモ
'  デバッグフラグをTrueにするとデータ更新時に[vbs_order.asp]の[cfCheckShimeZumi]
'  でSQLが作成されないためエラーとなる。
' （ProgramIDが"THF170_DebugMode"となるため）
'  今回は保守対応のため修正していないが、vbs_order用のクラス作成部分を
'  Call apObjVbs_Order.SetRequiredItem(SESSION("PROCID"),apblnConst_DebugMode)
'  とする必要あり。
'
'  ※対応完了次第このメモを消す※
'※===================================================================※


Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "マルチ発注入力"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 8008
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("divKomokuTekiyo", 1)				'摘要
Call apDescriptionIdList.Add("divKomokuSyokuzaiName", 1)		'食材名【規格】
Call apDescriptionIdList.Add("divKomokuNouhinDay", 1)			'納品日
Call apDescriptionIdList.Add("divKomokuHaisouPattern", 1)		'配送パターン
Call apDescriptionIdList.Add("divKomokuHacchuRyou", 1)			'発注量
Call apDescriptionIdList.Add("divKomokuHacchuSimeSumi", 1)		'発注締済量
Call apDescriptionIdList.Add("divKomokuHacchuTani", 1)			'発注単位
Call apDescriptionIdList.Add("divKomokuNyuusuu", 1)				'入数
Call apDescriptionIdList.Add("divKomokuHacchuTanka", 1)			'発注単価
Call apDescriptionIdList.Add("divKomokuMoney", 1)				'金額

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

'【店舗FC区分】
Dim apintTenpoFcKubun

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【ログオン店舗CD】
Dim aplngLogonTempoCd
aplngLogonTempoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

'【ログオン店舗名】
Dim aplngLogonTempoName
aplngLogonTempoName	= Trim(Session("wk_BrcName"))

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

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 500
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = Year(Now)
P_CON_MAX_YEAR = (Year(Now)+1)

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100


'独自に追加した項目
Const P_CON_DEFAULT_ERRCD_M_HATCHUCONTROL_NODATA       =  1  'M_発注ｺﾝﾄﾛｰﾙデータ無し
Const P_CON_DEFAULT_ERRCD_TENPO_SELECT_NODATA          =  2  '店舗セレクトデータなし
Const P_CON_DEFAULT_ERRCD_KAMOKU_SELECT__NODATA        =  3  '科目セレクトデータなし
Const P_CON_DEFAULT_ERRCD_HATCHUBUNRUI_SELECT_NODATA   =  4  '発注分類セレクトデータ無し
Const P_CON_DEFAULT_ERRCD_SHIIRESAKI_SELECT_NODATA     =  5  '仕入先セレクトデータ無し
Const P_CON_DEFAULT_ERRCD_DAIBUNRUI_SELECT_NODATA      =  6  '大分類セレクトデータ無し
Const P_CON_DEFAULT_ERRCD_HYOJIJUN_SELECT_NODATA       =  7  '表示順セレクトデータ無し
Const P_CON_DEFAULT_ERRCD_M_KIGYO_NODATA               =  8  '企業マスタデータ無し
Const P_CON_DEFAULT_ERRCD_USE_SOFT_MERIT               =  9  'ログイン企業のM_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用区分が1の場合、マルチ発注入力は使用できない
Const P_CON_DEFAULT_ERRCD_SQLERROR                     = 99  'SQLエラー

'【処理モード】
Const P_CON_SHORI_MODE_SEARCH	                =  1 '検索
Const P_CON_SHORI_MODE_SEARCH_ENTERD            =  2 '発注入力済検索
Const P_CON_SHORI_MODE_PAGE_MOVE                =  3 'ページ遷移(検索)
Const P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD  =  4 'ページ遷移(発注入力済検索)
Const P_CON_SHORI_MODE_UPDATE                   =  5 '更新
Const P_CON_SHORI_MODE_SHOKUZAI_HYOJI           =  6 '食材レイヤ表示
Const P_CON_SHORI_MODE_TEKIYO_UPDATE            =  7 '摘要更新
Const P_CON_SHORI_MODE_UPDATE_WORK_HATCHURYO    =  8 '発注量・金額ワーク更新

'【AJAX処理結果(meisai_ajax.aspの結果)】
Const P_CON_AJAX_RESULT_SUCCESS                             =  1    '処理成功
Const P_CON_AJAX_RESULT_SEARCH_HATCHUSOTEIBI_PAST           =  2	'発注想定日が過ぎた
Const P_CON_AJAX_RESULT_SEARCH_MNT_HATCHUHYOJIKOMOKU_NODATA =  3	'発注表示項目データ無し
Const P_CON_AJAX_RESULT_SEARCH_NODATA                       =  4    'データ無し
Const P_CON_AJAX_RESULT_SEARCH_MAX_COUNT_OVER               =  5    '最大表示件数オーバー
Const P_CON_AJAX_RESULT_UPDATE_NODATA                       =  6    '更新対象データ無し
Const P_CON_AJAX_RESULT_UPDATE_DATE_PAST                    =  7    '更新時日付跨ぎ
Const P_CON_AJAX_RESULT_WAKETABLE_UPDATE		            =  8   'ワークテーブル更新成功
Const P_CON_AJAX_RESULT_BUMON_HACCHUBUNRUI_NONE             =  11   '部門-発注分類 設定無し

Const P_CON_AJAX_RESULT_ERROR                               = 99    '処理エラー

'【発注条件：日付指定】
Const P_CON_NOUHINBI_SHITEI            =  0  '納品日
Const P_CON_HACCHUBI_SHITEI 		   =  1  '発注日
Const P_CON_TYOKKINNOUHINBI_SHITEI     =  2  '直近納品日

'【摘要区分】
Const P_CON_TEKIYOKUBUN_SHIYOFUKA = 0   '使用不可
Const P_CON_TEKIYOKUBUN_CD        = 1   'CDのみ
Const P_CON_TEKIYOKUBUN_MONGON    = 2   '文言のみ
Const P_CON_TEKIYOKUBUN_CD_MONGON = 3   'CD+文言

'検索条件・コード指定ラジオボタン用・指定条件区分値
Const G_CON_SHITEI_METHOD_VALUE_THF170			= 0		'値指定
Const G_CON_SHITEI_METHOD_MULTIPLE_THF170		= 1		'複数指定
Const G_CON_SHITEI_METHOD_PREFIX_SEARCH_THF170 	= 2		'前方一致
Const G_CON_SHITEI_METHOD_RANGE_THF170			= 3		'範囲指定

%>
