<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14. 1.22 新規作成 by 田坂
'*              : Rev 14. 9. 9 商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'*              : Rev 16.2.8   検索処理時のレスポンス対応_3 by 森川
'*              : Rev 16.9.7   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'*              : Rev 16.11.25 発注分類セレクトの初期値指定処理を修正 by 吉村
'*              :              数値入力用InputNumber導入（タブレット・スマートフォン） by 吉村
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施 by 吉村
'*              : Rev 20.1.20  No.19_035 ios12,android9対応(s-978) by 川村
'*              : Rev 22.2.1   No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21&23 by 吉村
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "thf110"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_ORDER                  'ポータルシステムID
    apSpec.strTitleBrowser   = "週間発注入力"                       'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TH_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../thf110/program.css?Rev=22.2.1"   'プログラム固有CSS'
    apSpec.strProgramJs      = ""                                   'プログラム固有JS'


'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【タイトル】
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 8006
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))                '※非ajaxではセッションチェック後に再設定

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
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)                '※非ajaxではセッションチェック後に再設定

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))                '※非ajaxではセッションチェック後に再設定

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
Const P_CON_SHORI_MODE_SEARCH	                =  1 '検索
Const P_CON_SHORI_MODE_SEARCH_ENTERD            =  2 '発注入力済検索
Const P_CON_SHORI_MODE_PAGE_MOVE                =  3 'ページ遷移(検索)
Const P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD  =  4 'ページ遷移(発注入力済検索)
Const P_CON_SHORI_MODE_UPDATE                   =  5 '更新
Const P_CON_SHORI_MODE_SHOKUZAI_HYOJI           =  6 '食材レイヤ表示
Const P_CON_SHORI_MODE_TEKIYO_UPDATE            =  7 '摘要更新
Const P_CON_SHORI_MODE_ORDERBOOK_HYOJI          =  8 'オーダーブック追加レイヤ表示
Const P_CON_SHORI_MODE_ORDERBOOK_INSERT         =  9 'オーダーブック追加
Const P_CON_SHORI_MODE_ORDERBOOK_DELETE         = 10 'オーダーブック削除
Const P_CON_SHORI_MODE_TRANSITION_THF010        = 11 '発注条件設定へ遷移(アクションログ出力用)
Const P_CON_SHORI_MODE_ORDERBOOK_SETTING        = 13 'オーダーブック設定(アクションログ出力用)
Const P_CON_SHORI_MODE_GET_HEADER_DATE_PART     = 14 'ヘッダ部日付取得(タブレット・スマホ)
Const P_CON_SHORI_MODE_UPDATE_WORK_HATCHURYO    = 15 'ワーク更新(発注量)

'【AJAX処理結果(meisai_ajax.aspの結果)】
Const P_CON_AJAX_RESULT_SUCCESS                             =  1    '処理成功
Const P_CON_AJAX_RESULT_SEARCH_HATCHUSOTEIBI_PAST           =  2	'発注想定日が過ぎた
Const P_CON_AJAX_RESULT_SEARCH_MNT_HATCHUHYOJIKOMOKU_NODATA =  3	'発注表示項目データ無し
Const P_CON_AJAX_RESULT_SEARCH_NODATA                       =  4    'データ無し
Const P_CON_AJAX_RESULT_SEARCH_MAX_COUNT_OVER               =  5    '最大表示件数オーバー
Const P_CON_AJAX_RESULT_UPDATE_NODATA                       =  6    '更新対象データ無し
Const P_CON_AJAX_RESULT_UPDATE_DATE_PAST                    =  7    '更新時日付跨ぎ
Const P_CON_AJAX_RESULT_ORDERBOOK_INSERT_FAILED             =  8    'オーダーブック追加失敗
Const P_CON_AJAX_RESULT_ORDERBOOK_DELETE_FAILED             =  9    'オーダーブック削除失敗
Const P_CON_AJAX_RESULT_SEARCH_PARAMETER_SHORTNESS          =  10   'パラメータ不足
Const P_CON_AJAX_RESULT_BUMON_HACCHUBUNRUI_NONE             =  11   '部門-発注分類 設定無し

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100


'ここからthf110独自に追加した項目
Const P_CON_DEFAULT_ERRCD_M_HATCHUCONTROL_NODATA            =  1  'M_発注ｺﾝﾄﾛｰﾙデータ無し
Const P_CON_DEFAULT_ERRCD_MNT_HATCHUNYURYOKUHYOJIJUN_NODATA =  2  'MNT_発注入力表示順データ無し
Const P_CON_DEFAULT_ERRCD_HATCHUBUNRUI_SELECT_NODATA        =  4  '発注分類セレクトデータ無し
Const P_CON_DEFAULT_ERRCD_SHIIRESAKI_SELECT_NODATA          =  5  '仕入先セレクトデータ無し
Const P_CON_DEFAULT_ERRCD_DAIBUNRUI_SELECT_NODATA           =  6  '大分類セレクトデータ無し
Const P_CON_DEFAULT_ERRCD_USE_SOFT_MERIT                    =  7  'ログイン企業のM_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用区分が1の場合、週間発注入力は使用できない
Const P_CON_DEFAULT_ERRCD_PARAMETER_SHORTNESS               =  10 'パラメータ不足
Const P_CON_DEFAULT_ERRCD_SQLERROR                          = 99  'SQLエラー

'【最大表示件数デフォルト値】'M_発注表示件数にデータが無い場合の予備
Const P_CON_MAX_DISPLAY_COUNT = 10000

'【検索条件食材コードマルチの最大入力件数】
Const P_CON_MAX_JYOKEN_MULTI = 500

'【ワークテーブル登録SQLの実行件数】
'※Rev 16.2.8 検索処理のレスポンス対応_3
'（複数件ずつまとめてINSERTすることで、SQL発行回数を減らしレスポンスUPを図る）
Const P_CON_MAX_INSERT_SQL_COUNT = 30

'【摘要区分】
Const P_CON_TEKIYOKUBUN_SHIYOFUKA = 0   '使用不可
Const P_CON_TEKIYOKUBUN_CD        = 1   'CDのみ
Const P_CON_TEKIYOKUBUN_MONGON    = 2   '文言のみ
Const P_CON_TEKIYOKUBUN_CD_MONGON = 3   'CD+文言

'【OB設定区分】
Const P_CON_OBSETTEI_HIDE    = 0    '非表示
Const P_CON_OBSETTEI_ADD     = 1    '追加
Const P_CON_OBSETTEI_DELETE  = 2    '削除
Const P_CON_OBSETTEI_SETTING = 3    '設定

'【OB設定区分】
Const P_CON_HYOJIJOKEN_SHUKAN   = 0    '週間発注入力
Const P_CON_HYOJIJOKEN_KAKUTEI  = 1    '確定入力

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("divKomokuOBSettei", 1)			'OB設定
Call apDescriptionIdList.Add("divKomokuTekiyo", 1)				'摘要
Call apDescriptionIdList.Add("divKomokuSyokuzaiCD", 1)			'食材コード
Call apDescriptionIdList.Add("divKomokuSyokuzaiName", 1)		'食材名【規格】
Call apDescriptionIdList.Add("divKomokuNouhinDay", 1)			'納品日
Call apDescriptionIdList.Add("divKomokuHaisouPattern", 1)		'配送パターン
Call apDescriptionIdList.Add("divKomokuHacchuRyou", 1)			'発注量
Call apDescriptionIdList.Add("divKomokuHacchuSimeSumi", 1)		'発注締済量
Call apDescriptionIdList.Add("divKomokuGoukeiHacchu", 1)		'合計発注量
Call apDescriptionIdList.Add("divKomokuHacchuTani", 1)			'発注単位
Call apDescriptionIdList.Add("divKomokuNyuusuu", 1)				'入数
Call apDescriptionIdList.Add("divKomokuTanka", 1)				'単価
Call apDescriptionIdList.Add("divKomokuHacchuTanka", 1)			'発注単価
Call apDescriptionIdList.Add("divKomokuMoney", 1)				'金額
Call apDescriptionIdList.Add("divKomokuZensyuResult", 1)		'前週実績
Call apDescriptionIdList.Add("divKomokuZenkaiHacchuDay", 1)		'前回発注日
Call apDescriptionIdList.Add("divKomokuZenkaiJisseki", 1)		'前回実績
Call apDescriptionIdList.Add("divKomokuShiiresakiName", 1)		'仕入先名
Call apDescriptionIdList.Add("divKomokuDaibunruiName", 1)		'大分類名
Call apDescriptionIdList.Add("divKomokuChubunruiName", 1)		'中分類名
Call apDescriptionIdList.Add("divKomokuTani", 1)				'単位
Call apDescriptionIdList.Add("divKomokuKitenDay_Zenzitu", 1)	'基点日前日
Call apDescriptionIdList.Add("divKomokuKiten_1Week", 1)			'基点日を含む1週間
Call apDescriptionIdList.Add("divKomokuTankaTani", 1)			'単価単位

Call apDescriptionIdList.Add("spanKomokuHyojiJoken_THF110", 1)  '表示条件
%>
