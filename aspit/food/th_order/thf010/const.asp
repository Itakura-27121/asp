<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.11.13 新規作成 by安田
'*              : Rev 16.9.13   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'*              : Rev 24.7.18  V2A9-856 iOS17・Android13対応（s-1248） by 高柳
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "thf010"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_ORDER                  'ポータルシステムID
    apSpec.strTitleBrowser   = "発注条件設定"                       'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TH_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../thf010/program.css?Rev=24.7.18"              'プログラム固有CSS'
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
Const P_CON_SUB_TITLE_ID = 8001
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("HacchuOrderBunrui", 1)
Call apDescriptionIdList.Add("HacchuKamokuShitei", 1)
Call apDescriptionIdList.Add("HacchuOrderSouteiDay", 1)
Call apDescriptionIdList.Add("HacchuDisplayNum", 1)
Call apDescriptionIdList.Add("HacchuChangeWeek", 1)
Call apDescriptionIdList.Add("HacchuPointWeek", 1)
Call apDescriptionIdList.Add("HacchuJidoDisplay", 1)
Call apDescriptionIdList.Add("HacchuSameWeekResult", 1)
Call apDescriptionIdList.Add("HacchuKensakuItem", 1)


'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))                '※非ajaxではセッションチェック後に再設定

'【利用者区分(管理者も)】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrwkComType
apstrwkComType		 = Trim(Session("wk_ComType"))                '※非ajaxではセッションチェック後に再設定


'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)                '※非ajaxではセッションチェック後に再設定

'【ログオン店舗CD】
Dim aplngLogonTempoCd
aplngLogonTempoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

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
Const P_CON_SHORI_MODE_MEISAI	 = 1	'明細表示

'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー

'【表示件数リスト】
Dim aparrYoubi(10)
aparrYoubi(0) = "日"
aparrYoubi(1) = "月"
aparrYoubi(2) = "火"
aparrYoubi(3) = "水"
aparrYoubi(4) = "木"
aparrYoubi(5) = "金"
aparrYoubi(6) = "土"
aparrYoubi(7) = "当日"
aparrYoubi(8) = "前日"
aparrYoubi(9) = "前々日"
aparrYoubi(10) = "翌日"


'【発注方法管理の取得】
Const P_CON_KANRI_TENPO						= 0		'店舗CD
Const P_CON_KANRI_BUMON 					= 1		'規定部門CD
Const P_CON_KANRI_ORDER_BUNRUI_SYUBETU 	 	= 2		'既定発注分類種別
Const P_CON_KANRI_ORDER_BUNRUI				= 3		'規定発注分類
Const P_CON_KANRI_ORDER_KUBUN 				= 4		'規定発注区分
Const P_CON_KANRI_SYOKI_HYOJI    			= 5		'初期表示
Const P_CON_KANRI_KITEN_YOUBI				= 6		'基点曜日
Const P_CON_KANRI_KIRIKAE_YOUBI 			= 7		'切替曜日
Const P_CON_KANRI_BUMON_KUBUN 				= 8		'部門別入力区分
Const P_CON_KANRI_HYOJI_NUM    				= 9		'既定表示順
Const P_CON_KANRI_SEARCH_ORDER_BUNRUI   	= 10	'表示検索項目_発注分類
Const P_CON_KANRI_SEARCH_SHIIRESAKI    		= 11	'表示検索項目_仕入先
Const P_CON_KANRI_SEARCH_HAISOU_PATTTERN   	= 12	'表示検索項目_配送パターン
Const P_CON_KANRI_SEARCH_SYOKUZAI_DAIBUNRUI = 13	'表示検索項目_食材大分類
Const P_CON_KANRI_SEARCH_SYOKUZAI_TYUBUNRUI = 14	'表示検索項目_食材中分類
Const P_CON_KANRI_SEARCH_SYOKUZAI_CD   		= 15	'表示検索項目_食材CD
Const P_CON_KANRI_SEARCH_SYOKUZAI_NAME 		= 16	'表示検索項目_食材名称
Const P_CON_SEIGYO_OB_SEIGYO_KBN			= 17	'OB制御区分(初期値の発注分類選択時に使用)

'【発注ｺﾝﾄﾛｰﾙの取得】
Const P_CON_HATYUBUNRUI_SENTAKUNASHI	= 0		'発注分類表示内容_選択なし
Const P_CON_HATYUBUNRUI_ORDERBOOK_NO 	= 1		'発注分類表示内容_未登録
Const P_CON_HATYUBUNRUI_ORDERBOOK_ALL   = 2		'発注分類表示内容_全食材
Const P_CON_BUMON_HATYUBUNRUI			= 3		'発注分類表示制御使用フラグ_部門
Const P_CON_HUKUSUBUMON_HATYU 			= 4		'複数部門発注機能
Const P_CON_TENPO_SETEI_KYOKA    		= 5		'店舗設定許可
Const P_CON_HATYU_KIRIKAE				= 6		'週間発注での切替曜日
Const P_CON_HATYU_KITEN 				= 7		'週間発注での基点曜日
Const P_CON_MEISAI_JIDO_HYOJI    		= 8		'明細自動表示
Const P_CON_ZENSYU_JISEKI   			= 9		'前週実績表示
Const P_CON_HATYUBUNRUI 				= 10	'表示検索項目_発注分類
Const P_CON_SHIIRESAKI    				= 11	'表示検索項目_仕入先
Const P_CON_HAISOU_PATTTERN   			= 12	'表示検索項目_配送パターン
Const P_CON_SYOKUZAI_DAIBUNRUI 			= 13	'表示検索項目_食材大分類
Const P_CON_SYOKUZAI_TYUBUNRUI    		= 14	'表示検索項目_食材中分類
Const P_CON_SYOKUZAI_CD   				= 15	'表示検索項目_食材CD
Const P_CON_SYOKUZAI_NAME 				= 16	'表示検索項目_食材名称
Const P_CON_KAMOKU_SHITEI				= 17    '科目指定


'【画像パス】
Const P_CON_IMG_BTN_COMMON_ORDER_TOUROKU = "../thf010/images/CommonOrderTouroku.gif"	'パターン設定


%>
