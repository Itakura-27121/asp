<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.11.27 新規作成 by 安田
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
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "食材仕入先設定"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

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
Const P_CON_SHORI_MODE_MEISAI	 = 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_PATTERN	 = 2	'パターン設定
Const P_CON_SHORI_MODE_SAMPLE	 = 3	'共通部品使用サンプル画面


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

'【設定業者食材情報Index】
Const P_CON_SET_NO 						= 0		'NO
Const P_CON_SET_SYOKUZAI_ID    			= 1		'食材ID
Const P_CON_SET_SYOKUZAI_ID_EDA   		= 2		'食材ID枝番
Const P_CON_SET_GYOUSYA_NAME 			= 3		'業者名
Const P_CON_SET_SYOKUZAI_NAME    		= 4		'食材名
Const P_CON_SET_HACCHU_NYUUSUU   		= 5		'発注入数
Const P_CON_SET_HACCHU_TANKA 			= 6		'発注単価
Const P_CON_SET_HACCHU_TANI   			= 7		'発注単位名
Const P_CON_SET_TANKA_TANI 				= 8		'単価単位名

'【業者食材取得Index】
Const P_CON_SESSIONID 						= 0		'SESSIONID
Const P_CON_SAKUSEI_TIME    				= 1		'作成日時
Const P_CON_RECORD_KUBUN   					= 2		'レコード区分
Const P_CON_KIGYOU_CD 						= 3		'企業CD
Const P_CON_KIGYOU_NAME    					= 4		'企業名称
Const P_CON_CHIKU_CD   						= 5		'地区CD
Const P_CON_CHIKU_NAME 						= 6		'地区名称
Const P_CON_TENPO_CD   						= 7		'店舗CD
Const P_CON_TENPO_NAME 						= 8		'店舗名称
Const P_CON_NEW_SHIIRE_START_DAY    		= 9		'新仕入先開始日
Const P_CON_SYOKUZAI_ID   					= 10	'食材ID	
Const P_CON_SYOKUZAI_ID_NUM 				= 11	'食材ID枝番
Const P_CON_GYOUSYA_NAME    				= 12	'業者名
Const P_CON_SYOKUZAI_CD   					= 13	'食材CD
Const P_CON_SYOKUZAI_NAME 					= 14	'食材名
Const P_CON_HACCHU_TANKA    				= 15	'発注単価
Const P_CON_HACCHU_TANI   					= 16	'発注単位
Const P_CON_NO    							= 17	'No
Const P_CON_KIGYOUCHIKU_SYOKUZAI_ID 		= 18	'企業地区_食材ID
Const P_CON_KIGYOUCHIKU_SYOKUZAI_ID_NUM 	= 19	'企業地区_食材ID枝番
Const P_CON_NEW_SYOKUZAI_ID   				= 20	'新食材ID
Const P_CON_NEW_SYOKUZAI_ID_NUM 			= 21	'新食材ID枝番
Const P_CON_NEW_GYOUSYA_NAME    			= 22	'新業者名
Const P_CON_NEW_SYOKUZAI_CD   				= 23	'新食材CD
Const P_CON_NEW_SYOKUZAI_NAME		 		= 24	'新食材名
Const P_CON_NEW_HACCHU_TANKA    			= 25	'新発注単価
Const P_CON_NEW_HACCHU_TANI   				= 26	'新発注単位
Const P_CON_NEW_NO    						= 27	'新No
Const P_CON_NEW_KIGYOUCHIKU_SYOKUZAI_ID 	= 28	'新企業地区_食材ID
Const P_CON_NEW_KIGYOUCHIKU_SYOKUZAI_ID_NUM = 29	'新企業地区_食材ID枝番
Const P_CON_TORIHIKI_UMU   					= 30	'取引有無
Const P_CON_KOUSHIN_KUBUN   				= 31	'更新区分

%>
