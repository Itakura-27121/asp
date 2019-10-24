<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.8.27 新規作成 by森川
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_ORDER

'【タイトル】
Const P_CON_TITLE_BROWSER = "配送部門用ピッキングリスト"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle_Title

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 8004
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType	'管理者か否か
apstrComType		 = Trim(Session("ComType"))

Dim apstrwkComType	'本部か店舗か
apstrWkComType		 = Trim(Session("wk_ComType"))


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

'【ログオン店舗CD】
Dim apintLogonTenpoCd
apintLogonTenpoCd = cfTryCInt(Trim(Session("wk_BrcCd")),0)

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
Const P_CON_SHORI_MODE_PATTERN = 2	'パターン設定

'【エラーコード】
Const P_CON_ERR_CODE_SUCCESS = 0	        	'エラーなし
Const P_CON_ERR_CODE_KIGYO_NONE = 1	        	'「企業マスタが登録されていません。」
Const P_CON_ERR_CODE_TENPO_NONE = 2	        	'「店舗マスタが登録されていません。」
Const P_CON_ERR_CODE_HAISOUBUMON_NONE = 3		'「配送部門マスタが登録されていません。」
Const P_CON_ERR_CODE_KAMOKU_NONE = 4	    	'「科目マスタが登録されていません。」
Const P_CON_ERR_CODE_CHIKU_NONE = 5	    		'「地区マスタが登録されていません。」
Const P_CON_ERR_CODE_KESSAN_FAILED = 6	    	'「企業マスタより決算月・決算日を取得できませんでした。」
Const P_CON_ERR_CODE_NOT_HAISOU = 7	    	    '「本部または配送センター以外は利用できません。」
Const P_CON_ERR_CODE_ERROR_ELSE = 99	    	'「処理がタイムアウトになりました。<br>時間をおいて再度実行してください。」

'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 5
'選択無し時の値
Const P_CON_NO_SELECT = 99999

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【クッキー保存値】
'出力ﾊﾟﾀｰﾝ
Dim apintDefaultOutput
Const P_CON_OUTPUT_TENPO = 0
Const P_CON_OUTPUT_SYOKUZAI = 1
'単位指定
Dim apintDefaultTanni
Const P_CON_TANNI_TANKA = 0
Const P_CON_TANNI_HACCHU = 1
'日付指定
Dim apintDefaultDay
Const P_CON_DAY_JUCHU = 0
Const P_CON_DAY_NOUHIN = 1
Const P_CON_DAY_PICKING = 2
'表示順
Dim apintDefaultSort
Const P_CON_SORT_TANACD = 0
Const P_CON_SORT_TANANM = 1
Const P_CON_SORT_SYOKUZAI = 2

'【チェックボックス】
Const P_CON_NOT_SYUYAKU = 0    '配送ﾊﾟﾀｰﾝ単位での集約なし
Const P_CON_SYUYAKU = 1        '配送ﾊﾟﾀｰﾝ単位で集約


%>
