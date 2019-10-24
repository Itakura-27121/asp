<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴　: Rev 13.9.18 新規作成 by 森川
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
Const P_CON_TITLE_BROWSER = "本部受注照会"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle_Title

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 8003
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType    '管理者か否か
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
Const P_CON_SHORI_MODE_PREVIEW	 = 2	'帳票表示
Const P_CON_SHORI_MODE_DOWNLOAD	 = 3	'ダウンロード

'【エラーコード】
Const P_CON_ERR_CODE_SUCCESS          = 0	        	'エラーなし
Const P_CON_ERR_CODE_KIGYO_NONE       = 1	        	'「企業マスタが登録されていません。」
Const P_CON_ERR_CODE_TENPO_NONE       = 2	        	'「店舗マスタが登録されていません。」
Const P_CON_ERR_CODE_HAISOUBUMON_NONE = 3		        '「配送部門マスタが登録されていません。」
Const P_CON_ERR_CODE_KAMOKU_NONE      = 4	    	    '「科目マスタが登録されていません。」
Const P_CON_ERR_CODE_CHIKU_NONE       = 5	    		'「地区マスタが登録されていません。」
Const P_CON_ERR_CODE_KESSAN_FAILED    = 6	    	    '「企業マスタより決算月・決算日を取得できませんでした。」
Const P_CON_ERR_CODE_ERROR_ELSE       = 99	    	    '「処理がタイムアウトになりました。<br>時間をおいて再度実行してください。」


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
'日付指定
Dim apintDefaultDay
Const P_CON_DAY_SYUKKA = 0      '『出荷予定日』      
Const P_CON_DAY_JUCHU  = 1      '『受注日』
Const P_CON_DAY_NOUHIN = 2      '『納品日』
'出力区分
Dim apintDefaultOutput
Const P_CON_OUTPUT_TENPO                    = 0     '『店舗別』
Const P_CON_OUTPUT_SYOKUZAI                 = 1     '『食材別』
Const P_CON_OUTPUT_SYOKUZAI_NOT_TENPOMEISAI = 2     '『食材別（店舗明細無）』
'改ページ
Dim apintDefaultKaiPage
Const P_CON_PAGE_HAISOU       = 0   '『配送部門毎』
Const P_CON_PAGE_HAISOU_TENPO = 1   '『配送部門毎店舗毎』

'【チェックボックス】
Const P_CON_NOT_SYUYAKU = 0    '配送ﾊﾟﾀｰﾝ単位での集約なし
Const P_CON_SYUYAKU     = 1    '配送ﾊﾟﾀｰﾝ単位で集約

Const P_CON_NOT_KAIPAGE = 0    '配送ﾊﾟﾀｰﾝでの改ページなし
Const P_CON_KAIPAGE     = 1    '配送ﾊﾟﾀｰﾝで改ページ

'【ワーク作成フラグ】
Const P_CON_WK_NOT_CREATE = 0    'ワークテーブルを作成しない
Const P_CON_WK_CREATE     = 1    'ワークテーブルを作成する

'【セレクトボックス表示フラグ】
Const P_CON_SELECT_INVISIBLE = 0    'セレクトボックスを表示しない
Const P_CON_SELECT_VISIBLE   = 1    'セレクトボックスを表示する

'【抽出条件フラグ】
Const P_CON_NOT_JOKEN = 0   '抽出条件なし
Const P_CON_SET_JOKEN = 1   '抽出条件あり


%>
