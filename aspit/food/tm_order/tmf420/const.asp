<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.11.19 新規作成 by森川
'*              : Rev 14.04.18 食材却下対応 by樋野
'*              : Rev 14.10.01 一括可能最大件数対応 by tamura
'*              : Rev 15.4.24  業者食材マスタより同時更新時の不具合対応 by 福岡
'*              : Rev 16.3.15  仕入先存在チェック時に企業仕入先マスタのみを見るよう修正 by 森川
'*              : Rev 16.12.16 No.16_060 食材一括承認処理の完全対応 by 藤本
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tmf420"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_URIAGE                 'ポータルシステムID
    apSpec.strTitleBrowser   = "食材承認一覧"                       'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TM_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../tmf420/program.css?20161219"     'プログラム固有CSS'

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
Const P_CON_SUB_TITLE_ID = 13014
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle


'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
apblnIsAspit    = (apstrComType = CON_ASPIT)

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
    
'【サーバー名】
Dim apstrServerName
apstrServerName     = cfGetServerName()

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

'【仕入先：企業のみで絞り込む】
Const P_CON_FLAG_REFINE_ONLY_KIGYO = 1

'【処理モード】
Const P_CON_SHORI_MODE_SYONIN	 = 0	'食材承認
Const P_CON_SHORI_MODE_KAKUNIN	 = 1	'食材確認
Const P_CON_SHORI_MODE_RIREKI	 = 2	'承認履歴

'【エラーコード】
Const P_CON_ERR_CODE_SUCCESS          = 0	        	'エラーなし
Const P_CON_ERR_CODE_KIGYO_NONE       = 1	        	'「企業マスタが登録されていません。」
Const P_CON_ERR_CODE_SHIIRE_NONE      = 2	        	'「企業仕入先マスタが登録されていません。」
Const P_CON_ERR_CODE_DAIBUNRUI_NONE   = 3	            '「大分類マスタが登録されていません。」
'Const P_CON_ERR_CODE_CHUBUNRUI_NONE   = 4	            '「中分類マスタが登録されていません。」
Const P_CON_ERR_CODE_KESSAN_FAILED    = 5	    	    '「企業マスタより決算月・決算日を取得できませんでした。」
Const P_CON_ERR_CODE_TENPO_NONE       = 6               '「店舗マスタが登録されていません。」
Const P_CON_ERR_CODE_ERROR_ELSE       = 99	    	    '「処理がタイムアウトになりました。<br>時間をおいて再度実行してください。」

'【ガイダンス識別ID】
Const P_CON_GUIDANCE_FIRST								=    0	'初期表示（未選択）
Const P_CON_GUIDANCE_STATUS								=    1	'ステータス
Const P_CON_GUIDANCE_SHIIRESAKI							=    2	'仕入先名
Const P_CON_GUIDANCE_TAISYOKIKAN						=    3	'対象期間
Const P_CON_GUIDANCE_SYOKUZAICODE						=    4	'企業食材コード
Const P_CON_GUIDANCE_SYOKUZAIMEISYO						=    5	'企業食材名称
Const P_CON_GUIDANCE_DAIBUNRUI							=    6	'大分類名
Const P_CON_GUIDANCE_CHUBUNRUI							=    7	'中分類名
Const P_CON_GUIDANCE_SORT								=    8	'表示順
Const P_CON_GUIDANCE_FINISH								=   99	'最終表示

'【区分値】
'処理結果
Const P_CON_MEISAI_KENSAKU_SUCCESS                 = 1	   '処理成功
Const P_CON_MEISAI_KENSAKU_NONE                    = 2	   'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR                   = 3	   '処理エラー

'Ajax処理区分
Const P_CON_SHORIKBN_KENSAKU            = 0     '検索
Const P_CON_SHORIKBN_RIREKI             = 4     '履歴検索処理
Const P_CON_SHORIKBN_DOWNLOAD           = 5     'ダウンロード


'--ステータス
Const P_CON_STATUS_ALL							= 1		'全件
Const P_CON_STATUS_UNAPPROVED_SHINKI_ONLY		= 2		'未承認（新規のみ）
Const P_CON_STATUS_UNAPPROVED_KOUSHIN_ONLY		= 3		'未承認（更新のみ）
Const P_CON_STATUS_UNAPPROVED_SHINKI_KOUSHIN	= 4		'未承認（新規／更新）
Const P_CON_STATUS_UNCHECKED					= 5		'未確認
Const P_CON_STATUS_CHECKED						= 6		'確認済
Const P_CON_STATUS_REJECT		    			= 9		'却下

'--食材コード指定区分
Const P_CON_SEARCH_KUBUN_CODE_SINGLE		= 1			'値指定
Const P_CON_SEARCH_KUBUN_CODE_MULTI			= 2			'複数指定
Const P_CON_SEARCH_KUBUN_CODE_FORWARD		= 3			'前方一致
Const P_CON_SEARCH_KUBUN_CODE_RANGE			= 4			'範囲指定

'--表示順
Const P_CON_SORT_SHOKUZAICD				= 1		'企業食材コード
Const P_CON_SORT_DAIBUNRUI				= 2		'大分類
Const P_CON_SORT_DAIBUNRUI_CHUBUNRUI	= 3		'大分類／中分類
Const P_CON_SORT_SHIIRESAKI				= 4		'仕入先

'--店舗単価適用区分
Const P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_RATE	 = 0	'UP率(％)
Const P_CON_TENPO_TANKA_TEKIYOU_KUBUN_UP_GAKU	 = 1	'UP金額
Const P_CON_TENPO_TANKA_TEKIYOU_KUBUN_KINGAKU	 = 2	'固定金額

'【自動付番区分】
Const P_CON_AUTONUMBERING_NOTUSE 	        = 1		'自動付番区分・自動付番しない
Const P_CON_AUTONUMBERING_USE_RANGE         = 2		'自動付番区分・使用コード範囲に従って自動付番
Const P_CON_AUTONUMBERING_USE_G_SYOKUZAICD  = 3		'自動付番区分・頭文字+業者食材コードで自動付番
Const P_CON_AUTONUMBERING_DATA_NONE	        = 9		'自動付番区分・データなし
'--指定有無
Const P_CON_AUTONUMBERING_SHITEI_NONE  = 1		'指定しない
Const P_CON_AUTONUMBERING_SHITEI_EXIST = 2		'指定あり

'【未承認時更新区分】
Const P_CON_UPDATE_TORI_END_DATE_ONLY   = 1 '未承認時取扱終了日更新のみ
Const P_CON_UPDATE_TORI_END_DATE_EXCEPT = 2 '未承認時取扱終了日更新を除く

'画面スタート区分
Dim aplngRequest_StartMode
Const P_CON_START_MODE_NORMAL           = 1     '通常
Const P_CON_START_MODE_SENNI_TMFK00     = 2     '画面遷移(tmfk00からの遷移時)
Const P_CON_START_MODE_SENNI_TMFK20     = 3     '画面遷移(tmfk20からの遷移時) 

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 300000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 5
'コード検索複数指定可能件数
Const P_CON_MAX_MENU_CODE_MULTIPLE = 100
'一括可能最大件数(承認/確認)
Const P_CON_MAX_COUNT_IKKATSU = 0

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'L_食材承認実行ログ_検索条件 表示ID  の定数値
Const P_CON_HYOJIJUN_TARGET_STATUS              = 1   'ステータス
Const P_CON_HYOJIJUN_TARGET_SHIIRESAKI_NAME     = 2   '仕入先名
Const P_CON_HYOJIJUN_TARGET_TAISHO_KIKAN        = 3   '対象期間
Const P_CON_HYOJIJUN_TARGET_KIGYO_SHOKUZAI_CODE = 4   '企業食材コード
Const P_CON_HYOJIJUN_TARGET_KIGYO_SHOKUZAI_NAME = 5   '企業食材名称
Const P_CON_HYOJIJUN_TARGET_DAIBUNRUI_NAME      = 6   '大分類名
Const P_CON_HYOJIJUN_TARGET_CHUBUNRUI_NAME      = 6   '中分類名
Const P_CON_HYOJIJUN_TARGET_ORDER               = 7   '表示順

'履歴レイヤ
Const P_CON_HISTORY_DISP_LIMIT = 3           '履歴は３日前まで表示
Const P_CON_SHORI_STATUS_SUCCESS = 100       '成功時の処理率
Const P_CON_SHORI_STATUS_DATA_NONE = 998
Const P_CON_SHORI_STATUS_SUCCESS_ERRDATA_EXIST = 997 'エラーデータ有り

'[M_業者企業食材_処理中]のデータで残骸だとみなす時間上限(単位：分)
'(この指定時間以上経過したデータについては検索実行時点で処理中状態が解除される)
Const P_CON_LIMIT_MINUTES_SHORICHU_TIME = 30

'DBでデッドロックなどが発生した場合にリトライするその上限数
Const P_CON_MAX_RETRY_COUNT = 3

%>
