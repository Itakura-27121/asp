<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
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
Const P_CON_TITLE_BROWSER = "配送部門用配送・締時間設定(臨時)"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13032
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
apstrComType		 = Trim(Session("ComType"))
apstrWkComType		= Trim(Session("wk_ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngTenpoCd
aplngTenpoCd	    = cfTryCLng(Trim(Session("wk_BrcCD")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【ログオン店舗Index】
Dim xLoginHaisoBumonIdx
xLoginHaisoBumonIdx = ""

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
Const P_CON_SHORI_MODE_MEISAI	= 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_PATTERN	= 2	'パターン設定
Const P_CON_SHORI_MODE_SAMPLE	= 3	'共通部品使用サンプル画面
Const P_CON_SHORI_MODE_SAMPLE_2	= 4	'共通部品使用サンプル画面2

Const P_CON_CAL_DAYS_COUNT      = 41    'カレンダー取得日数(6週間分(7*6))
Const P_CON_QDAYS_MAX           = 10    '最大で休日連続10日間

'新規登録の設定ラジオボタン
Const P_CON_SETTEI_HAISO        = 0     '配送
Const P_CON_SETTEI_SHIME        = 1     '締時間
'新規登録の表示区分ラジオボタン
Const P_CON_HYOJI_ALL           = 1     '全て
Const P_CON_HYOJI_NOTENPO       = 2     '店舗非表示


'【列INDEX】
'-- 明細結果一覧データ
Const P_CON_COL_CHIKU_CD 			= 0		    '-- 地区CD
Const P_CON_COL_CHIKU_NM		    = 1		    '-- 地区名称
Const P_CON_COL_TENPO_CD		    = 2		    '-- 店舗CD
Const P_CON_COL_TENPO_NM		    = 3		    '-- 店舗名称
Const P_CON_COL_KYUJITU_KBN  		= 4		    '-- 休日設定区分
Const P_CON_COL_NOHINBI			    = 5		    '-- 納品日
Const P_CON_COL_HACCHUBI	        = 6		    '-- 発注日
Const P_CON_COL_SHIMEJIKAN          = 7		    '-- 発注締時間
Const P_CON_COL_HAISO_PATTERN_CD	= 8		    '-- 配送ﾊﾟﾀｰﾝCD
Const P_CON_COL_HAISO_PATTERN_NM	= 9		    '-- 配送ﾊﾟﾀｰﾝ名称

'-- 明細結果一覧データ(新規登録レイヤー)
Const P_CON_COL_L_KIGYO_CD		        = 2		    '-- 企業CD
Const P_CON_COL_L_CHIKU_CD		        = 3		    '-- 地区CD
Const P_CON_COL_L_CHIKU_NM  		    = 4		    '-- 地区名称
Const P_CON_COL_L_TENPO_CD			    = 5		    '-- 店舗CD
Const P_CON_COL_L_TENPO_NM	            = 6		    '-- 店舗名称
Const P_CON_COL_L_NOHINBI               = 7		    '-- 納品日
Const P_CON_COL_L_HAISO_PATTERN_CD	    = 8		    '-- 配送ﾊﾟﾀｰﾝCD
Const P_CON_COL_L_HAISO_PATTERN_NM	    = 9		    '-- 配送ﾊﾟﾀｰﾝ名称
Const P_CON_COL_L_ZEN_KYUJITU_KBN       = 10		'-- 全地区_休日区分
Const P_CON_COL_L_ZEN_HACCHUBI          = 11	    '-- 全地区_発注日
Const P_CON_COL_L_ZEN_SHIMEJIKAN        = 12	    '-- 全地区_締時間
Const P_CON_COL_L_ZEN_KYUJITU_KIKAN     = 13		'-- 全地区_休日期間
Const P_CON_COL_L_CHIKU_KYUJITU_KBN     = 14	    '-- 地区_休日区分
Const P_CON_COL_L_CHIKU_HACCHUBI        = 15	    '-- 地区_発注日
Const P_CON_COL_L_CHIKU_SHIMEJIKAN      = 16		'-- 地区_締時間
Const P_CON_COL_L_CHIKU_KYUJITU_KIKAN   = 17	    '-- 地区_休日期間
Const P_CON_COL_L_TENPO_KYUJITU_KBN     = 18	    '-- 店舗_休日区分
Const P_CON_COL_L_TENPO_HACCHUBI        = 19		'-- 店舗_発注日
Const P_CON_COL_L_TENPO_SHIMEJIKAN      = 20	    '-- 店舗_締時間
Const P_CON_COL_L_TENPO_KYUJITU_KIKAN   = 21		'-- 店舗_休日期間
Const P_CON_COL_L_MEISAI_FLG            = 22	    '-- 明細ﾌﾗｸﾞ

Const P_CON_CONFIRM_MSG     = "今設定されようとした内容は更新されませんが、よろしいですか？\n更新する場合はキャンセルし「更新」ボタンを押してください。"			
Const P_CON_CONFIRM_MSG2    = "今設定されようとした内容は登録されませんが、よろしいですか？\n登録する場合はキャンセルし「設定」ボタンを押してください。"			

Const P_CON_KYUJITU_KIKAN_MAX   = 9    '休日設定期間最大日数(差分で計算しているため最大日数-1)

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000

'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_SYS_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_SYS_YEAR = (Year(Now))
P_CON_MAX_YEAR = (Year(Now)+2)

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100


%>
