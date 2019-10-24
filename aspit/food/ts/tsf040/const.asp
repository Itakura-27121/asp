<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴　  : Rev.13.12.17 新規作成 by 内田
'*  更新履歴    : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = false
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "仕入伝票一覧"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle_Title

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 18002	'サブタイトルID
Const P_CON_SUB_TITLE_NO = 0	    'サブタイトル枝番
Dim apstrTitle_SubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
apstrComType        = Trim(Session("ComType"))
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
aplngTenpoCd	= cfTryCLng(Trim(Session("wk_BrcCD")), 0)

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

Const P_CON_MEISAI_RESULT_SUCCESS		    = 1	'処理成功
Const P_CON_MEISAI_RESULT_DATA_NONE		    = 2	'データ無し
Const P_CON_MEISAI_RESULT_ERROR			    = 3	'処理エラー

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI	    = 1	'明細検索・表示画面表示

'フェーズ_タブレット用
CONST P_CON_PHASE_COMMAND1  = 1 '[メニュー]表示
CONST P_CON_PHASE_COMMAND2  = 2 '[メニュー][戻る]表示
CONST P_CON_PHASE_COMMAND3  = 3 '[メニュー][戻る]、新規登録ボタン表示

'【区分値】
'仕入日検索期間
Const P_CON_KIKAN_SINGLE = 1	'単日指定
Const P_CON_KIKAN_RANGE = 2     '範囲指定
'金額表示区分
Const P_CON_KINGAKU_HONBU = 1	'本部仕入金額
Const P_CON_KINGAKU_TENPO = 2   '店舗仕入金額
'摘要
Const P_CON_TEKIYO_ALL = 0	    '全て
Const P_CON_TEKIYO_ON = 1	    '有
Const P_CON_TEKIYO_OFF = 2	    '無
'備考
Const P_CON_BIKO_ALL = 0	    '全て
Const P_CON_BIKO_ON = 1	        '有
Const P_CON_BIKO_OFF = 2	    '無
'発注差異
Const P_CON_HACCHU_ALL = 0	    '全て
Const P_CON_HACCHU_ON = 1	    '有
Const P_CON_HACCHU_OFF = 2	    '無
'伝票起票
Const P_CON_DENPYO_ALL = 0	    '全て
Const P_CON_DENPYO_HACCHU = 1	'発注伝票
Const P_CON_DENPYO_SINKI = 2	'新規伝票起票
'伝票番号
Const P_CON_DENPYO_VALUE = 0	'値指定
Const P_CON_DENPYO_VALUES = 1	'複数指定
Const P_CON_DENPYO_RANGE = 2	'範囲指定
'発注書兼納品書No.
Const P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE    = 0	'値指定
Const P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES   = 1	'複数指定



Const P_CON_MAX_JYOKEN_MULTI = 500			'-- 複数指定最大値

'【列INDEX】
'-- 明細結果一覧データ
Const P_CON_COL_KENPIN_KBN 		    = 0		    '-- 検品区分
Const P_CON_COL_KIGYO_NAME		    = 1		    '-- 企業略称
Const P_CON_COL_KIGYO_DENPYO_NO		= 2		    '-- 企業伝票番号
Const P_CON_COL_SHIIRE_DATE		    = 3		    '-- 仕入日
Const P_CON_COL_TENPO_NAME  	    = 4		    '-- 店舗名称
Const P_CON_COL_BUMON_NAME		    = 5		    '-- 部門名称
Const P_CON_COL_SHIIRE_NAME	        = 6		    '-- 仕入先略称
Const P_CON_COL_SHIIRE_KINGAKU      = 7		    '-- 仕入金額
Const P_CON_COL_SHIIRE_DENPYO_NO    = 8		    '-- 仕入先伝票番号
Const P_CON_COL_KIGYO_CD		    = 9	        '-- 企業CD
Const P_CON_COL_BIKO 		        = 10	    '-- 備考
Const P_CON_COL_BIKO_URI  		    = 11		'-- 売伝備考
Const P_CON_COL_TEKIYO  		    = 12		'-- 摘要設定
Const P_CON_COL_HACCHUSAI  		    = 13		'-- 発注差異
Const P_CON_COL_TENPO_CD 		    = 14		'-- 店舗CD
Const P_CON_COL_BUMON_CD	        = 15	    '-- 部門CD
Const P_CON_COL_SHIIRE_CD	        = 16	    '-- 仕入先CD
Const P_CON_COL_DENPYO_KIHYO 	    = 17	    '-- 伝票起票
Const P_CON_COL_HAISOU_NAME  	    = 18	    '-- 配送ﾊﾟﾀｰﾝ名称
Const P_CON_COL_HACCHUSHO_KEN_BAN   = 19        '-- 発注書兼納品書番号


Dim apstrPaddin_Top

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_SEL_COUNT_DEFAULT = 15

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
