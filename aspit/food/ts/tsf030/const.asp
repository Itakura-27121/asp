<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'*              : Rev.16.5.19 No.16_007 ホンダ開発 by 末永
'*              : Rev.17.4.27 No.17_013 タイムアウト・内部エラー改善  by 西野
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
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
Const P_CON_TITLE_BROWSER = "未検品一覧"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle_Title

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 18003	'サブタイトルID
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

'コマンドボタン表示フラグ
Dim apintDataButtonFlg	'データ出力フラグ【0:非表示 1:表示】
	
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
Const P_CON_MEISAI_RESULT_COUNT_OVER		= 4	'ストアド実行件数オーバー
Const P_CON_MEISAI_RESULT_DENPYO_NOT_SELECT = 5 '選択伝票番号無し
Const P_CON_MEISAI_ISAN_NG		            = 6	'違算チェックNG
Const P_CON_MEISAI_INSERT_COUNT_OVER        = 7 'WS_未検品一覧の登録件数オーバー

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI	    = 1	'明細検索・表示画面表示

'フェーズ_タブレット用
CONST P_CON_PHASE_COMMAND1  = 1 '[メニュー]表示
CONST P_CON_PHASE_COMMAND2  = 2 '[メニュー][戻る]表示
CONST P_CON_PHASE_COMMAND3  = 3 '[メニュー][戻る]、新規登録ボタン表示

'【区分値】
'出荷確定
Const P_CON_KAKUTEI_KISAI = 1	'済
Const P_CON_KAKUTEI_MISAI = 2   '未
Const P_CON_KAKUTEI_ALL = 0	    '全て
'伝票区分
Const P_CON_DENPYO_ALL = 0	    '全て
Const P_CON_DENPYO_HENPIN = 1	'返品分のみ
Const P_CON_DENPYO_SINKI = 2	'新規分のみ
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
'伝票番号
Const P_CON_DENPYO_VALUE = 0	'値指定
Const P_CON_DENPYO_VALUES = 1	'複数指定
Const P_CON_DENPYO_RANGE = 2	'範囲指定

'発注書兼納品書No.
Const P_CON_HACCHUSHO_NUM_SITEI = 0 '値指定
Const P_CON_HACCHUSHO_NUM_MULTI = 1 '複数指定
'備考
Const P_CON_BIKO_BUBUN = 0
Const P_CON_BIKO_KANZEN = 1
Const P_CON_BIKO_ZENPOU = 2
Const P_CON_BIKO_KOUHOU = 3
'表示方法
Const P_CON_HYOJI_KUBUN_HACCHUSHO_TANI = 0 '発注書兼納品書No.単位
Const P_CON_HYOJI_KUBUN_MEISAI_TANI = 1 '明細単位
'数量表示
Const P_CON_SURYO_KUBUN_HACCHU_TANI = 0 '発注単位
Const P_CON_SURYO_KUBUN_TANKA_TANI = 1 '単価単位

'ソフメリ使用フラグ
Const P_CON_SOFT_MERIT_FLG_OFF = 0
Const P_CON_SOFT_MERIT_FLG_ON = 1

'未検品一覧自動検索フラグ
Const P_CON_JIDOU_KENSAKU_FLG_OFF = 0
Const P_CON_JIDOU_KENSAKU_FLG_ON = 1

Const P_CON_MAX_JYOKEN_MULTI = 500			'-- 複数指定最大値

'【列INDEX】
'-- 明細結果一覧データ
Const P_CON_COL_SHIIRE_DATE		    = 0		    '-- 仕入日
Const P_CON_COL_TENPO_CD 		    = 1		    '-- 店舗CD
Const P_CON_COL_TENPO_NAME  	    = 2		    '-- 店舗名称
Const P_CON_COL_BUMON_CD	        = 3	        '-- 部門CD
Const P_CON_COL_BUMON_NAME		    = 4		    '-- 部門名称
Const P_CON_COL_SHIIRE_CD	        = 5	        '-- 仕入先CD
Const P_CON_COL_SHIIRE_NAME	        = 6		    '-- 仕入先略称
Const P_CON_COL_DENPYO_NO		    = 7		    '-- 伝票番号
Const P_CON_COL_HACCHU_KINGAKU      = 8		    '-- 発注金額
Const P_CON_COL_HACCHU_DATE         = 9		    '-- 発注日
Const P_CON_COL_KENPIN_FLG 		    = 10		'-- 検品ﾌﾗｸﾞ
Const P_CON_COL_SHUKKA_KAKUTEI_FLG	= 11		'-- 出荷確定ﾌﾗｸﾞ
Const P_CON_COL_KAIKAKEJIME_FLG		= 12		'-- 買掛締ﾌﾗｸﾞ
Const P_CON_COL_KAMOKU_CD		    = 13	    '-- 科目CD
Const P_CON_COL_SHIIRE_DENPYO_NO    = 14	    '-- 仕入先伝票番号
Const P_CON_COL_ZAIKOJIME_FLG_NO    = 15	    '-- 在庫締ﾌﾗｸﾞ
Const P_CON_COL_DENPYO_KBN 		    = 16	    '-- 伝票区分
Const P_CON_COL_DENPYO_SEIGYO_KBN 	= 17	    '-- 伝票制御区分
Const P_CON_COL_BIKO 		        = 18	    '-- 備考
Const P_CON_COL_TEKIYO  		    = 19		'-- 摘要設定
Const P_CON_COL_HACCHUSAI_FLG  		= 20		'-- 発注差異ﾌﾗｸﾞ
Const P_CON_COL_DENPYO_KIHYO 	    = 21	    '-- 伝票起票
Const P_CON_COL_HAISOU_NAME  	    = 22	    '-- 配送ﾊﾟﾀｰﾝ名称

Const P_CON_MAX_LENGTH = 4000 '伝票引渡最大桁数

Const P_CON_MAX_MEISAI_DATA_NUM = 1000 '明細登録最大件数

Const P_CON_LABEL_ZAIKOJIME     = "在庫締済"
Const P_CON_LABEL_ZAIKOKANRI    = "在庫期間対象外"
Const P_CON_LABEL_KAIKAKEJIME   = "買掛締済"
Const P_CON_LABEL_DENPYO_SEIGYO = "伝票制御設定により違算となるため"

Dim apstrPaddin_Top

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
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

'リトライ回数
Const P_CON_RETRY_COUNT = 1

'【項目説明】
'不要
%>
