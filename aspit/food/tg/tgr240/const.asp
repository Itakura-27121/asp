<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.8.6 新規作成 by森川
'*              : Rev 14.10.24 ログインユーザーがアメイズの場合、月別総平均単価の計算方法をアメイズ仕様に変更 by 佐藤
'*              : Rev 15.4.3 レスポンス対応(ワーク作成処理を分割) by 福岡
'*              : Rev 18.2.28 No.18_007 棚卸集計表のタイムアウトエラー改善(s-825) by 西野
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  グローバル変数のデバッグモードフラグに反映
    agblnDebugMode = apblnConst_DebugMode

'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "棚卸集計表"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 7001
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
'不要

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログオン区分】
Const P_CON_LOGON_KUBUN_TENPO = 0
Const P_CON_LOGON_KUBUN_HONBU = 1
Dim apintLogonKubun
apintLogonKubun = cfIIf(Trim(Session("wk_ComType")) =CON_TENPO, P_CON_LOGON_KUBUN_TENPO, P_CON_LOGON_KUBUN_HONBU)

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
Dim apintLogonTenpoCd
apintLogonTenpoCd	= cfTryCInt(Trim(Session("wk_BrcCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

Const P_CON_KIGYOCD_AMAZE = 6342502  'アメイズの企業CD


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

'【エラーコード】
Const P_CON_ERROR_CODE_KIGYO_NONE       = 1   '企業マスタデータ無し
Const P_CON_ERROR_CODE_TENPO_NONE       = 2   '店舗マスタデータ無し
Const P_CON_ERROR_CODE_ZAIKOKIHON_NONE  = 3   '在庫基本マスタデータ無し
Const P_CON_ERROR_CODE_KESSAN_FAILED    = 4   '決算日取得失敗
Const P_CON_ERROR_CODE_ELSE             = 99  'その他エラー



'【区分値】
'キー項目名
Const P_CON_HEADER_KEY_NONE          = 0    '無し
Const P_CON_HEADER_KEY_TENPO         = 1    '店舗
Const P_CON_HEADER_KEY_BUMON         = 2    '部門
Const P_CON_HEADER_KEY_TENPOBUMON    = 3    '店舗部門
Const P_CON_HEADER_KEY_KAMOKU        = 4    '科目
Const P_CON_HEADER_KEY_DAIBUNRUI     = 5    '大分類



'対象期間指定区分
Const P_CON_KIKANSHITEI_KUBUN_GATSUDO   = 1       '月度指定
Const P_CON_KIKANSHITEI_KUBUN_RANGE     = 2       '日付範囲指定

'実棚未入力食材(棚卸理論値使用区分=1の企業でのみ使用)
Const P_CON_NOTINPUT_IGNORE             = 1     '集計値に含まない
Const P_CON_NOTINPUT_THEORETICAL_VALUE  = 2     '集計値に含む（理論値で表示）

'出力フォーマット
Const P_CON_OUTPUT_FORMAT_YOKO       = 1     '実在庫理論在庫比較(従来レイアウト)(横の帳票)
Const P_CON_OUTPUT_FORMAT_TATE       = 2     '使用金額一覧(縦の帳票)

'【テーブル区分値】
'棚卸ｶﾚﾝﾀﾞｰ使用区分
Const P_CON_TANACALENDER_NOT_USE    = 0    '使用しない
Const P_CON_TANACALENDER_USE_KIGYO  = 1    '使用する（企業単位）
Const P_CON_TANACALENDER_USE_TENPO  = 2    '使用する（店舗単位）

'単価計算区分
Const P_CON_TANKA_CALC_LAST_SHIIRE  = 0    '最終仕入単価
Const P_CON_TANKA_CALC_ALL_AVERAGE  = 1    '月別総平均単価
Const P_CON_TANKA_CALC_MASTER       = 2    'マスタ単価
Const P_CON_TANKA_CALC_FIRST_IO     = 3    '先入先出法

'単価計算区分2
Const P_CON_TANKA_CALC_2_BUMON     = 0   '部門単位
Const P_CON_TANKA_CALC_2_TENPO     = 1   '店舗単位

'単価計算区分_半製品
Const P_CON_TANKA_CALC_KUBUN_HAN_NORMAL = 1     '食材の設定に準拠する
Const P_CON_TANKA_CALC_KUBUN_HAN_MASTER = 2     'マスタ単価

'[G_出庫F].[出庫区分]
Const P_CON_SHUKKO_KUBUN_URIAGE     = 0     '売上出庫
Const P_CON_SHUKKO_KUBUN_INPUT      = 1     '入力出庫
Const P_CON_SHUKKO_KUBUN_PURODUCE   = 2     '生産出庫

'[M_科目].[経費区分]
Const P_CON_KAMOKU_KEIHIKUBUN_SHIIRE    = 0     '仕入
Const P_CON_KAMOKU_KEIHIKUBUN_KEIHI     = 1     '経費科目
Const P_CON_KAMOKU_KEIHIKUBUN_GENKA     = 2     '原価科目

'【明細の列INDEX】
Const P_CON_COL_TAISHOKIKAN		                = 0		'年月日
Const P_CON_COL_THIS_TANAOROSHI_KINGAKU		    = 1		'今回棚卸金額
Const P_CON_COL_PREV_TANAOROSHI_KINGAKU		    = 2		'前回棚卸金額
Const P_CON_COL_SHIIRE_KINGAKU_IN		        = 3		'仕入入庫金額
Const P_CON_COL_FURIKAE_KINGAKU_IN		        = 4		'振替入庫金額
Const P_CON_COL_URIAGE_KINGAKU_OUT		        = 5		'売上出庫金額
Const P_CON_COL_NYURYOKU_KINGAKU_OUT		    = 6		'入力出庫金額
Const P_CON_COL_FURIKAE_KINGAKU_OUT		        = 7		'振替出庫金額
Const P_CON_COL_HAIKI_KINGAKU_OUT		        = 8		'廃棄出庫金額
Const P_CON_COL_SEISAN_KINGAKU_IN		        = 9		'生産入庫金額
Const P_CON_COL_SEISAN_KINGAKU_OUT		        = 10	'生産出庫金額
Const P_CON_COL_ZAIKOSHIME_LABEL		        = 11	'在庫締表示
Const P_CON_COL_GROUPHEADER_1		            = 12	'ｸﾞﾙｰﾌﾟﾍｯﾀﾞｰ1
Const P_CON_COL_GROUPHEADER_2		            = 13	'ｸﾞﾙｰﾌﾟﾍｯﾀﾞｰ2
Const P_CON_COL_MEISAIKOUMOKU		            = 14	'明細項目
Const P_CON_COL_GROUPHEADER_TITLE_1	            = 15	'ｸﾞﾙｰﾌﾟﾀｲﾄﾙ1
Const P_CON_COL_GROUPHEADER_TITLE_2	            = 16	'ｸﾞﾙｰﾌﾟﾀｲﾄﾙ2
Const P_CON_COL_MEISAIKOUMOKU_TITLE	            = 17	'明細項目ﾀｲﾄﾙ
Const P_CON_COL_PREV_PREV_TANAOROSHI_KINGAKU    = 18	'前々回棚卸金額
Const P_CON_COL_TANAOROSHI_SUM_KIGYO            = 19	'棚卸計_企業
Const P_CON_COL_TANAOROSHI_SUM_GROUP1           = 20	'棚卸計_ｸﾞﾙｰﾌﾟ1
Const P_CON_COL_TANAOROSHI_SUM_GROUP2           = 21	'棚卸計_ｸﾞﾙｰﾌﾟ2
Const P_CON_COL_CALC_TEHORETICALSTOCK           = 22	'計算列_理論在庫金額
Const P_CON_COL_CALC_DIFFERENCE                 = 23	'計算列_差異
Const P_CON_COL_CALC_KINGAKU_IN                 = 24	'計算列_入庫金額
Const P_CON_COL_CALC_KINGAKU_USE                = 25	'計算列_使用金額
Const P_CON_COL_THIS_TANAOROSHI_DATE		    = 26	'今回棚卸日
Const P_CON_COL_PREV_TANAOROSHI_DATE		    = 27	'前回棚卸日
Const P_CON_COL_PREV_PREV_TANAOROSHI_DATE       = 28	'前々回棚卸日
Const P_CON_COL_THEORETICAL_VALUE_FLG           = 29	'理論在庫使用ﾌﾗｸﾞ

'【注意書き】
Const P_CON_ATTENTION_MESSAGE_THEORETICALSTOCK ="※金額には棚卸未実施食材の理論在庫が加味されています。"
Const P_CON_ATTENTION_MESSAGE_PREV_PREV_TANAOROSHI = "※前々回棚卸には企業単位での前回棚卸日より前の直近棚卸情報を表示しています。"

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 0
'SQLタイムアウト(sec)
Const P_CON_SQL_TIMEOUT = 120
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now))

'明細セレクト絞り込みなし時の値
Const P_CON_MEISAI_NO_SELECT = -9999

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【画像パス】



'【結果コード定数】
Const P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT = 6   'バッチが処理中である場合

%>
