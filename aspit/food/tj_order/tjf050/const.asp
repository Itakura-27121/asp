<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.3.17  新規作成 by 内田
'*              : Rev 14.12.3  発注区分対象追加対応 by 藤本
'*              : Rev 16.5.19  No.16_007 ホンダ開発(#208) by 藤本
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
Const P_CON_TITLE_BROWSER = "出荷確定一覧"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle_Title

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 10005	'サブタイトルID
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

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim aplngEigyoshoCd
aplngEigyoshoCd = cfTryCLng(Trim(Session("wk_BrcCD")), 0)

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

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO（M_仕入先営業所設定を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION（M_店舗仕入先選択を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO（M_店舗仕入先選択とM_仕入先営業所設定を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO

'【経費区分】(科目セレクタ用)
Dim apstrCostKbn
apstrCostKbn = "0,1"    '0:仕入と1:経費科目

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

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'納品日ラベル
Dim apstrLblNouhinbiDate

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI	    = 1	'明細検索・表示画面表示

'フェーズ_タブレット用
CONST P_CON_PHASE_COMMAND1  = 1 '[メニュー]表示
CONST P_CON_PHASE_COMMAND2  = 2 '[メニュー][戻る]表示
CONST P_CON_PHASE_COMMAND3  = 3 '[メニュー][戻る]、出荷確定ボタン等表示

Const P_CON_MEISAI_RESULT_SUCCESS	    = 1	'処理成功
Const P_CON_MEISAI_RESULT_DATA_NONE	    = 2	'データ無し
Const P_CON_MEISAI_RESULT_ERROR		    = 3	'処理エラー
Const P_CON_MEISAI_RESULT_NO_SELECT	    = 4	'出荷確定対象が未選択
Const P_CON_MEISAI_RESULT_KAIKAKE_SHIME	= 5	'買掛締済

'日付指定
Const P_CON_HIDUKE_SHITEINASHI      = 0 '指定なし
Const P_CON_HIDUKE_JUCHUBI          = 1 '受注日指定
Const P_CON_HIDUKE_NOHINBI          = 2 '納品日指定
Const P_CON_HIDUKE_PICKINGBI        = 3 'ﾋﾟｯｷﾝｸﾞ日指定

'検索期間
Const P_CON_KIKAN_SINGLE    = 1	'単日指定
Const P_CON_KIKAN_RANGE     = 2 '範囲指定

'伝票番号
Const P_CON_DENPYO_VALUE    = 0	'値指定
Const P_CON_DENPYO_VALUES   = 1	'複数指定
Const P_CON_DENPYO_RANGE    = 2	'範囲指定

'発注書兼納品書No.
Const P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUE    = 0	'値指定
Const P_CON_HACCHUSHO_KEN_NOHINSHO_NO_VALUES   = 1	'複数指定

'検索伝票番号種類
Const P_CON_DENPYO_KIGYO        = 0	'企業伝票番号検索
Const P_CON_DENPYO_SHIIRESAKI   = 1	'仕入先伝票番号検索

'マスタ単価差異
Const P_CON_TANKASAI_ON     = 0	'差異有
Const P_CON_TANKASAI_OFF    = 1	'差異無
Const P_CON_TANKASAI_ALL    = 2	'全て

'摘要
Const P_CON_TEKIYO_ALL      = 0	'全て
Const P_CON_TEKIYO_ON       = 1	'有
Const P_CON_TEKIYO_OFF      = 2	'無
'備考
Const P_CON_BIKO_ALL        = 0	'全て
Const P_CON_BIKO_ON         = 1	'有
Const P_CON_BIKO_OFF        = 2	'無
'発注区分対象
Const P_CON_HATTYU_KBN_ALL        = 0	'全て
Const P_CON_HATTYU_KBN_NORMAL     = 1	'通常発注分
Const P_CON_HATTYU_KBN_ADD        = 2	'通常締後の追加発注分のみ
Const P_CON_TUIKAHACCHU_IMG		  = "★" '追加発注分で出される星

Const P_CON_MAX_JYOKEN_MULTI = 500			'-- 複数指定最大値

Const P_CON_HENPIN_DISP	    = "新規"
Const P_CON_HENPIN_COLOR	= "LightSalmon"

'【列INDEX】
'-- 明細結果一覧データ(明細データ)
Const P_CON_COL_SESSIONID           = 0	    'SESSIONID
Const P_CON_COL_CREATE_DATE         = 1	    '作成日時
Const P_CON_COL_MST_TANKAHANEI_FLG  = 2	    'マスタ単価反映ﾌﾗｸﾞ
Const P_CON_COL_MST_TANKA_SAI       = 3	    'ﾏｽﾀ単価差異
Const P_CON_COL_TEKIYO              = 4	    '摘要
Const P_CON_COL_KIGYO_DENPYO_NO     = 5	    '伝票番号
Const P_CON_COL_DENPYO_KBN          = 6	    '伝票区分
Const P_CON_COL_SHUKKA_DATE         = 7	    '出荷日
Const P_CON_COL_KIGYO_CD            = 8	    '企業CD
Const P_CON_COL_KIGYO_NM            = 9	    '企業名
Const P_CON_COL_TENPO_CD            = 10	'店舗CD
Const P_CON_COL_TENPO_NM            = 11	'店舗名
Const P_CON_COL_BUMON_CD            = 12	'部門CD
Const P_CON_COL_BUMON_NM            = 13	'部門名
Const P_CON_COL_SHIIRESAKI_CD       = 14	'仕入先CD
Const P_CON_COL_SHIIRESAKI_NM       = 15	'仕入先名
Const P_CON_COL_SHUKKA_KINGAKU      = 16	'出荷金額
Const P_CON_COL_JISHA_DENPYO_NO     = 17	'自社伝票番号
Const P_CON_COL_SHIIRE_BIKO         = 18	'仕入伝票備考
Const P_CON_COL_URIAGE_BIKO         = 19	'売上伝票備考
Const P_CON_COL_ZAIKO_KANRI_FLG     = 20	'在庫管理制御ﾌﾗｸﾞ
Const P_CON_COL_KAIKAKESHIME_FLG    = 21	'買掛締制御ﾌﾗｸﾞ
Const P_CON_COL_DENPYOSEIGYO_FLG    = 22	'伝票制御ﾌﾗｸﾞ
Const P_CON_COL_PICKING_DATE        = 23	'ﾋﾟｯｷﾝｸﾞ日
Const P_CON_COL_DENPYO_KIHYO        = 24	'伝票起票
Const P_CON_COL_HAISO_PATTERN_NM    = 25	'配送ﾊﾟﾀｰﾝ名
Const P_CON_COL_EIGYOSHO_NM         = 26	'営業所名
Const P_CON_COL_HACCHU_KBN_TAISHO   = 27	'発注区分対象
Const P_CON_COL_HACCHUSHO_KEN_BAN   = 28    '発注書兼納品書番号

'-- 明細結果一覧データ(マスタ単価反映)
Const P_CON_COL_MST_KIGYO_CD                = 0	    '企業CD
Const P_CON_COL_MST_DENPYO_NO               = 1	    '企業伝票番号
Const P_CON_COL_MST_TAX_KBN                 = 2	    '消費税区分
Const P_CON_COL_MST_TAX_HASUU_KETA          = 3	    '消費税端数桁数
Const P_CON_COL_MST_TAX_HASUU_KBN           = 4	    '消費税端数処理区分
Const P_CON_COL_MST_TANKA_HANEI_KBN         = 5	    '単価自動反映区分
Const P_CON_COL_MST_FC_KBN                  = 6	    'FC区分
Const P_CON_COL_MST_SHUKKA_DATE             = 7	    '出荷日
Const P_CON_COL_MST_GYO_NO                  = 8	    '行番号
Const P_CON_COL_MST_HONBU_PRICE             = 9	    '本部売価
Const P_CON_COL_MST_TENPO_PRICE             = 10	'店舗売価
Const P_CON_COL_MST_SOUBA_KBN               = 11	'相場品区分
Const P_CON_COL_MST_HONBU_PRICE_OLD_U       = 12	'S_売上伝票MF.売上単価
Const P_CON_COL_MST_TENPO_PRICE_OLD_U       = 13	'S_売上伝票MF.店舗売上単価
Const P_CON_COL_MST_URIAGE_SUURYO           = 14	'売上数量
Const P_CON_COL_MST_KENPIN_FLG              = 15	'検品ﾌﾗｸﾞ
Const P_CON_COL_MST_HONBU_PRICE_OLD_Y       = 16	'S_入出荷予定伝票MF.仕入単価
Const P_CON_COL_MST_TENPO_PRICE_OLD_Y       = 17	'S_入出荷予定伝票MF.店舗仕入単価
Const P_CON_COL_MST_SHIME_DATE              = 18	'最大買掛締年月日
Const P_CON_COL_MST_HASUU_KETA              = 19	'端数桁数
Const P_CON_COL_MST_HASUU_KBN               = 20	'端数処理区分
Const P_CON_COL_MST_SHOHIZEI_RITU           = 21	'S_入出荷予定伝票ｻﾌﾞHF.消費税率

Dim apstrPaddin_Top

Const P_CON_LABEL_KAIKAKEJIME   = "買掛締済"
Const P_CON_LABEL_DENPYO_SEIGYO = "伝票制御設定により違算となるため"

'【項目説明】
'不要
%>
