<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.1.14  新規作成 by 内田
'*              : Rev 14.8.5   タイムアウトの不具合対応3 by 福岡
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
Const P_CON_TITLE_BROWSER = "トータルピッキングリスト"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle_Title

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 10001	'サブタイトルID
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
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_MASTER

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

Const P_CON_MEISAI_RESULT_SUCCESS	= 1	'処理成功
Const P_CON_MEISAI_RESULT_DATA_NONE	= 2	'データ無し
Const P_CON_MEISAI_RESULT_ERROR		= 3	'処理エラー

'表示条件
Const P_CON_JYOKEN_TENPO            = 0 '店舗別
Const P_CON_JYOKEN_SHOKUZAI         = 1 '食材別
Const P_CON_JYOKEN_BUNRUI           = 2 '分類別

'出力区分
Const P_CON_OUTPUTKBN_KIGYO         = 0 '企業単位
Const P_CON_OUTPUTKBN_TENPO         = 1 '店舗単位
Const P_CON_OUTPUTKBN_KIGYOALL      = 2 '全企業

'日付指定
Const P_CON_HIDUKE_NOHINBI          = 0 '納品日指定
Const P_CON_HIDUKE_HACCHUBI         = 1 '発注日指定
Const P_CON_HIDUKE_PICKINGBI        = 2 'ﾋﾟｯｷﾝｸﾞ日指定

'ロケーション
Const P_CON_LOCATION_OFF            = 0 '非表示
Const P_CON_LOCATION_HEADER         = 1 '表示(ヘッダ)
Const P_CON_LOCATION_MEISAI         = 2 '表示(明細)

'表示単位
Const P_CON_TANI_TANKA              = 0 '単価単位
Const P_CON_TANI_HACCHU             = 1 '発注単位

'伝票発行
Const P_CON_DENPYO_YET              = 0 '未出力分のみ
Const P_CON_DENPYO_ALL              = 1 '全件(出力済み含む)

'配送ﾊﾟﾀｰﾝ改ページ
Const P_CON_PAGE_BREAK_OFF          = 1 '配送ﾊﾟﾀｰﾝごとに改ページしない 
Const P_CON_PAGE_BREAK_ON           = 0 '配送ﾊﾟﾀｰﾝごとに改ページする

'WHERE句作成時処理モード
Const P_CON_MODE_INS_SVJ            = 1 'SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ登録時 
Const P_CON_MODE_INS_TBL            = 2 'S_入出荷予定伝票発行HF登録時
%>
