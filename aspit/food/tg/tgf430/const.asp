<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴	: Rev 13.11.19 新規作成 by 成尾
'*				: Rev 15.2.11 在庫照会からの遷移機能追加 by 末永
'*				: Rev 16.3.2   No.15_068 配送部門の振替伝票制御 by 江崎
'*				: Rev 22.4.11   No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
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
Const P_CON_TITLE_BROWSER = "振替伝票"	'ブラウザのタイトルバーに表示されるタイトル

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
'apstrComType		 = Trim(Session("ComType"))
apstrComType		 = Trim(Session("wk_ComType"))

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
Dim apLogonTenpoCd
apLogonTenpoCd = Trim(Session("wk_BrcCd"))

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
Const P_CON_SHORI_MODE_JOUKEN = 0	'検索条件設定画面
Const P_CON_SHORI_MODE_MEISAI = 1	'登録/更新画面表示
Const P_CON_SHORI_MODE_RETURN = 2  '検索条件設定画面へ遷移（最後に検索実行したタイミングの情報を表示）


'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー

'棚卸実施区分
Const P_CON_TANAOROSHI_JISSHI_KBN_BUMON	= 1
Const P_CON_TANAOROSHI_JISSHI_KBN_TENPO	= 2

'食材検索レイヤ用
'--半製品区分
Const P_CON_HANSEIHIN_KBN_ALL			= 0
Const P_CON_HANSEIHIN_KBN_SHOKUZAI		= 1
Const P_CON_HANSEIHIN_KBN_HANSEIHIN		= 2

'--発注仕入取扱食材
Const P_CON_HACCHUU_SHIIRE_SHOKUZAI_TORIATSUKAICHUU = 0
Const P_CON_HACCHUU_SHIIRE_SHOKUZAI_ALL				= 1
Const P_CON_HACCHUU_SHIIRE_SHOKUZAI_SHUURYOU		= 2

'--M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞ
Const G_CON_FURIKAE_HONBUTANKA_HYOUJI_NOT_SEIGYO = 0  '本部単価の表示制御無し　
Const G_CON_FURIKAE_HONBUTANKA_HYOUJI_SEIGYO     = 1  '本部単価の表示制御有り


'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 5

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
'コマンドボタン
Const P_CON_IMG_CMD_PATTERN = "../tgf430/images/cmd_pattern.gif"	'パターン設定
Const P_CON_IMG_CMD_SHOHIN  = "../tgf430/images/cmd_shohin.gif"	'商品検索

'【食材コード値】
'食材ｺｰﾄﾞ
Const P_CON_MEISAI_NYURYOKUHOUHOU_SYOKUZAI 		= 1	'食材/半製品
Const P_CON_MEISAI_NYURYOKUHOUHOU_MENU		= 2	'メニュー

'【検索条件区分値】
'-- 食材ｺｰﾄﾞ
Const P_CON_MEISAI_SYOKUZAI_VALUE 		= 1	'-- 値指定
Const P_CON_MEISAI_SYOKUZAI_VALUES		= 2	'-- 複数指定
Const P_CON_MEISAI_SYOKUZAI_FRONTMATCH	= 3	'-- 前方一致
Const P_CON_MEISAI_SYOKUZAI_FANGE		= 4	'-- 範囲指定

'表示件数初期値
Const P_CON_SEL_COUNT_DEFAULT = 15

'食材検索レイヤ表示件数初期値
Const P_CON_SEL_COUNT_DEFAULT_SHOKUZAI_LAYER = 5

'表示順初期値
Const P_CON_RAD_SORT_DEFAULT = 1

'【配送部門表示制御フラグ】
Dim apHaisouFurikaeTenpoFlg                  '配送部門振替店舗制御フラグ
Dim apHaisouFurikaeShokuzaiFlg               '配送部門振替食材制御フラグ

%>
