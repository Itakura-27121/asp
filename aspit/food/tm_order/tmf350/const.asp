<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.9.26 新規作成 by 安田
'*              : Rev 16.2.22 No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "店舗仕入先選択マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13007
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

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
Const P_CON_SHORI_MODE_MEISAI = 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_COPY = 2	'パターン設定


'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS = 1	'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    = 2	'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   = 3	'処理エラー


'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【レイヤーの列INDEX】
Const P_CON_SETTEI_KIJUN_CD = 0
Const P_CON_SETTEI_KIJUN_NM = 1
Const P_CON_EIGYOUSYO_NM = 2
Const P_CON_YUUEN_JUNI = 3
Const P_CON_JIDOU_KENPIN = 4
Const P_CON_TORIHKI_END = 5
Const P_CON_SENTAKU = 6
Const P_CON_SAKUJO_HITAISYOU = 7

'【TB更新・削除の列INDEX】
Const P_CON_KIGYOU_CD = 0
Const P_CON_TENPO_CD = 1
Const P_CON_SIIRESAKI_CD = 2
Const P_CON_YUUSEN_JUNI = 3
Const P_CON_JIDOU_KENPIN_KUBUN = 4
Const P_CON_TORIHIKI_SYUURYOUBI = 5

'【店舗INDEX】
Const P_CON_SELECT_TENPO_CD = 0
Const P_CON_SELECT_TENPO_NM = 1
Const P_CON_HIMO_SHIIRESAKI_CD = 2
Const P_CON_SAKUZYOHITAISYOU = 3

'【最初の1件目データ】
Const P_CON_FIRST_DATE = 0

'【複写登録：追加・削除予定炎数INDEX】
Const P_CON_TUIKA_KENSU = 0
Const P_CON_SAKUJO_KENSU = 1

'【L_ログ用】
CONST P_CON_INS_UPD_DEL = 1		'登録・更新・削除

'【仕入先：企業のみで絞り込む】
Const P_CON_FlAG_ONLY_KIGYO = 1

'画面スタート区分
Dim aplngRequest_StartMode
Const P_CON_START_MODE_NORMAL           = 1   '通常
Const P_CON_START_MODE_SENNI            = 2   '画面遷移

'【画像パス】
Const P_CON_IMG_ARROW				= "../tmf350/images/syokuzaichangearrow.gif"	'矢印
%>
