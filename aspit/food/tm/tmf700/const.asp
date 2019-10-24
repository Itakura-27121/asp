<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.1.28 新規作成 by tamura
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
Const P_CON_TITLE_BROWSER = "営業所間取引設定マスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13015
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
'不要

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
Const P_CON_SHORI_MODE_MEISAI	 							= 1	'検索画面表示
Const P_CON_SHORI_MODE_SEARCH	 							= 2	'明細画面表示
Const P_CON_SHORI_MODE_PAGE_MOVE         					= 3 'ページ遷移
Const P_CON_SHORI_MODE_UPDATE								= 4 '更新実行
Const P_CON_SHORI_MODE_UPDATE_KIHON							= 5 '基本発注先更新
Const P_CON_SHORI_MODE_UPDATE_PAGE_MOVE						= 6 '更新実行ページ遷移
Const P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_REGIST			= 7 '締設定パターン登録表示時
Const P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_REGIST_REGIST	= 8 '締設定パターン登録登録時
Const P_CON_SHORI_MODE_SHIME_SETTEI_PATTERN_MODIFY			= 9 '締設定パターン修正表示時

'【区分値】
'検索条件
Const P_CON_MEISAI_KENSAKU_SUCCESS 		= 1		'処理成功
Const P_CON_MEISAI_KENSAKU_NONE    		= 2		'データ無し
Const P_CON_MEISAI_KENSAKU_ERROR   		= 3		'処理エラー
Const P_CON_MEISAI_UPDATE_DATA_NONE   	= 4		'アップデートデータ無し
Const P_CON_MEISAI_OTHER_UPDATE_ERROR   = 10	'他ユーザ更新エラー
Const P_CON_DEFAULT_ERRCD_SQLERROR 		= 99  	'SQLエラー
Const P_CON_MEISAI_KENSAKU_ERROR2   	= 5		'処理エラー(表示画面分岐用)

'■締設定パターン情報区分値
Const CON_SHIMEPATTERNCD         					= 0
Const CON_SHIMEPATTERNMEI        				 	= 1
Const CON_SHIMEPATTERNREADTIME  					= 2
Const CON_SHIMEPATTERNSHIMEJIKAN				  	= 9
Const CON_SHIMEPATTERNSYUKUJITUJUTYUHAISOFLAG	  	= 16

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 20

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100


'検索区分(コード)
Const P_CON_SEARCH_KUBUN_CODE_SINGLE  = 0	'値指定
Const P_CON_SEARCH_KUBUN_CODE_MULTI   = 1	'複数指定
Const P_CON_SEARCH_KUBUN_CODE_FORWARD = 2	'前方一致
Const P_CON_SEARCH_KUBUN_CODE_RANGE   = 3	'範囲指定

'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 1000

'【設定対象】
Const P_CON_SHORI_MODE_HACHU	 = 0	'設定対象 自社⇒発注先仕入先
Const P_CON_SHORI_MODE_SHIIRE	 = 1	'設定対象 発注元仕入先⇒自社
Dim apstrSetteiTaisyoMongonHachu
Dim apstrSetteiTaisyoMongonShiire
if Session("wk_BrcCD") = 0 then
	apstrSetteiTaisyoMongonHachu     = "自社（営業所無し）⇒発注先仕入先"
	apstrSetteiTaisyoMongonShiire    = "発注元仕入先⇒自社（営業所無し）"
else
	apstrSetteiTaisyoMongonHachu     = "自社（" & Session("wk_BrcName") & "）⇒発注先仕入先"
	apstrSetteiTaisyoMongonShiire    = "発注元仕入先⇒自社（" & Session("wk_BrcName") & "）"
end if

'取引設定(検索条件)
Const P_CON_SEARCH_KUBUN_TORIHIKISETTEI_ALL     = 0	'全て
Const P_CON_SEARCH_KUBUN_TORIHIKISETTEI_EXISTS  = 1	'有り
Const P_CON_SEARCH_KUBUN_TORIHIKISETTEI_NONE    = 2	'無し


'【画像パス】
Const P_CON_IMG_BTN_PAGE_PREV_UPDATE  = "../tmf700/images/page_prev_update.gif"	'更新して前へ
Const P_CON_IMG_BTN_PAGE_NEXT_UPDATE  = "../tmf700/images/page_next_update.gif"	'更新して次へ
Const P_CON_IMG_BTN_SENTAKU           = "../tmf700/images/sentaku.gif"			'選択
Const P_CON_IMG_BTN_SENTAKU_ON        = "../tmf700/images/sentaku_on.gif"		'選択on
Const P_CON_IMG_BTN_KAIJO             = "../tmf700/images/kaijo.gif"			'解除
Const P_CON_IMG_BTN_KAIJO_ON          = "../tmf700/images/kaijo_on.gif"			'解除on
Const P_CON_IMG_BTN_HANEI             = "../tmf700/images/hanei.gif"			'反映
Const P_CON_IMG_BTN_SYUSEI            = "../tmf700/images/syusei.gif"			'修正
Const P_CON_IMG_BTN_SYUSEI_ON         = "../tmf700/images/syusei_on.gif"		'修正on

'【送信方法リスト(自社⇒発注先)】
Dim aparrConstSoshinhohoHachu(2)
aparrConstSoshinhohoHachu(0) = 1	'FAX
aparrConstSoshinhohoHachu(1) = 2	'MAIL
aparrConstSoshinhohoHachu(2) = 9	'手動
Dim aparrConstSoshinhohoHachuDisp(2)
aparrConstSoshinhohoHachuDisp(0) = "FAX"
aparrConstSoshinhohoHachuDisp(1) = "MAIL"
aparrConstSoshinhohoHachuDisp(2) = "手動"

'【送信方法リスト(発注先⇒自社)】
Dim aparrConstSoshinhohoShiire(2)
aparrConstSoshinhohoShiire(0) = 1	'FAX
aparrConstSoshinhohoShiire(1) = 2	'MAIL
aparrConstSoshinhohoShiire(2) = 0	'送信不要
Dim aparrConstSoshinhohoShiireDisp(2)
aparrConstSoshinhohoShiireDisp(0) = "FAX"
aparrConstSoshinhohoShiireDisp(1) = "MAIL"
aparrConstSoshinhohoShiireDisp(2) = "送信不要"

CONST P_CON_INS_UPD_DEL = 1						'登録・更新・削除
%>
