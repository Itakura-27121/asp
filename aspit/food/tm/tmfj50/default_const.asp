<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.5.21 新規作成 by 末永
'*              : Rev 17.2.8  No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'************************************************************************

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TM_CSS '画面に合わせて'
    apstrProgramCss = "../tmfj50/default.css?20170208a"
    apstrProgramJs  = "../tmfj50/default.js?20150521a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "メール受信設定マスタ"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13040
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION							（[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI							（[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO							（[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION					（[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	（[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【ログオン仕入先CDorログイン企業CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CDorログイン店舗CD】
Dim apintLogonEigyoshoCd
apintLogonEigyoshoCd	= cfTryCInt(Trim(Session("wk_BrcCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))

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

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面


'【区分値】

'【結果コード】
Const P_CON_RESULT_CODE_KANKYO_MASTER_NONE  = 200       '売上ポータルに出力する項目が設定されていません。先に売上ポータル出力項目の設定を行ってください。

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+1)

'【業務区分】
Const P_CON_KBN_GYOMU_JUCHU_OSHIRASE	= 0 '受注お知らせ
Const P_CON_KBN_GYOMU_KEIJIBAN			= 1 '掲示板の投稿
Const P_CON_KBN_GYOMU_SHOKUZAI_SHONIN	= 2 '食材承認却下
Const P_CON_KBN_GYOMU_SHOKUZAI_HACCHU	= 3 '発注コメント
Const P_CON_KBN_GYOMU_URIAGE_MAIL	    = 4 '売上報告メール


'【更新区分】
Const P_CON_KBN_MASTER_INSERT		= 0	'新規登録
Const P_CON_KBN_MASTER_UPDATE		= 1 '修正
Const P_CON_KBN_MASTER_DELETE		= 2 '削除
Const P_CON_KBN_MASTER_COPY			= 3 '複写登録

'【選択条件区分】
Const P_CON_KBN_SELECT_EIGYOSHO		= 1 '営業所
Const P_CON_KBN_SELECT_TENPO		= 2	'店舗

'【送信タイミング】
Const P_CON_KBN_SENDING_ALLTIME		= 0 '常時
Const P_CON_KBN_SENDING_JUCHU		= 1 '受注有時

'【食材明細表示区分】
Const P_CON_KBN_SHOKUZAI_MEISAI_DISPLAY_OFF	= 0 '食材明細表示なし
Const P_CON_KBN_SHOKUZAI_MEISAI_DISPLAY_ON	= 1 '食材明細表示あり

'【受注明細表示区分】
Const P_CON_KBN_JUCHU_MEISAI_DISPLAY_OFF	= 0 '受注明細表示なし
Const P_CON_KBN_JUCHU_MEISAI_DISPLAY_ON		= 1 '受注明細表示あり


'【店舗区分】
Const P_CON_KBN_TENPO_ALL		    = 1 '全ての店舗
Const P_CON_KBN_TENPO_SELECT	    = 2	'店舗指定

'【並び順】
Const P_CON_KBN_SORT_TENPO		    = 1 '店舗CD順
Const P_CON_KBN_SORT_GYOTAI_TENPO	= 2 '業態CD、店舗CD順
Const P_CON_KBN_SORT_CHIKU_TENPO	= 3 '地区CD、店舗CD順

'【総合計出力】
Const P_CON_KBN_SOGOKEI_OFF		    = 0 'しない
Const P_CON_KBN_SOGOKEI_ON		    = 1 'する

'【小計出力】
Const P_CON_KBN_SHOKEI_OFF		    = 0 'しない
Const P_CON_KBN_SHOKEI_ON		    = 1 'する


'【出力方法】
Const P_CON_KBN_OUTPUT_MAIL		    = 1 'メール本文
Const P_CON_KBN_OUTPUT_PDF		    = 2 'PDF添付

'【選択区分】
Const P_CON_KBN_SELECT_ALL		    = 1 '全て
Const P_CON_KBN_SELECT_ON		    = 2 '有り
Const P_CON_KBN_SELECT_OFF		    = 3 '無し


'【出力項目選択最大値】
Const P_CON_OUTPUT_MAX		        = 7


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
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA


%>
