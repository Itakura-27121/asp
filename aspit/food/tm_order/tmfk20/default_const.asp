<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.2.8 新規作成 by 八太
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 18.10.16 No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 22.6.8   V2A9-488 トーホー様買掛システム（1次フェーズ）店舗毎単価対応 by 廣瀬
'************************************************************************

'【ポータルシステムID】
Dim aplngConst_SystemPortalId
aplngConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TM_CSS '画面に合わせて'
    apstrProgramCss = "../tmfk20/default.css?20141211a"
    apstrProgramJs  = "../tmfk20/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "食材設定状況確認"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 14008
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
apstrComType    = Trim(Session("ComType"))
apstrWkComType  = Trim(Session("wk_ComType"))
apblnIsAspit    = (apstrComType = CON_ASPIT)
apblnIsTenpo    = (apstrWkComType = CON_TENPO)

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)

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
Dim aplngTenpoKbn
aplngTenpoKbn = G_CON_TENPO_KBN_ALL

'ローカル画像
Const P_CON_IMG_REFRESH_LAYER       = "../tmfk20/images/RefreshMyLayer.gif"
Const P_CON_IMG_GOTO_EVERY_FUNCTION = "../tmfk20/images/GotoEveryFunction.gif"
Const P_CON_IMG_TAB_SHOKUZAI_USED   = "../tmfk20/images/tab_view_shokuzai_on.gif"
Const P_CON_IMG_TAB_SHOKUZAI_NOUSE  = "../tmfk20/images/tab_view_shokuzai_off.gif"
Const P_CON_IMG_TAB_GYOTAI_USED     = "../tmfk20/images/tab_view_gyotai_on.gif"
Const P_CON_IMG_TAB_GYOTAI_NOUSE    = "../tmfk20/images/tab_view_gyotai_off.gif"
Const P_CON_IMG_TAB_TENPO_USED      = "../tmfk20/images/tab_view_tenpo_on.gif"
Const P_CON_IMG_TAB_TENPO_NOUSE     = "../tmfk20/images/tab_view_tenpo_off.gif"

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面

'【検索モード】
Const P_CON_SEARCH_MODE_SEARCH          = 0 '検索
Const P_CON_SEARCH_MODE_DONWLOAD        = 1 'ダウンロード

'【区分値】
'初回検索区分
Const P_CON_SEARCH_MODE_NORMAL        = 0   '通常（検索なし）
Const P_CON_SEARCH_MODE_EXECUTE       = 1   '検索あり

'画面スタート区分
Const P_CON_START_MODE_NORMAL         = 0   '通常（画面遷移）
Const P_CON_START_MODE_NEW_WINDOW     = 2   '新規画面ポップアップ

'表示の区分
Const P_CON_DISPLAY_SHOKUZAI_BASE     = 1   '食材基準
Const P_CON_DISPLAY_GYOTAI_BASE       = 2   '業態基準
Const P_CON_DISPLAY_TENPO_BASE        = 3   '店舗基準
'パラメータの表示の区分
Const P_CON_REQUEST_GYOTAI_BASE       = 0   '業態基準
Const P_CON_REQUEST_TENPO_BASE        = 1   '店舗基準
Const P_CON_REQUEST_NOEXIST           = 9   '未設定

'表示順
Const P_CON_SORT_GYOTAI_TENPO_CD        = 0     '業態CD、店舗CD順
Const P_CON_SORT_CHIKU_TENPO_CD         = 1     '地区CD、店舗CD順
Const P_CON_SORT_TENPO_CD               = 2     '店舗CD順
Const P_CON_SORT_TENPO_NAME             = 3     '店舗名順
Const P_CON_SORT_SHIIRESAKI_NAME        = 4     '仕入先名順
Const P_CON_SORT_SHOKUZAI_CD            = 5     '食材CD順
Const P_CON_SORT_SHOKUZAI_NAME          = 6     '食材名称順
Const P_CON_SORT_DAI_CHU_SHOKUZAI_CD    = 7     '大分類、中分類、食材CD順
Const P_CON_SORT_OB_PRIORITY            = 8     'ｵｰﾀﾞｰﾌﾞｯｸ、優先順位順
Const P_CON_SORT_UPDATE_DATE            = 9     '更新日付順
Const P_CON_SORT_EIGYOSHO_TENPO_CD      = 10    '営業所、店舗順

'FC区分
Const P_CON_FC_KUBUN_DIRECT				 = 0	'直営
Const P_CON_FC_KUBUN_FC					 = 1	'FC
Const P_CON_FC_KUBUN_ALL				 = 9	'全店
'OB区分
Const P_CON_ORDERBOOK_KUBUN_HACCHU		 = 1	'発注用オーダーブック
Const P_CON_ORDERBOOK_KUBUN_ZAIKO		 = 2	'在庫用オーダーブック
Const P_CON_ORDERBOOK_KUBUN_ANY			 = 9	'いずれか
'取引設定有無区分
Const P_CON_TORIHIKI_UMU_KUBUN_EIGYOSHO	 = 1	'自営業所と取引設定有り
Const P_CON_TORIHIKI_UMU_KUBUN_SHIIRESAKI= 2	'自仕入先と取引設定有り
'使用食材設定区分
Const P_CON_SIYO_SHOKUZAI_KUBUN_GYOTAI   = 0    '使用区分：業態
Const P_CON_SIYO_SHOKUZAI_KUBUN_TENPO    = 1    '使用区分：店舗
Const P_CON_SIYO_SHOKUZAI_KUBUN_HYBRID   = 9    '使用区分：複合
'業態基準検索利用不可設定
Const P_CON_GYOTAIBASE_SEARCH_CANNOT_USE = 0    '利用不可
Const P_CON_GYOTAIBASE_SEARCH_CAN_USE    = 1    '利用可
'発注・仕入、在庫・棚卸
Const P_CON_TENPO_CONDITION_HACCHU_ZAIKO_ALL    = 0     '全
Const P_CON_TENPO_CONDITION_HACCHU_ZAIKO_CANUSE = 1     '利用可能
Const P_CON_TENPO_CONDITION_HACCHU_ZAIKO_NOUSE  = 2     '利用不可
'OB発注、OB在庫
Const P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_ALL         = 0     '全
Const P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_REGISTER    = 1     '登録のみ
Const P_CON_TENPO_OB_CONDITION_HACCHU_ZAIKO_NOTREGISTER = 2     '未登録のみ
'出力条件
Const P_CON_OUTPUT_CONDITION_SHOKUZAI        = 0    '出力条件：食材
Const P_CON_OUTPUT_CONDITION_OB_AND_SHOKUZAI = 1    '出力条件：オーダーブック、食材
'半製品区分
Const P_CON_HANSEIHIN_KUBUN_OFF             = 0     '半製品でない
Const P_CON_HANSEIHIN_KUBUN_ON              = 1     '半製品
'仕入先リストの絞込条件
Const P_CON_FLAG_REFINE_ONLY_KIGYO          = 1     '企業のみで絞り込む
'承認ステータス値
Const P_CON_APPROVAL_STATUS_NEW         = 0
Const P_CON_APPROVAL_STATUS_UPDATE      = 1
Const P_CON_APPROVAL_STATUS_APPROVE     = 2
Const P_CON_APPROVAL_STATUS_CONFIRM     = 3
Const P_CON_APPROVAL_STATUS_1ST_APPROVE_NEW = 4
Const P_CON_APPROVAL_STATUS_1ST_APPROVE_UPD = 5
Const P_CON_APPROVAL_STATUS_REJECT_1ST_APPROVE_NEW = 6
Const P_CON_APPROVAL_STATUS_REJECT_1ST_APPROVE_UPD = 7
Const P_CON_APPROVAL_STATUS_REJECT_NEW  = 8
Const P_CON_APPROVAL_STATUS_REJECT_UPD  = 9
'店舗単価
Const P_CON_TENPO_TANKA_VALUE_OFF   = 0     '店舗単価使用設定：使用しない
Const P_CON_TENPO_TANKA_VALUE_ON    = 1     '店舗単価使用設定：使用する
'店舗仕入単価設定区分
Const P_CON_TENPO_SIIRE_TANKA_VALUE_NOTHING                 = 0     '設定なし
Const P_CON_TENPO_SIIRE_TANKA_VALUE_KIGYO_ON_GYOSHA_NONE    = 1     '企業設定（業者閲覧不可）
Const P_CON_TENPO_SIIRE_TANKA_VALUE_KIGYO_ON_GYOSHA_VIEW    = 2     '企業設定（業者閲覧可）
Const P_CON_TENPO_SIIRE_TANKA_VALUE_GYOSHA_ON               = 3     '業者設定



Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim aplngLogonEigyoshoCd
aplngLogonEigyoshoCd	= cfTryCLng(Trim(Session("wk_BrcCd")), 0)

'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+1)

'検索結果ステータス値
Const P_CON_RESULT_CODE_MAXCOUNT_OVER_SEARCH   = 1009   '最大件数超えエラー（検索）
Const P_CON_RESULT_CODE_CSV_DOWNLOAD_OK        = 2001   'CSVダウンロード終了
Const P_CON_RESULT_CODE_MAXCOUNT_OVER_DOWNLOAD = 2009   '最大件数超えエラー（ダウンロード）

'検索時処理可能件数
Const P_CON_MAX_VALUE_SEARCH    = 5000              '検索時処理可能件数
Const P_CON_MAX_VALUE_DOWNLOAD  = 100000            'ダウンロード時処理可能件数
'Const P_CON_MAX_VALUE_SEARCH    = 5              '検索時処理可能件数（テスト用）
'Const P_CON_MAX_VALUE_DOWNLOAD  = 10            'ダウンロード時処理可能件数（テスト用）

'CSVダウンロードのタイムアウト値（10万件に耐えれるだけの時間設定）
Const P_CON_SQLTIMEOUT_CSVDL    = 600           '600秒

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

Const P_CON_CSSCLASS_HIGHLIGHT_RED  = " cell_highlight_red "
Const P_CON_CSSCLASS_FIELD_GRAY     = " cell_field_gray "

Const P_CON_TENPO_SIIRESAKI_EXIST    = "有"
Const P_CON_TENPO_SIIRESAKI_NOTEXIST = "無し"

'【承認ステータス名称（明細表示用）】
Dim aparrApproveStatusName(9)
    aparrApproveStatusName(0) = "未承認（新規）"
    aparrApproveStatusName(1) = "未承認（更新）"
    aparrApproveStatusName(2) = ""
    aparrApproveStatusName(3) = ""
    aparrApproveStatusName(8) = "却下（新規）"
    aparrApproveStatusName(9) = "却下（更新）"
'【承認ステータス名称（検索条件表示、詳細表示用）】
Dim aparrApproveStatusNameJyoken(9)
    aparrApproveStatusNameJyoken(0) = "未承認（新規）"
    aparrApproveStatusNameJyoken(1) = "未承認（更新）"
    aparrApproveStatusNameJyoken(2) = "承認済"
    aparrApproveStatusNameJyoken(3) = "チェック済"
    aparrApproveStatusNameJyoken(4) = "一次承認済（新規）"
    aparrApproveStatusNameJyoken(5) = "一次承認済（更新）"
    aparrApproveStatusNameJyoken(6) = "差し戻し（新規）"
    aparrApproveStatusNameJyoken(7) = "差し戻し（更新）"
    aparrApproveStatusNameJyoken(8) = "却下（新規）"
    aparrApproveStatusNameJyoken(9) = "却下（更新）"

'【仕入先使用文言】
Const P_CON_SIIRESAKI_ADD_HAISO     = "（配送）"
Const P_CON_SIIRESAKI_ADD_NOSET     = "（設定無し）"

'【使用食材設定区分文言】
Dim aparrUseShokuzaiName(9)
    aparrUseShokuzaiName(0) = "業態"
    aparrUseShokuzaiName(1) = "店舗"
    aparrUseShokuzaiName(9) = "複合"

'【業態店舗不使用文言】
Const P_CON_SHOKUZAI_NOUSE_DOUBLE      = "使用不可"
Const P_CON_SHOKUZAI_NOUSE_GYOTAI_ONLY = "業態使用不可"
Const P_CON_SHOKUZAI_NOUSE_TENPO_ONLY  = "店舗使用不可"
Const P_CON_SHOKUZAI_NOUSE_A_PORTION   = "一部使用不可"

'【店舗・仕入先設定無し文言】
Const P_CON_TENPO_SHIIRESAKI_NONE     = "設定無し"

'【食材仕入先設定】
Const P_CON_SHOKUZAI_SHIIRESAKI_NONE  = "設定無し"

'【業態表示時店舗終了日有り文言】
Const P_CON_END_A_PORTION_OF_TENPO          = "一部店舗設定有"
Const P_CON_END_A_PORTION_OF_TENPO_TANKA    = "一部店舗単価設定有"

'【OB登録】
Const P_CON_OB_REGISTRATION_EXISTS    = "有"

'【OB登録（詳細レイヤ用）】
Const P_CON_OB_DETAIL_OK_MARK       = "○"
Const P_CON_OB_DETAIL_X_MARK        = "×"

'【食材詳細情報（詳細レイヤ用）】
Const P_CON_SHOKUZAI_DETAIL_SIIRESAKI_ARI       = "設定有"
Const P_CON_SHOKUZAI_DETAIL_SIIRESAKI_OTHER     = "他食材に設定済"
Const P_CON_SHOKUZAI_DETAIL_SIIRESAKI_NOTHING   = "設定無し"

'【店舗売価後ろ付加文字（詳細レイヤ用）】
Dim aparrTenpoBaikaSuffix(2)
    aparrTenpoBaikaSuffix(0) = "％ＵＰ"
    aparrTenpoBaikaSuffix(1) = "円ＵＰ"
    aparrTenpoBaikaSuffix(2) = "円（固定）"

'【店舗単価設定区分（詳細レイヤ用）】
Const P_CON_TENPO_TANKA_STRING_OFF      = "使用しない"  '店舗単価使用設定：使用しない
Const P_CON_TENPO_TANKA_STRING_ON       = "使用する"    '店舗単価使用設定：使用する
Const P_CON_TENPO_TANKA_STRING_ICHIBU   = "一部設定有"  '店舗単価使用設定：業態検索で該当店舗がある場合

Const P_CON_TENPO_TANKA_SETTEI_OFF      = "設定無し"    '単価設定区分価格設定
Const P_CON_TENPO_TANKA_SETTEI_ON       = "設定有"      '単価設定区分価格設定
Const P_CON_TENPO_TANKA_SETTEI_ICHIBU   = "一部設定有"  '単価設定区分価格設定

Dim aparrHasuKetasu(3)              '端数桁数
    aparrHasuKetasu(0) = ""
    aparrHasuKetasu(1) = "１円"
    aparrHasuKetasu(2) = "小数第１位"
    aparrHasuKetasu(3) = "小数第２位"

Dim aparrHasuShoriKubun(3)          '端数処理区分
    aparrHasuShoriKubun(0) = ""
    aparrHasuShoriKubun(1) = "切捨て"
    aparrHasuShoriKubun(2) = "四捨五入"
    aparrHasuShoriKubun(3) = "切上げ"


'【メッセージ】
Const P_CON_MSG_DENIED_TENPO = "本部または仕入先のユーザーでアクセスしてください。"
Const P_CON_MSG_NOTEXIST_KIGYO_MASTER = "選択中の食材は企業食材マスタの設定が無いため使用可否・取扱終了設定ができません。食材情報は引き継がずに遷移しますがよろしいですか？"
Const P_CON_MSG_GYOTAI_CANNOT_USE     = "業態基準での設定ができません。\n店舗基準の設定画面に遷移しますがよろしいですか？"

'【詳細確認レイヤの各種「備考」文言】
'１つめの枝番は、それぞれのヘッダタイトルでの表示順
'２つめの枝番は、１つのセル内に複数行ある場合の連番
Const P_CON_HONBU_SHOKUZAI_TENPO_SIIRESAKI_LINK_0_0 = "・「店舗と仕入先選択」が「無し」の場合は店舗から発注ができません"
Const P_CON_HONBU_SHOKUZAI_TENPO_SIIRESAKI_LINK_0_1 = "・取引を終了させる場合は同画面にある「取引終了日」をご入力ください"

Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_0 = "・未承認の場合、発注画面への食材情報の反映がされません"
Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_1 = "＊変更する際はアスピットまでご連絡ください"
Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_2_0 = "・業態別、店舗別に食材利用可否を設定できます"
Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_2_1 = "・「使用不可」の場合、対象の店舗では該当商品を使用できません"
Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_3_0 = "・食材取扱開始日を基準に発注画面、伝票登録画面に食材が表示されます"
Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_CONFIG_3_1 = "・取扱終了日を入力すると発注ができなくなります"

Const P_CON_HONBU_SHOKUZAI_GYOTAI_TENPO_SHOKUZAI_END_0_0 = "・業態、店舗ごとに「発注・仕入」の終了日、「在庫」の終了日を設定できます"
Const P_CON_HONBU_SHOKUZAI_GYOTAI_TENPO_SHOKUZAI_END_0_1 = "・「発注・仕入」の取扱終了日を入力すると棚卸画面のみで食材が表示されます"

Const P_CON_HONBU_SHOKUZAI_ORDERBOOK_0 = ""

Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_DETAIL_0 = "・1つの企業食材コードに対して複数の仕入先食材が紐付いている場合は「設定有」または「他食材に設定済」と表示されます"
Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_DETAIL_1 = ""
Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_DETAIL_2 = ""
Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_DETAIL_3 = ""
Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_DETAIL_4 = ""
Const P_CON_HONBU_SHOKUZAI_SHOKUZAI_DETAIL_5 = ""

Const P_CON_HONBU_SHOKUZAI_TENPO_TANKA_0_0 = "・食材マスタの「店舗単価」を店舗別で設定できます"
Const P_CON_HONBU_SHOKUZAI_TENPO_TANKA_0_1 = "＊設定が必要な場合はアスピットまでご連絡ください"
Const P_CON_HONBU_SHOKUZAI_TENPO_TANKA_1 = "・「設定有」の場合、店舗価格マスタまたは店舗売価に登録してる金額を仕入先へ表示します"
Const P_CON_HONBU_SHOKUZAI_TENPO_TANKA_2 = "・店舗売価から更に金額を変更させる際に設定を行います"

Const P_CON_HONBU_HANSEIHIN_SHOKUZAI_CONFIG_0 = "＊変更する際はアスピットまでご連絡ください"
Const P_CON_HONBU_HANSEIHIN_SHOKUZAI_CONFIG_1_0 = "・業態別、店舗別に食材利用可否を設定できます"
Const P_CON_HONBU_HANSEIHIN_SHOKUZAI_CONFIG_1_1 = "・「使用不可」の場合、対象の店舗では該当商品を使用できません"
Const P_CON_HONBU_HANSEIHIN_SHOKUZAI_CONFIG_2 = ""

Const P_CON_HONBU_HANSEIHIN_GYOTAI_TENPO_SHOKUZAI_END_0_0 = "・業態、店舗ごとに「発注・仕入」の終了日、「在庫」の終了日を設定できます"
Const P_CON_HONBU_HANSEIHIN_GYOTAI_TENPO_SHOKUZAI_END_0_1 = "・「発注・仕入」の取扱終了日を入力すると棚卸画面のみで食材が表示されます"

Const P_CON_HONBU_HANSEIHIN_ORDERBOOK_0 = ""

Const P_CON_HONBU_HANSEIHIN_SHOKUZAI_DETAIL_0 = ""
Const P_CON_HONBU_HANSEIHIN_SHOKUZAI_DETAIL_1 = ""

Const P_CON_SIIRE_SHOKUZAI_TENPO_SIIRESAKI_LINK_0_0 = "・「店舗と仕入先選択」が「無し」の場合は店舗から発注ができません"
Const P_CON_SIIRE_SHOKUZAI_TENPO_SIIRESAKI_LINK_0_1 = "＊設定変更は外食企業本部へご連絡ください。"

Const P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_0_0 = "・未承認の場合、店舗からの発注や伝票登録ができません"
Const P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_0_1 = "＊未承認の場合は外食企業本部へご連絡ください"
Const P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_1 = "・外食企業が設定している食材利用可否の設定単位です"
Const P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_2_0 = "・「無し」の場合、対象店舗ではこの食材を使用することができません"
Const P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_2_1 = "＊設定の変更が必要な場合は外食企業本部へご連絡ください"
Const P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_3_0 = "・食材取扱開始日より前日付での発注、伝票登録はできません"
Const P_CON_SIIRE_SHOKUZAI_SHOKUZAI_CONFIG_3_1 = "・取扱終了日を入力すると店舗からの発注や伝票登録ができなくなります"

Const P_CON_SIIRE_SHOKUZAI_GYOTAI_TENPO_SHOKUZAI_END_0_0 = "・「発注・仕入」の取扱終了日以降は店舗からの発注や伝票登録ができません"
Const P_CON_SIIRE_SHOKUZAI_GYOTAI_TENPO_SHOKUZAI_END_0_1 = "＊設定が必要な場合は外食企業本部へご連絡ください　"

Const P_CON_SIIRE_SHOKUZAI_ORDERBOOK_0 = ""

Const P_CON_SIIRE_SHOKUZAI_SHOKUZAI_DETAIL_0 = ""
Const P_CON_SIIRE_SHOKUZAI_SHOKUZAI_DETAIL_1 = ""
Const P_CON_SIIRE_SHOKUZAI_SHOKUZAI_DETAIL_2 = ""

Const P_CON_SIIRE_SHOKUZAI_TENPO_TANKA_0 = ""
Const P_CON_SIIRE_SHOKUZAI_TENPO_TANKA_1 = ""
Const P_CON_SIIRE_SHOKUZAI_TENPO_TANKA_2 = ""

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA


'【IDX】
'WM_食材設定状況確認
    Const P_CON_MEISAI_IDX_KIGYO_CD                    = 0    '企業CD
    Const P_CON_MEISAI_IDX_TENPO_CD                    = 1    '店舗CD
    Const P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD           = 2    '企業食材CD
    Const P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD          = 3    '業者食材CD
    Const P_CON_MEISAI_IDX_GYOTAI_CD                   = 4    '業態CD
    Const P_CON_MEISAI_IDX_CHIKU_CD                    = 5    '地区CD
    Const P_CON_MEISAI_IDX_SYOKUZAI_ID                 = 6    '食材ID
    Const P_CON_MEISAI_IDX_TENPO_NAME                  = 7    '店舗名称
    Const P_CON_MEISAI_IDX_SYOKUZAI_NAME               = 8    '食材名称
    Const P_CON_MEISAI_IDX_GYOTAI_NAME                 = 9    '業態名称
    Const P_CON_MEISAI_IDX_HANSEIHIN_KUBUN             = 10   '半製品区分
    Const P_CON_MEISAI_IDX_APPROVE_STATUS              = 11   '承認ステータス
    Const P_CON_MEISAI_IDX_UNIT_PRICE                  = 12   '単価
    Const P_CON_MEISAI_IDX_HONBU_SELL_PRICE            = 13   '本部売価
    Const P_CON_MEISAI_IDX_TENPO_SELL_PRICE            = 14   '店舗売価
    Const P_CON_MEISAI_IDX_COST                        = 15   '単価単位
    Const P_CON_MEISAI_IDX_HACCHU_COST                 = 16   '発注単位
    Const P_CON_MEISAI_IDX_HACCHU_IRISU                = 17   '発注入数
    Const P_CON_MEISAI_IDX_HACCHU_PRICE                = 18   '発注単価
    Const P_CON_MEISAI_IDX_SHIIRESAKI_CD               = 19   '仕入先CD
    Const P_CON_MEISAI_IDX_SHIIRESAKI_NAME             = 20   '仕入先名称
    Const P_CON_MEISAI_IDX_HAISO_BUMON_CD              = 21   '配送部門CD
    Const P_CON_MEISAI_IDX_HAISO_BUMON_NAME            = 22   '配送部門名称
    Const P_CON_MEISAI_IDX_EIGYOSHO_CD                 = 23   '営業所CD
    Const P_CON_MEISAI_IDX_EIGYOSHO_NAME               = 24   '営業所名称
    Const P_CON_MEISAI_IDX_TENPOSIIRESAKI_EXIST_FLAG   = 25   '店舗仕入先選択存在ﾌﾗｸﾞ
    Const P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG          = 26   '業態不使用ﾌﾗｸﾞ
    Const P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG           = 27   '店舗不使用ﾌﾗｸﾞ
    Const P_CON_MEISAI_IDX_END_DATE_SHIIRESAKI         = 28   '仕入先取引終了日
    Const P_CON_MEISAI_IDX_TREAT_START_DATE            = 29   '取扱開始日
    Const P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI     = 30   '取扱終了日_食材ﾏｽﾀ
    Const P_CON_MEISAI_IDX_TREAT_END_DATE_HACCHU       = 31   '取扱終了日_発注仕入
    Const P_CON_MEISAI_IDX_TREAT_END_DATE_ZAIKO        = 32   '取扱終了日_在庫
    Const P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU       = 33   '店舗終了日ﾌﾗｸﾞ_発注
    Const P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO        = 34   '店舗終了日ﾌﾗｸﾞ_在庫
    Const P_CON_MEISAI_IDX_OB_REGISTRATION_FLAG        = 35   'OB登録
    Const P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD            = 36   '発注分類CD
    Const P_CON_MEISAI_IDX_HACCHU_BUNRUI_NAME          = 37   '発注分類名称
    Const P_CON_MEISAI_IDX_KIGYOSHOKUZAI_RELATION_FLAG = 38   '企業食材マスタ関連付けﾌﾗｸﾞ
    Const P_CON_MEISAI_IDX_DAI_BUNRUI_CD               = 39   '大分類CD
    Const P_CON_MEISAI_IDX_CHU_BUNRUI_CD               = 40   '中分類CD
    Const P_CON_MEISAI_IDX_UPDATE_DATE                 = 41   '更新日
    Const P_CON_MEISAI_IDX_DISPLAY_FLAG                = 42   '行番号
    Const P_CON_MEISAI_IDX_PER_TENPO_TANKA_FLAG        = 43   '店舗毎単価フラグ
    Const P_CON_MEISAI_IDX_TENPOSENTAKU_HYOJIJUN       = 44   '表示順（MT_店舗選択表示）
    Const P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_NAME        = 45   '業者食材名称（仕入先ログオン時のみ）
    
'検索条件（M_企業の一部）
    Const P_CON_JYOKEN_KIGYO_CD                        = 0      '企業CD
    Const P_CON_JYOKEN_KIGYO_NAME                      = 1      '企業名称
    Const P_CON_JYOKEN_KIGYO_SHORTNAME                 = 2      '企業略称


'詳細レイヤA1：企業修正
    Const P_CON_KIGYO_SHUSEI_KIGYONAME          = 0         '企業名称
    Const P_CON_KIGYO_SHUSEI_SETTEIKUBUN        = 1         '使用食材設定区分

'詳細レイヤA2：店舗単価使用設定（店舗検索）
    Const P_CON_TENPO_TANAKA_TENPO_IDX_TENPO_NAME       = 0      '店舗名称
    Const P_CON_TENPO_TANAKA_TENPO_IDX_FC_KUBUN         = 1      'FC区分
    Const P_CON_TENPO_TANAKA_TENPO_IDX_FC_KUBUN_TRUTH   = 2      '真FC区分

'詳細レイヤA2：店舗単価使用設定（業態検索）
    Const P_CON_TENPO_TANAKA_GYOTAI_IDX_GYOTAI_NAME  = 0    '業態名称
    Const P_CON_TENPO_TANAKA_GYOTAI_IDX_EXIST_FLAG   = 1    '店舗単価存在ﾌﾗｸﾞ


'詳細レイヤB1-1：企業食材マスタ（半製品）
    Const P_CON_KIGYO_SHOKUZAI_IDX_SHOKUZAI_NAME               = 0  '企業食材名称
    Const P_CON_KIGYO_SHOKUZAI_IDX_HAISO_KUBUN                 = 1  '配送区分
    Const P_CON_KIGYO_SHOKUZAI_IDX_TENPO_CD                    = 2  '店舗CD
    Const P_CON_KIGYO_SHOKUZAI_IDX_TENPO_NAME                  = 3  '店舗名称
    Const P_CON_KIGYO_SHOKUZAI_IDX_START_DATE_HANSEIHIN        = 4  '半製品取扱開始日
    Const P_CON_KIGYO_SHOKUZAI_IDX_END_DATE_HANSEIHIN          = 5  '半製品取扱終了日
    Const P_CON_KIGYO_SHOKUZAI_IDX_START_DATE_NEW_HANSEIHIN    = 6  '新半製品開始日
    Const P_CON_KIGYO_SHOKUZAI_IDX_HANSEIHIN_GENKA             = 7  '半製品原価
    Const P_CON_KIGYO_SHOKUZAI_IDX_START_DATE_NEW_FURIKAETANKA = 8  '新振替単価開始日
    Const P_CON_KIGYO_SHOKUZAI_IDX_FURIKAETANKA                = 9  '振替単価
    Const P_CON_KIGYO_SHOKUZAI_IDX_FURIKAETANKA_TEKIYO_KUBUN   = 10 '振替単価適用区分
    Const P_CON_KIGYO_SHOKUZAI_IDX_HONBU_ZAIKO_TANI            = 11 '本部在庫単位
    Const P_CON_KIGYO_SHOKUZAI_IDX_HONBU_HACCHU_TANI           = 12 '本部発注単位
    Const P_CON_KIGYO_SHOKUZAI_IDX_HONBU_IRISU                 = 13 '本部入数
    Const P_CON_KIGYO_SHOKUZAI_IDX_KIGYOMASTAREXISTFLAG        = 14 '企業食材マスタ存在ﾌﾗｸﾞ
    Const P_CON_KIGYO_SHOKUZAI_IDX_TANKATANI_NAME              = 15 '単価単位名称
    Const P_CON_KIGYO_SHOKUZAI_IDX_HACCHUTANI_NAME             = 16 '発注単位名称

'詳細レイヤB1-2②：食材仕入先設定の設定情報
    Const P_CON_SHOKUZAI_SIIRE_IDX_SIIRESAKI_STARTDAY       = 0      '新仕入先開始日
    Const P_CON_SHOKUZAI_SIIRE_IDX_SHOKUZAI_ID              = 1      '食材ID
    Const P_CON_SHOKUZAI_SIIRE_IDX_SHOKUZAI_ID_EDA          = 2      '食材ID枝番
    Const P_CON_SHOKUZAI_SIIRE_IDX_CHIKU_SETTEI_ON          = 3      '地区設定存在ﾌﾗｸﾞ（業態のみ使用）
    Const P_CON_SHOKUZAI_SIIRE_IDX_TENPO_SETTEI_ON          = 4      '店舗設定存在ﾌﾗｸﾞ（業態のみ使用）
 
'詳細レイヤB1-2③：食材マスタ情報
    Const P_CON_GYOSHA_SHOKUZAI_IDX_KIGYOSHOKUZAICD           =  0     '企業食材CD
    Const P_CON_GYOSHA_SHOKUZAI_IDX_KIGYOSHOKUZAINAME         =  1     '企業食材名称
    Const P_CON_GYOSHA_SHOKUZAI_IDX_GYOSHASHOKUZAICD          =  2     '業者食材CD
    Const P_CON_GYOSHA_SHOKUZAI_IDX_SHIIRESAKICD              =  3     '仕入先CD
    Const P_CON_GYOSHA_SHOKUZAI_IDX_SHIIRESAKINAME            =  4     '仕入先名称
    Const P_CON_GYOSHA_SHOKUZAI_IDX_STATUS                    =  5     '承認ステータス
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HAISOKUBUN                =  6     '配送区分
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HAISOBUMONCD              =  7     '配送部門CD
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HAISOBUMONNAME            =  8     '配送部門名
    Const P_CON_GYOSHA_SHOKUZAI_IDX_STARTDAY                  =  9     '取扱開始日
    Const P_CON_GYOSHA_SHOKUZAI_IDX_ENDDAY                    = 10     '取扱終了日
    Const P_CON_GYOSHA_SHOKUZAI_IDX_TANKASTARTDAY             = 11     '新単価開始日
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HONBUBAIKA                = 12     '本部売価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA                = 13     '店舗売価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_TENPOTANKATEKIYOKUBUN     = 14     '店舗単価適用区分
    Const P_CON_GYOSHA_SHOKUZAI_IDX_TANKATANI                 = 15     '単価単位
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUIRISU               = 16     '発注入数
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUTANI                = 17     '発注単位
	Const P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUTANI_NAME           = 18     '発注単位名称
    Const P_CON_GYOSHA_SHOKUZAI_IDX_SHOKUZAI_ID_2             = 19     '食材ID２価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HONBUBAIKA_2              = 20     '本部売価２価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA_2              = 21     '店舗売価２価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_TENPOTANKATEKIYOKUBUN_2   = 22     '店舗単価適用区分２価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUIRISU_2             = 23     '発注入数２価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUTANI_2              = 24     '発注単位２価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUTANI_NAME_2         = 25     '発注単位２価名称
    Const P_CON_GYOSHA_SHOKUZAI_IDX_SHOKUZAI_ID_3             = 26     '食材ID３価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HONBUBAIKA_3              = 27     '本部売価３価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_TENPOBAIKA_3              = 28     '店舗売価３価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_TENPOTANKATEKIYOKUBUN_3   = 29     '店舗単価適用区分３価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUIRISU_3             = 30     '発注入数３価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUTANI_3              = 31     '発注単位３価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HACCHUTANI_NAME_3         = 32     '発注単位３価名称
    Const P_CON_GYOSHA_SHOKUZAI_IDX_FURIKAETANKASTARTDAY      = 33     '新振替単価開始日
    Const P_CON_GYOSHA_SHOKUZAI_IDX_FURIKAETANKA              = 34     '振替単価
    Const P_CON_GYOSHA_SHOKUZAI_IDX_FURIKAETANKATEKIYOKUBUN   = 35     '振替単価適用区分
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HONBUZAIKOTANI            = 36     '本部在庫単位
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HONBUHACCHUTANI           = 37     '本部発注単位
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HONBUHACCHUTANI_NAME      = 38     '本部発注単位
    Const P_CON_GYOSHA_SHOKUZAI_IDX_HONBUIRISU                = 39     '本部入数
    Const P_CON_GYOSHA_SHOKUZAI_IDX_KIGYOMASTAREXISTFLAG      = 40     '企業食材マスタ存在ﾌﾗｸﾞ
    Const P_CON_GYOSHA_SHOKUZAI_IDX_TENPOSIIRE_TANKASET_KUBUN = 41     '店舗仕入単価設定区分
    Const P_CON_GYOSHA_SHOKUZAI_IDX_TENPOSIIRESAKI_SENTAKU    = 42     '店舗仕入先選択
    Const P_CON_GYOSHA_SHOKUZAI_IDX_END_DATE_TENPO_TORIHIKI   = 43     '店舗取引終了日

'詳細レイヤB1-3：単価、売価取得
    Const P_CON_TANKA_IDX_HONBU_BAIKA                       = 0     '本部売価
    Const P_CON_TANKA_IDX_TENPO_BAIKA                       = 1     '店舗売価
    Const P_CON_TANKA_IDX_TENPOTANKA_TEKIYO_KUBUN           = 2     '店舗単価適用区分（業態のみ）

'詳細レイヤB2：食材使用可否・取扱終了設定関連項目
    Const P_CON_SHOKUZAI_USE_ONOFF_GYOTAI_FLAG              = 0      '業態使用不可ﾌﾗｸﾞ
    Const P_CON_SHOKUZAI_USE_ONOFF_TENPO_FLAG               = 1      '店舗使用不可ﾌﾗｸﾞ
    Const P_CON_SHOKUZAI_USE_ONOFF_GYOTAI_END_DAY_HACCHU    = 2      '業態取扱終了日_発注仕入
    Const P_CON_SHOKUZAI_USE_ONOFF_TENPO_END_DAY_HACCHU     = 3      '店舗取扱終了日_発注仕入
    Const P_CON_SHOKUZAI_USE_ONOFF_GYOTAI_END_DAY_ZAIKO     = 4      '業態取扱終了日_在庫
    Const P_CON_SHOKUZAI_USE_ONOFF_TENPO_END_DAY_ZAIKO      = 5      '店舗取扱終了日_在庫

'詳細レイヤ：OB関連項目
    Const P_CON_OB_IDX_HACCHU_TENPO         = 0     '発注用OB登録有無_店舗
    Const P_CON_OB_IDX_HACCHU_GYOTAI        = 1     '発注用OB登録有無_業態
    Const P_CON_OB_IDX_TANAOROSHI_TENPO     = 2     '棚卸用OB登録有無_店舗
    Const P_CON_OB_IDX_TANAOROSHI_GYOTAI    = 3     '棚卸用OB登録有無_業態

'詳細レイヤ：店舗単価
    Const P_CON_TENPOTANKA_IDX_START_DAY    = 0     '開始日
    Const P_CON_TENPOTANKA_IDX_END_DAY      = 1     '終了日
    Const P_CON_TENPOTANKA_IDX_UP_RITSU     = 2     'UP率
    Const P_CON_TENPOTANKA_IDX_UP_GAKU      = 3     'UP額
    Const P_CON_TENPOTANKA_IDX_SETTEI_KUBUN = 4     '設定区分

'詳細レイヤ：端数設定
    Const P_CON_HASU_IDX_SETTEI_KUBUN       = 0     '設定区分
    Const P_CON_HASU_IDX_KETASU             = 1     '端数桁数
    Const P_CON_HASU_IDX_SHORI_KUBUN        = 2     '端数処理区分
    Const P_CON_HASU_IDX_TAISHO_KIGYOCD     = 3     '対象企業CD

'【CSVファイル名】
    Const P_CON_CSV_FILENAME = "ShokuzaiStatus.csv"
'【CSVタイトル】
    Dim aparrCSVTitle(30)
    aparrCSVTitle(0)   = "企業CD"
    aparrCSVTitle(1)   = "店舗CD"
    aparrCSVTitle(2)   = "店舗名称"
    aparrCSVTitle(3)   = "業態CD"
    aparrCSVTitle(4)   = "業態名称"
    aparrCSVTitle(5)   = "発注分類CD"
    aparrCSVTitle(6)   = "発注分類名称"
    aparrCSVTitle(7)   = "企業食材CD"
    aparrCSVTitle(8)   = "業者食材CD"
    aparrCSVTitle(9)   = "食材名称"
    aparrCSVTitle(10)  = "承認ステータス"
    aparrCSVTitle(11)  = "単価"
    aparrCSVTitle(12)  = "単価単位"
    aparrCSVTitle(13)  = "発注単位"
    aparrCSVTitle(14)  = "発注入数"
    aparrCSVTitle(15)  = "発注単価"
    aparrCSVTitle(16)  = "仕入先CD"
    aparrCSVTitle(17)  = "仕入先名称"
    aparrCSVTitle(18)  = "配送部門CD"
    aparrCSVTitle(19)  = "配送部門名称"
    aparrCSVTitle(20)  = "営業所CD"
    aparrCSVTitle(21)  = "営業所名称"
    aparrCSVTitle(22)  = "店舗仕入先設定"
    aparrCSVTitle(23)  = "仕入先取引終了日"
    aparrCSVTitle(24)  = "使用食材選択"
    aparrCSVTitle(25)  = "食材仕入先設定"
    aparrCSVTitle(26)  = "取扱開始日"
    aparrCSVTitle(27)  = "取扱終了日"
    aparrCSVTitle(28)  = "発注仕入取扱終了日"
    aparrCSVTitle(29)  = "在庫取扱終了日"
    aparrCSVTitle(30)  = "OB登録"
    'CSV出力位置設定用配列
    Dim aparrOutputColumun(30)
    aparrOutputColumun(0)  = P_CON_MEISAI_IDX_KIGYO_CD                       '企業CD
    aparrOutputColumun(1)  = P_CON_MEISAI_IDX_TENPO_CD                       '店舗CD
    aparrOutputColumun(2)  = P_CON_MEISAI_IDX_TENPO_NAME                     '店舗名称
    aparrOutputColumun(3)  = P_CON_MEISAI_IDX_GYOTAI_CD                      '業態CD
    aparrOutputColumun(4)  = P_CON_MEISAI_IDX_GYOTAI_NAME                    '業態名称
    aparrOutputColumun(5)  = P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD               '発注分類CD
    aparrOutputColumun(6)  = P_CON_MEISAI_IDX_HACCHU_BUNRUI_NAME             '発注分類名称
    aparrOutputColumun(7)  = P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD              '企業食材CD
    aparrOutputColumun(8)  = P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD             '業者食材CD
    aparrOutputColumun(9)  = P_CON_MEISAI_IDX_SYOKUZAI_NAME                  '食材名称
    aparrOutputColumun(10) = P_CON_MEISAI_IDX_APPROVE_STATUS                 '承認ステータス
    aparrOutputColumun(11) = P_CON_MEISAI_IDX_UNIT_PRICE                     '単価
    aparrOutputColumun(12) = P_CON_MEISAI_IDX_COST                           '単価単位
    aparrOutputColumun(13) = P_CON_MEISAI_IDX_HACCHU_COST                    '発注単位
    aparrOutputColumun(14) = P_CON_MEISAI_IDX_HACCHU_IRISU                   '発注入数
    aparrOutputColumun(15) = P_CON_MEISAI_IDX_HACCHU_PRICE                   '発注単価
    aparrOutputColumun(16) = P_CON_MEISAI_IDX_SHIIRESAKI_CD                  '仕入先CD
    aparrOutputColumun(17) = P_CON_MEISAI_IDX_SHIIRESAKI_NAME                '仕入先名称
    aparrOutputColumun(18) = P_CON_MEISAI_IDX_HAISO_BUMON_CD                 '配送部門CD
    aparrOutputColumun(19) = P_CON_MEISAI_IDX_HAISO_BUMON_NAME               '配送部門名称
    aparrOutputColumun(20) = P_CON_MEISAI_IDX_EIGYOSHO_CD                    '営業所CD
    aparrOutputColumun(21) = P_CON_MEISAI_IDX_EIGYOSHO_NAME                  '営業所名称
    aparrOutputColumun(22) = P_CON_MEISAI_IDX_TENPOSIIRESAKI_EXIST_FLAG      '店舗仕入先選択存在ﾌﾗｸﾞ
    aparrOutputColumun(23) = P_CON_MEISAI_IDX_END_DATE_SHIIRESAKI            '仕入先取引終了日
    aparrOutputColumun(24) = P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG             '使用食材選択
    aparrOutputColumun(25) = P_CON_MEISAI_IDX_KIGYOSHOKUZAI_RELATION_FLAG    '食材仕入先設定
    aparrOutputColumun(26) = P_CON_MEISAI_IDX_TREAT_START_DATE               '取扱開始日
    aparrOutputColumun(27) = P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI        '取扱終了日
    aparrOutputColumun(28) = P_CON_MEISAI_IDX_TREAT_END_DATE_HACCHU          '発注仕入取扱終了日
    aparrOutputColumun(29) = P_CON_MEISAI_IDX_TREAT_END_DATE_ZAIKO           '在庫取扱終了日
    aparrOutputColumun(30) = P_CON_MEISAI_IDX_OB_REGISTRATION_FLAG           'OB登録

%>
