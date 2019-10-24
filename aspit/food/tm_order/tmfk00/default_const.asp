<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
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
    apstrProgramCss = "../tmfk00/default.css?20141211a"
    apstrProgramJs  = "../tmfk00/default.js?20141211a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "食材使用可否・取扱終了設定"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 14007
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

'【専用画像（タブ）】
Const P_CON_IMG_TAB_SHOKUZAI_USED   = "../tmfk00/images/tab_set_shokuzai_on.gif"
Const P_CON_IMG_TAB_SHOKUZAI_NOUSE  = "../tmfk00/images/tab_set_shokuzai_off.gif"
Const P_CON_IMG_TAB_GYOTAI_USED     = "../tmfk00/images/tab_set_gyotai_on.gif"
Const P_CON_IMG_TAB_GYOTAI_NOUSE    = "../tmfk00/images/tab_set_gyotai_off.gif"
Const P_CON_IMG_TAB_TENPO_USED      = "../tmfk00/images/tab_set_tenpo_on.gif"
Const P_CON_IMG_TAB_TENPO_NOUSE     = "../tmfk00/images/tab_set_tenpo_off.gif"

'【専用画像（ボタン）】
Const P_CON_IMG_BUTTON_CLEAR                = "../tmfk00/images/Clear.gif"
Const P_CON_IMG_BUTTON_FINISH               = "../tmfk00/images/Finish.gif"
Const P_CON_IMG_BUTTON_CLEAR_FOR_ALL        = "../tmfk00/images/ClearForAll.gif"
Const P_CON_IMG_BUTTON_FINISH_FOR_ALL       = "../tmfk00/images/FinishForAll.gif"
Const P_CON_IMG_BUTTON_CLEAR_FOR_PAGE       = "../tmfk00/images/ClearForPage.gif"
Const P_CON_IMG_BUTTON_FINISH_FOR_PAGE      = "../tmfk00/images/FinishForPage.gif"
Const P_CON_IMG_BUTTON_ENABLE_FOR_ALL       = "../tmfk00/images/EnableForAll.gif"
Const P_CON_IMG_BUTTON_DISABLE_FOR_ALL      = "../tmfk00/images/DisableForAll.gif"
Const P_CON_IMG_BUTTON_ENABLE_FOR_PAGE      = "../tmfk00/images/EnableForPage.gif"
Const P_CON_IMG_BUTTON_DISABLE_FOR_PAGE     = "../tmfk00/images/DisableForPage.gif"
Const P_CON_IMG_BUTTON_CLEAR_FOR_ALL_TENPO  = "../tmfk00/images/ClearForAllTenpo.gif"
Const P_CON_IMG_BUTTON_FINISH_FOR_ALL_TENPO = "../tmfk00/images/FinishForAllTenpo.gif"

'【処理モード】
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面

'【ajax実行結果独自値】
'コード
Const P_CON_RESULT_CODE_USED_GYOTAITENPO      = 1001      '業態、店舗単位で使用中
Const P_CON_RESULT_CODE_USED_SHOKUZAI         = 1002      '食材単位で使用中
Const P_CON_RESULT_CODE_ENDDATE_GYOTAITENPO   = 1011      '業態、店舗単位で使用中
Const P_CON_RESULT_CODE_ENDDATE_SHOKUZAI      = 1012      '食材単位で使用中
Const P_CON_RESULT_CODE_SHONIN_ERROR          = 1013      '未承認食材の取扱終了日設定禁止

Const P_CON_RESULT_CODE_EXISTS_HACCHU_MISHIME_DATA = 1021 '発注未締データ有り
'メッセージ
Const P_CON_RESULT_MESSAGE_BASE = "下記の理由で更新できませんでした。<br/><br/>"
Const P_CON_RESULT_MESSAGE_USED_GYOTAITENPO    = "以下の業態・店舗は発注（仕入）実績があるため使用不可設定できません。<br/>使用しない場合は取扱終了日を設定してください。"
Const P_CON_RESULT_MESSAGE_USED_SHOKUZAI       = "以下の食材は発注（仕入）実績があるため使用不可設定できません。<br/>使用しない場合は取扱終了日を設定してください。"
Const P_CON_RESULT_MESSAGE_ENDDATE_GYOTAITENPO = "以下の業態・店舗に取扱終了日以降の発注実績があるため終了日設定できません。<br/>取扱終了日を最終納品日より後に設定してください。"
Const P_CON_RESULT_MESSAGE_ENDDATE_SHOKUZAI    = "以下の食材は発注（仕入）実績があるため使用不可設定できません。<br/>取扱終了日を最終納品日より後に設定してください。"
Const P_CON_RESULT_MESSAGE_SHONIN_ERROR        = "<br/><br/>ただし、仕入先により食材の申請がされたため食材の取扱終了日は更新していません。<br/>食材承認画面から操作を行ってください。"

Const P_CON_MSG_DENIED_TENPO = "本部または仕入先のユーザーでアクセスしてください。"

'メッセージ出力時の付加文字（1が店舗、2が食材だが出力仕様に付加文字がないため空白とする）
Dim apstrGyotaiTenpoName(2)
    apstrGyotaiTenpoName(0) = "（業態）"
    apstrGyotaiTenpoName(1) = ""
    apstrGyotaiTenpoName(2) = ""


'【数値設定】
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+1)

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

'【区分値】

'InsLog用処理区分
Const P_CON_INS_UPD_DEL = 1                 '登録・更新・削除

Const P_CON_SEARCHMODE_ONLY_KIGYO     = 1   '絞込条件企業限定フラグにセット（仕入先リスト用）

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
Const P_CON_DISPLAY_NOSELECT          = 9   '選択なし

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
'使用食材設定区分（仕入先）
Const P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_OFF = 0    '使用不可
Const P_CON_SIYO_SHOKUZAI_KUBUN_SIIRE_ON  = 1    '使用可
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

'設定単位ON/OFF
Const P_CON_SETTEI_TANI_OFF = 0	'設定単位OFF
Const P_CON_SETTEI_TANI_ON  = 1	'設定単位ON
'設定単位ON/OFFにともなう食材タブのdisable制御
Const P_CON_CANUSE    = 0	'使用可能
Const P_CON_DISABLED  = 1	'使用不可
'仕入先業態単位設定不可ﾌﾗｸﾞのONOFF
Const P_CON_GYOTAI_NOUSE_OFF    = 0 '不可ﾌﾗｸﾞOFF（つまり使用可）
Const P_CON_GYOTAI_NOUSE_ON     = 1 '不可ﾌﾗｸﾞON（つまり使用不可）

'更新時使用実績チェック対象
Const P_CON_LOOPCOUNT_MAX                   = 6     'データ種類数
Const P_CON_CHECK_ZAIKO                     = 0     'G_在庫F
Const P_CON_CHECK_HACCHU                    = 1     'H_発注F
Const P_CON_CHECK_HACCHU_YOTEI              = 2     'H_発注予定F
Const P_CON_CHECK_NYUKA_YOTEI               = 3     'G_入荷予定F
Const P_CON_CHECK_SIIRE_DENPYO              = 4     'S_仕入伝票MF,HF
Const P_CON_CHECK_NYUSHUKKA_YOTEI_DENPYO    = 5     'S_入出荷予定伝票MF,HF

'使用実績有無フラグ
Const P_CON_MEISAI_USE_DATA_EXISTS        = 0   '実績あり
Const P_CON_MEISAI_USE_DATA_NOT_EXISTS    = 1   '実績なし

'半製品区分
Const P_CON_HANSEIHIN_KUBUN_SHOKUZAI      = 0   '食材
Const P_CON_HANSEIHIN_KUBUN_HANSEIHIN     = 1   '半製品

'承認ステータス
Const P_CON_SHONIN_STATUS_APPLY_NEW       = 0   '未承認(新規)
Const P_CON_SHONIN_STATUS_APPLY_UPDATE    = 1   '未承認(更新)
Const P_CON_SHONIN_STATUS_APPROVED        = 2   '承認済み
Const P_CON_SHONIN_STATUS_CONFIRMED       = 3   '確認済み
Const P_CON_SHONIN_STATUS_REJECTED_NEW    = 8   '却下(新規)
Const P_CON_SHONIN_STATUS_REJECTED_UPDATE = 9   '却下(更新)

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION							（[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI							（[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO							（[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION					（[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	（[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim aplngLogonEigyoshoCd
aplngLogonEigyoshoCd	= cfTryCLng(Trim(Session("wk_BrcCd")), 0)


'＊＊固定文字列

'【レイヤの日付付加文字】
Const P_CON_FIXSTR_SHOKUZAI_END     = "（食材マスタ終了）"
Const P_CON_FIXSTR_SHIIRESAKI_END   = "（仕入先取引終了）"
Const P_CON_FIXSTR_NOUSE            = "使用不可"

'＊＊IDX

'【検索結果（明細）】
    Const P_CON_MEISAI_IDX_KIGYO_CD                     = 0
    Const P_CON_MEISAI_IDX_TENPO_CD                     = 1
    Const P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_CD            = 2
    Const P_CON_MEISAI_IDX_GYOSHA_SHOKUZAI_CD           = 3
    Const P_CON_MEISAI_IDX_TENPO_NAME                   = 4
    Const P_CON_MEISAI_IDX_SYOKUZAI_NAME                = 5
    Const P_CON_MEISAI_IDX_SYOKUZAI_ID                  = 6
    Const P_CON_MEISAI_IDX_TREAT_END_DATE_SHOKUZAI      = 7
    Const P_CON_MEISAI_IDX_TREAT_END_DATE_SHIIRE        = 8
    Const P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU        = 9
    Const P_CON_MEISAI_IDX_TENPO_END_DATE_HACCHU_EDIT   = 10
    Const P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO         = 11
    Const P_CON_MEISAI_IDX_TENPO_END_DATE_ZAIKO_EDIT    = 12
    Const P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU       = 13
    Const P_CON_MEISAI_IDX_GYOTAI_END_DATE_HACCHU_EDIT  = 14
    Const P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO        = 15
    Const P_CON_MEISAI_IDX_GYOTAI_END_DATE_ZAIKO_EDIT   = 16
    Const P_CON_MEISAI_IDX_SHIIRESAKI_CD                = 17
    Const P_CON_MEISAI_IDX_SHIIRESAKI_NAME              = 18
    Const P_CON_MEISAI_IDX_HAISO_BUMON_CD               = 19
    Const P_CON_MEISAI_IDX_HAISO_BUMON_NAME             = 20
    Const P_CON_MEISAI_IDX_EIGYOSHO_CD                  = 21
    Const P_CON_MEISAI_IDX_EIGYOSHO_NAME                = 22
    Const P_CON_MEISAI_IDX_GYOTAI_CD                    = 23
    Const P_CON_MEISAI_IDX_GYOTAI_NAME                  = 24
    Const P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG           = 25
    Const P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG            = 26
    Const P_CON_MEISAI_IDX_GYOTAI_NO_USE_FLAG_EDIT      = 27
    Const P_CON_MEISAI_IDX_TENPO_NO_USE_FLAG_EDIT       = 28
    Const P_CON_MEISAI_IDX_LINE_NUMBER                  = 29
    Const P_CON_MEISAI_IDX_HACCHU_BUNRUI_GYO_TEN_FLAG   = 30
    Const P_CON_MEISAI_IDX_HACCHU_BUNRUI_CD             = 31
    Const P_CON_MEISAI_IDX_HACCHU_BUNRUI_NAME           = 32
    Const P_CON_MEISAI_IDX_PRIORITY                     = 33
    Const P_CON_MEISAI_IDX_CHIKU_CD                     = 34
    Const P_CON_MEISAI_IDX_DAI_BUNRUI_CD                = 35
    Const P_CON_MEISAI_IDX_CHU_BUNRUI_CD                = 36
    Const P_CON_MEISAI_IDX_UPDATE_DATE                  = 37
    Const P_CON_MEISAI_IDX_DISPLAY_FLAG                 = 38
    Const P_CON_MEISAI_IDX_GYOTAI_NOEDIT                = 39
    Const P_CON_MEISAI_IDX_USE_DATA_EXISTS_FLAG         = 40
    Const P_CON_MEISAI_IDX_KIGYO_SHOKUZAI_END_DATE      = 41

'【検索結果（検索基本情報_左側、食材ベース）】
    Const P_CON_IDX_LEFT_S_KIGYO_CD              = 0
    Const P_CON_IDX_LEFT_S_KIGYO_NAME            = 1
    Const P_CON_IDX_LEFT_S_KIGYO_SHORTNAME       = 2
    Const P_CON_IDX_LEFT_S_SHIIRESAKI_CD         = 3
    Const P_CON_IDX_LEFT_S_SHIIRESAKI_NAME       = 4
    Const P_CON_IDX_LEFT_S_SHIIRESAKI_SHORTNAME  = 5
    Const P_CON_IDX_LEFT_S_GYOTAI_CD             = 6
    Const P_CON_IDX_LEFT_S_GYOTAI_NAME           = 7
    Const P_CON_IDX_LEFT_S_TENPO_CD              = 8
    Const P_CON_IDX_LEFT_S_TENPO_NAME            = 9
    Const P_CON_IDX_LEFT_S_KIGYO_SHOKUZAI_CD     = 10
    Const P_CON_IDX_LEFT_S_KIGYO_SHOKUZAI_NAME   = 11
    Const P_CON_IDX_LEFT_S_KIKAKU_NAME           = 12
    Const P_CON_IDX_LEFT_S_GYOSHA_SHOKUZAI_CD    = 13
    Const P_CON_IDX_LEFT_S_GYOSHA_SHOKUZAI_NAME  = 14

'【検索結果（検索基本情報_左側、業態／店舗ベース）】
    Const P_CON_IDX_LEFT_GT_KIGYO_CD    = 0
    Const P_CON_IDX_LEFT_GT_KIGYO_NAME  = 1
    Const P_CON_IDX_LEFT_GT_GYOTAI_CD   = 2
    Const P_CON_IDX_LEFT_GT_GYOTAI_NAME = 3
    Const P_CON_IDX_LEFT_GT_TENPO_CD    = 4     '店舗ベースのみ使用可
    Const P_CON_IDX_LEFT_GT_TENPO_NAME  = 5     '店舗ベースのみ使用可

'【検索結果（更新前の使用実績有無確認結果）】
    Const P_CON_IDX_USED_KUBUN           = 0    'KEYCDの区分（0：業態、1：店舗、2：食材）
    Const P_CON_IDX_USED_KEYCD           = 1    '業態CDまたは店舗CDまたは企業食材CD
    Const P_CON_IDX_USED_NAME            = 2    '業態名称または店舗名称または食材名称
    Const P_CON_IDX_USED_ENDDATE         = 3    '最終納品日
    Const P_CON_IDX_USED_KIGYOCD         = 4    '企業CD
    Const P_CON_IDX_USED_TENPOCD         = 5    '店舗CD
    Const P_CON_IDX_USED_KIGYOSHOKUZAICD = 6    '企業食材CD

'【検索結果（使用実績チェック対象取得）】
    Const P_CON_IDX_TARGET_KIGYOCD          = 0
    Const P_CON_IDX_TARGET_GYOTAICD         = 1
    Const P_CON_IDX_TARGET_TENPOCD          = 2
    Const P_CON_IDX_TARGET_KIGYOSHOKUZAICD  = 3

%>
