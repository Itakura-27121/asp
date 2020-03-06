<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.09.11 新規作成 by 原田
'*              : Rev 16.2.22 No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.11.24 No.16_062 オーダーブックマスタ画面での店舗別取扱終了食材の確認 by 力久
'*              : Rev 20.3.4   【保守対応】No.111 オーダーブックで複数指定をするとエラーになる(help-5316) by 吉村み
'************************************************************************

'【コマンド表示フラグ】
Dim apCmdFlg
apCmdFlg = False
apCmdFlg = True

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True

'  デバッグ情報コレクション
Dim apDebugInformation

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = True

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrComType_sub
apstrComType         = Trim(Session("wk_ComType"))
apstrComType_sub     = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【項目管理説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("OBKijunbi", 1)    '基準日
Call apDescriptionIdList.Add("OBKoushinbi", 1)  '最終更新日
Call apDescriptionIdList.Add("OBTouroku", 1)    '登録状況
Call apDescriptionIdList.Add("OBTouroku_sub", 1)    '登録状況

'【タイトル】
Const P_CON_COLOR_LAYER   = "色設定"
Const P_CON_TITLE_BROWSER = "オーダーブックマスタ"
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13030
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO（M_仕入先営業所設定を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTempoCd
aplngLogonTempoCd   = cfTryCLng(Trim(Session("wk_BrcCD")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))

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
Const P_CON_SHORI_MODE_MEISAI =  1  '明細検索・表示画面表示
Const P_CON_SHORI_MODE_COPY =    2  '複写登録

Const P_CON_WK_SEARCH =    1    '検索処理
Const P_CON_WK_UPDATE =    2    '更新処理


'【処理結果】
Const P_CON_MEISAI_RESULT_SUCCESS       = 1 '処理成功
Const P_CON_MEISAI_RESULT_DATA_NONE     = 2 'データ無し
Const P_CON_MEISAI_RESULT_ERROR         = 3 '処理エラー
Const P_CON_MEISAI_RESULT_SHIME_ALREADY = 4 '在庫締済み
Const P_CON_MEISAI_RESULT_SHIME_NONE    = 5 '在庫締未処理
Const P_CON_MEISAI_MENTE_NG             = 9 'メンテナンス不可

'【区分値】

'エラーコード
Const P_CON_ERROR_HACCHU    = 1
Const P_CON_ERROR_GYOTAI    = 2
Const P_CON_ERROR_TENPO     = 3
Const P_CON_ERROR_DAIBUNRUI = 4
Const P_CON_ERROR_CHUBUNRUI = 5
Const P_CON_ERROR_SHIIRE    = 6
Const P_CON_ERROR_KIGYO     = 7

'表示順
Const P_CON_ORDER_CD    = 1 '大分類CD,中分類CD,食材CD
Const P_CON_ORDER_NAME  = 2 '食材名称

'発注分類設定単位
Const P_CON_UNIT_GYOTAI    = 1  '業態
Const P_CON_UNIT_TENPO     = 2  '店舗

'発注分類設定単位(複写用)
Const P_CON_UNIT_FROM_GYOTAI    = 1 '業態
Const P_CON_UNIT_FROM_TENPO     = 2 '店舗

'発注分類設定単位(複写用)
Const P_CON_UNIT_TO_GYOTAI    = 1   '業態
Const P_CON_UNIT_TO_TENPO     = 2   '店舗

'取引食材
Const P_CON_FOOD_NOW = 1 '取引中
Const P_CON_FOOD_ALL = 2 '全て
Const P_CON_FOOD_FIN = 3 '取引終了

'登録状況
Const P_CON_STATUS_ALL        = 1   '全て
Const P_CON_STATUS_CONFIGURED = 2   '設定済
Const P_CON_STATUS_ORDER_NO   = 3   '発注未設定
Const P_CON_STATUS_STOCK_NO   = 4   '在庫未設定
Const P_CON_STATUS_NONE       = 5   '未設定

'使用業務区分
Const P_CON_GYOMU_OR =           0   '在庫・発注で使用
Const P_CON_GYOMU_ZAIKO =        1   '在庫でのみ使用
Const P_CON_GYOMU_HACCHU =       2   '発注でのみ使用

'企業未承認
Const P_CON_UNAPPROVED_INCLUDE_NOT =    1   '含まない
Const P_CON_UNAPPROVED_INCLUDE =        2   '含む

'食材コード（検索範囲）
Const P_CON_FOODRANGE_VALUE =       1    '値指定
Const P_CON_FOODRANGE_MULTI =       2    '複数指定
Const P_CON_FOODRANGE_FRONTMATCH =  3    '前方一致
Const P_CON_FOODRANGE_FANGE =       4    '範囲指定

'発注分類コード（検索範囲）
Const P_CON_HACCHURANGE_VALUE =       1    '値指定
Const P_CON_HACCHURANGE_MULTI =       2    '複数指定
Const P_CON_HACCHURANGE_FRONTMATCH =  3    '前方一致
Const P_CON_HACCHURANGE_FANGE =       4    '範囲指定

'基準日の扱い方（チェックボックス）
Const P_CON_DATE_FIN    = 1 '基準日時点で使用終了
Const P_CON_DATE_NOW    = 2 '基準日時点で使用中
Const P_CON_DATE_BEFORE = 3 '基準日時点で使用開始前


Const P_CON_MAX_JYOKEN_MULTI = 500          '-- 複数指定最大値

'選択フラグ（検索結果画面）
Const P_CON_CHECK_ALL = 1   '全件
Const P_CON_CHECK_ON  = 2   '選択分
Const P_CON_CHECK_OFF = 3   '未選択分

'発注分類の使用区分
Const P_CON_USE_KUBUN_ZAIKO_AND_HACCHU  = 0 '在庫・発注で表示
Const P_CON_USE_KUBUN_HACCHU_ONLY       = 1 '発注でのみ表示
Const P_CON_USE_KUBUN_ZAIKO_ONLY        = 2 '在庫でのみ表示

'画面スタート区分
Dim aplngRequest_StartMode
Const P_CON_START_MODE_NORMAL           = 1     '通常
Const P_CON_START_MODE_SENNI_TMFK00     = 2     '画面遷移(tmfk00からの遷移時)
Const P_CON_START_MODE_SENNI_TMFK20     = 3     '画面遷移(tmfk20からの遷移時) 

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 300000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15
'表示順初期値
Const P_CON_RAD_ORDER_DEFAULT = 1
'発注分類設定単位
Const P_CON_RAD_UNIT_DEFAULT = 1
'取扱食材
Const P_CON_RAD_FOOD_DEFAULT = 1
'食材コード
Const P_CON_RAD_FOODRANGE_DEFAULT = 1
'登録状況
Const P_CON_RAD_STATUS_DEFAULT = 1
'企業未承認
Const P_CON_RAD_UNAPPROVED_DEFAULT = 2
'発注分類コード
Const P_CON_RAD_HACCHURANGE_DEFAULT = 1
'基準日使用区分
Const P_CON_CHK_DATE_DEFAULT = "true"
'使用業務区分
Const P_CON_CHK_GYOMU_DEFAULT = "true"
'発注分類設定単位(複写用)
Const P_CON_RAD_UNIT_TO_DEFAULT = 1
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-1)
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
'コマンドボタン

' 画像
Const P_CON_IMG_IMG_SHITA       = "images/imgShita.png"         '下矢印
Const P_CON_IMG_SELECT_PART     = "images/SelectPart.gif"       '選択分
Const P_CON_IMG_NO_SELECT_PART  = "images/NotSelectPart.gif"    '未選択分
Const P_CON_IMG_ALL_PART        = "images/AllPart.gif"          '全件
Const P_CON_IMG_COLOR_SETUP     = "images/ColorSetup.gif"       '色設定
Const P_CON_IMG_COLOR_SETUP_DIS = "images/ColorSetupDis.gif"    '色設定(非活性)


'【ワーク項目】
Const IDX_WORK_SESSIONID    = 0   'SESSIONID
Const IDX_WORK_CREATEDATE   = 1   '作成日時
Const IDX_WORK_KIGYOCD      = 2   '企業CD
Const IDX_WORK_TENPOCD      = 3   '店舗CD
Const IDX_WORK_HBUNRUICD    = 4   '発注分類CD
Const IDX_WORK_SHOKUZAICD   = 5   '食材CD
Const IDX_WORK_SHOKUZAINM   = 6   '食材名称
Const IDX_WORK_YUSENJUNI    = 7   '優先順位
Const IDX_WORK_NEWYUSEN     = 8   '新優先順位
Const IDX_WORK_DBUNRUICD    = 9   '大分類CD
Const IDX_WORK_DBUNRUINM    = 10  '大分類名称
Const IDX_WORK_KIKAKU       = 11  '規格
Const IDX_WORK_SENTAKU      = 12  '選択
Const IDX_WORK_SHIIRECD     = 13  '仕入先CD
Const IDX_WORK_SHIIRENM     = 14  '仕入先名称
Const IDX_WORK_STARTDATE    = 15  '取扱開始日
Const IDX_WORK_ENDDATE      = 16  '取扱終了日

'【列INDEX】
'-- 明細結果一覧データ
Const P_CON_COL_CODE                = 0     '-- 大分類CD
Const P_CON_COL_DAIBUNRUI_NM        = 1     '-- 大分類名称
Const P_CON_COL_CHUBUNRUI_NM        = 3     '-- 中分類名称
Const P_CON_COL_FOOD_CD             = 4     '-- 食材コード
Const P_CON_COL_FOOD_NM             = 5     '-- 食材名称
Const P_CON_COL_STANDARD            = 6     '-- 規格
Const P_CON_COL_SELECTION           = 7     '-- 選択
Const P_CON_COL_PRIORITY            = 8     '-- 優先順位
Const P_CON_COL_SHIIRESAKI_NM       = 9     '-- 仕入先名称
Const P_CON_COL_COLOR               = 10    '-- 表示色ID
Const P_CON_COL_COLOR_CD            = 11    '-- 表示色カラーコード
Const P_CON_COL_SHOUNIN             = 12    '-- 承認ﾌﾗｸﾞ
Const P_CON_COL_USE_ENDDAY          = 13    '-- 取扱終了日
Const P_CON_COL_TENPO_ENDDAY        = 14    '-- 店舗別取扱終了日
Const P_CON_COL_TENPO_ENDDAY_COUNT  = 15    '-- 店舗別取扱終了日設定数

'-- 複写元検索結果一覧データ
Const P_CON_COL_CODE_FROM               = 0     '-- 業態・店舗コード
Const P_CON_COL_GYOTAITENPO_NM_FROM     = 1     '-- 業態・店舗名
Const P_CON_COL_HACCHU_CD_FROM          = 2     '-- 発注分類コード
Const P_CON_COL_HACCHU_NM_FROM          = 3     '-- 発注分類名称
Const P_CON_COL_STARTDAY_FROM           = 4     '-- 使用開始日
Const P_CON_COL_ENDDAY_FROM             = 5     '-- 使用終了日
Const P_CON_COL_KUBUN_FROM              = 6     '-- 使用区分
Const P_CON_COL_SUM_FROM                = 7     '-- 登録件数

'-- 複写先検索結果一覧データ
Const P_CON_COL_CODE_TO                 = 0     '-- 業態・店舗コード
Const P_CON_COL_GYOTAITENPO_NM_TO       = 1     '-- 業態・店舗名
Const P_CON_COL_HACCHU_CD_TO            = 2     '-- 発注分類コード
Const P_CON_COL_HACCHU_NM_TO            = 3     '-- 発注分類名称
Const P_CON_COL_STARTDAY_TO             = 4     '-- 使用開始日
Const P_CON_COL_ENDDAY_TO               = 5     '-- 使用終了日
Const P_CON_COL_SUM_TO                  = 6     '-- 登録件数

'色
Const P_CON_COLOR_NONE    = 0   '指定なし

%>
