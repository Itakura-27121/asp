<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 23.4.27  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tcf100"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_SEISAN_KANRI           'ポータルシステムID
    apSpec.strTitleBrowser   = "調理工程表変更履歴"                 'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TC_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../tcf100/default.css?20141211a"    'プログラム固有CSS'
    apSpec.strProgramJs      = "../tcf100/default.js?20141211a"     'プログラム固有JS'


'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 3009
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
Dim apblnIsTenpo    '店舗ユーザログインの場合True
apstrComType    = Trim(Session("ComType"))                      '※非ajaxではセッションチェック後に再設定
apstrWkComType  = Trim(Session("wk_ComType"))                   '※非ajaxではセッションチェック後に再設定
apblnIsAspit    = (apstrComType = CON_ASPIT)                    '※非ajaxではセッションチェック後に再設定
apblnIsTenpo    = (apstrWkComType = CON_TENPO)                  '※非ajaxではセッションチェック後に再設定

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd   = cfTryCLng(Trim(Session("wk_ComCd")), 0)   '※非ajaxではセッションチェック後に再設定

'【ログオン店舗CD】
Dim aplngLogonTenpoCd
aplngLogonTenpoCd   = cfTryCLng(Trim(Session("wk_BrcCd")), 0)   '※非ajaxではセッションチェック後に再設定

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))                  '※非ajaxではセッションチェック後に再設定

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

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI       = 1    '変更履歴明細画面


'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。


'【区分値】
'ﾒﾆｭｰ区分
Const P_CON_CHOURI_KOUTEI_KUBUN_HANSEIHIN       = 1 '半製品食材
Const P_CON_CHOURI_KOUTEI_KUBUN_GYOTAIMENU      = 2 '業態ﾒﾆｭｰ
Const P_CON_CHOURI_KOUTEI_KUBUN_TENPOMENU       = 3 '店舗ﾒﾆｭｰ

'カテゴリ番号
Const P_CON_CATEGORY_NUMBER_KOUKAI_DATETIME = 0 '公開日時
Const P_CON_CATEGORY_NUMBER_KIHON           = 1 '基本情報
Const P_CON_CATEGORY_NUMBER_USE_SHOKUZAI    = 2 '使用食材情報
Const P_CON_CATEGORY_NUMBER_CHOURI_KOUTEI   = 3 '調理工程情報
Const P_CON_CATEGORY_NUMBER_ALLERGEN        = 4 'アレルゲン情報

'帳票項目IDによるカテゴリ設定([MNT_調理工程表_帳票項目ID].[カテゴリー]をもとに設定)
Dim P_CON_COLUMN_ID_KIHON_CATEGORY      '基本情報カテゴリの帳票項目ID
Dim P_CON_COLUMN_ID_SHOKUZAI_CATEGORY   '使用食材情報カテゴリの帳票項目ID
Dim P_CON_COLUMN_ID_KOUTEI_CATEGORY     '調理工程情報カテゴリの帳票項目ID
Dim P_CON_COLUMN_ID_ALLERGEN_CATEGORY   'アレルゲン情報カテゴリの帳票項目ID

'--基本情報
'※以下の項目は表示対象外※
'  R00_00:帳票タイトル
'  R00_01:出力日時
P_CON_COLUMN_ID_KIHON_CATEGORY = "'R01_01','R01_02','R01_03','R01_04','R01_05','R01_06'" _
                              & ",'R02_01','R02_02','R02_03','R02_04','R02_05','R02_06','R02_07','R02_08','R02_09'" _ 
                              & ",'R03_01','R03_02','R03_03'" _
                              & ",'R04_01','R04_02','R04_03'"

'--使用食材情報
'※以下の項目は表示対象外※
'  R05_00:使用食材選択
P_CON_COLUMN_ID_SHOKUZAI_CATEGORY = "'R05_01','R05_02','R05_03','R05_04','R05_05','R05_06','R05_07','R05_08'" _
                                 & ",'R05_22','R05_24','R05_25','R05_26','R05_27'" _
                                 & ",'R06_01','R06_02','R06_03','R06_04','R06_05','R06_06','R06_07','R06_08'" _
                                 & ",'R06_22','R06_24','R06_25','R06_26','R06_27'"

'--調理工程情報
'※以下の項目は表示対象外※
'  R07_00:調理工程
P_CON_COLUMN_ID_KOUTEI_CATEGORY = "'R08_01','R09_01','R09_02','R10_01'"

'--アレルゲン情報
P_CON_COLUMN_ID_ALLERGEN_CATEGORY = "'R11_A00','R11_A01','R11_A02','R11_A03','R11_A04','R11_A05','R11_A06','R11_A07','R11_A08','R11_A09'" _
                                 & ",'R11_A10','R11_A11','R11_A12','R11_A13','R11_A14','R11_A15','R11_A16','R11_A17','R11_A18','R11_A19'" _
                                 & ",'R11_A20','R11_A21','R11_A22','R11_A23','R11_A24','R11_A25','R11_A26','R11_A27','R11_A28','R11_A29','R11_A30','R11_A99'" _
                                 & ",'R11_N00','R11_N01','R11_N02','R11_N03','R11_N04','R11_N05','R11_N06'" _
                                 & ",'R11_N11','R11_N12','R11_N13','R11_N14','R11_N15','R11_N16'"

'表示内容IDによるカテゴリ設定([MNT_調理工程表_表示内容ID].[標準帳票項目名]をもとに設定)
Dim P_CON_CONTENTS_ID_ALLERGEN_CATEGORY   'アレルゲン情報カテゴリの表示内容ID

'アレルゲン情報 項目数
Const P_CON_ALLERGEN_COUNT_MAX  = 30        'アレルゲン情報（※表示品目は29品目・"R11_A23(まつたけ)"は'display:none'）
Const P_CON_TOTAL_ALLERGEN_CATEGORY = 29    '表示品目数

'--※特定原材料について
Const P_CON_ALLERGEN_REQUIRED_COUNT = 8 '食物アレルギー義務表示対象品目（特定原材料）の品目数
Const P_CON_NAIYO_ALLERGEN_REQUIRED = "R11_A001"    'アレルゲン（特定8品目）の表示内容ID

'データ区分
Const P_CON_DATA_KUBUN_LATEST    = 0    '最新データ
Const P_CON_DATA_KUBUN_CPMPARE   = 1    '比較データ

'出力書式
Const P_CON_OUTPUT_FORMAT_NONE          = 0 '書式指定無し
Const P_CON_OUTPUT_FORMAT_YMD           = 1 'YYYY/MM/DD
Const P_CON_OUTPUT_FORMAT_NENGAPPI      = 2 'YYYY年MM月DD日
Const P_CON_OUTPUT_FORMAT_YMDHM         = 3 'YYYY/MM/DD HH:mm
Const P_CON_OUTPUT_FORMAT_NENGAPPI_HM   = 4 'YYYY年MM月DD日 HH:mm

'アレルゲン情報入力区分
Const P_CON_ALLERGEN_KUBUN_NOT_INPUTTED = "0" '未入力
Const P_CON_ALLERGEN_KUBUN_INCLUDE      = "1" '含む
Const P_CON_ALLERGEN_KUBUN_NOT_INCLUDE  = "2" '含まない
Const P_CON_ALLERGEN_KUBUN_GOJITSU      = "*" '後日登録



'【取得配列インデックス】
'履歴情報用
Const P_CON_IDX_RIREKI_KOUKAI_DATETIME      = 0  '公開日時
Const P_CON_IDX_RIREKI_KOUTEIHYO_RIREKI_ID  = 1  '調理工程表履歴ID
Const P_CON_IDX_RIREKI_KOUTEIHYO_ID         = 2  '調理工程表ID

'明細表示用
Const P_CON_IDX_COLUMN_LABEL      = 0  '帳票項目名
Const P_CON_IDX_LATEST_DATA       = 1  '最新データ
Const P_CON_IDX_COMPARE_DATA      = 2  '比較データ
Const P_CON_IDX_CATEGORY_NUMBER   = 3  'カテゴリ番号
Const P_CON_IDX_DISPLAY_ORDER     = 4  '表示順
Const P_CON_IDX_BRANCH_NUMBER     = 5  '枝番
Const P_CON_IDX_COLUMN_ID         = 6  '帳票項目ID
Const P_CON_IDX_CONTENTS_ID       = 7  '表示内容ID
Const P_CON_IDX_ROUNDING_METHOD   = 8  '端数処理区分
Const P_CON_IDX_ROUNDING_DIGIT    = 9  '端数処理有効桁数
Const P_CON_IDX_OUTPUT_FORMAT     = 10 '出力書式
Const P_CON_IDX_DEL_FLG           = 11 '削除ﾌﾗｸﾞ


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


'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA


%>
