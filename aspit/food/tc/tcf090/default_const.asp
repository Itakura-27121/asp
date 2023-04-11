<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tcf090"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_SEISAN_KANRI           'ポータルシステムID
    apSpec.strTitleBrowser   = "調理工程表作成"                     'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TC_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../tcf090/default.css?20141211a"    'プログラム固有CSS'
    apSpec.strProgramJs      = "../tcf090/default.js?20141211a"     'プログラム固有JS'


'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 3008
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
Const P_CON_SHORI_MODE_CREATE     = 1    '調理工程表作成

'【コマンド部実行タイプ】
Const P_CON_COMMANDTYPE_STANDARD    = 1    '作成完了
Const P_CON_COMMANDTYPE_TEMPORARY   = 2    '一時保存
Const P_CON_COMMANDTYPE_PREVIEW     = 3    'プレビュー

'【結果コード】
Const P_CON_RESULT_CODE_SAVE_STANDARD_OK            = 101       '作成完了
Const P_CON_RESULT_CODE_SAVE_TEMPORARY_OK           = 102       '一時保存
Const P_CON_RESULT_CODE_SAVE_PREVIEW_OK             = 103       'プレビュー
Const P_CON_RESULT_CODE_SAVE_IMAGE_ERROR            = 111       '保存時画像処理でエラー
Const P_CON_RESULT_CODE_SAVE_DELETED                = 112       '保存時他ユーザー削除済みエラー

Const P_CON_RESULT_CODE_KOUKAI_OK                   = 201       '公開完了
Const P_CON_RESULT_CODE_KOUKAI_DELETED              = 202       '公開時データ無しエラー

Const P_CON_RESULT_CODE_DELETE_OK                   = 301       '削除完了
Const P_CON_RESULT_CODE_CANNOT_DELETE_KOUKAICHU     = 311       '削除不可_公開中
Const P_CON_RESULT_CODE_CANNOT_DELETE_NOTEXISTS     = 312       '削除不可_対象なし

Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 9001       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 9002       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_KOUTEIHYO_ERROR             = 9003       '調理工程の情報が存在しません。
Const P_CON_RESULT_CODE_KOUTEIHYO_TEMP_ERROR        = 9004       '調理工程の一時保存情報が存在しません。
Const P_CON_RESULT_CODE_LAYOUT_ERROR                = 9005       '指定したレイアウトの情報が存在しません。
Const P_CON_RESULT_CODE_MENU_ERROR                  = 9006       'メニュー情報が存在しません。
Const P_CON_RESULT_CODE_RECIPE_EXPAND_SET_ERROR     = 9007       'レシピ情報の作成準備に失敗しました。
Const P_CON_RESULT_CODE_RECIPE_EXPAND_RUN_ERROR     = 9008       'レシピ情報の作成に失敗しました。
Const P_CON_RESULT_CODE_RECIPE_EXPAND_GET_ERROR     = 9009       'レシピ情報の取得に失敗しました。
Const P_CON_RESULT_CODE_ALLERGEN_GET_ERROR          = 9010       'アレルゲン情報の取得に失敗しました。
Const P_CON_RESULT_CODE_CALLORY_GET_ERROR           = 9011       'カロリー情報の取得に失敗しました。
Const P_CON_RESULT_CODE_SAFTYFOOD_INFO_GET_ERROR    = 9012       '食の安心情報の取得に失敗しました。
Const P_CON_RESULT_CODE_LAYOUT_NONE                 = 9013       'レイアウトの指定がありません。
Const P_CON_RESULT_CODE_KOUTEIHYO_SNAP_ERROR        = 9014       '調理工程の最新公開情報が存在しません。
Const P_CON_RESULT_CODE_KOUTEIHYO_NONE              = 9015       '調理工程表の指定がありません。
Const P_CON_RESULT_CODE_TEMPORARY_DELETED           = 9016       '他ユーザにより一時保存データが削除。

'【区分値】
'**タブ番号**
Const P_CON_TAB_NUMBER_MENU     = 1
Const P_CON_TAB_NUMBER_SHOKUZAI = 2
Const P_CON_TAB_NUMBER_KOUTEI   = 3
Const P_CON_TAB_NUMBER_ALLERGEN = 4

'**調理工程区分**
Const P_CON_KOUTEI_KUBUN_HANSEIHIN    = 1     '半製品
Const P_CON_KOUTEI_KUBUN_GYOTAI       = 2     '業態
Const P_CON_KOUTEI_KUBUN_TENPO        = 3     '店舗

'**メニュー区分**
Const P_CON_MENU_KUBUN_MENU         = 0     'メニュー
Const P_CON_MENU_KUBUN_HANSEIHIN    = 1     '半製品

'**新旧区分**
Const P_CON_NEWOLD_KUBUN_COMMON     = 0     '共通
Const P_CON_NEWOLD_KUBUN_OLD        = 1     '旧
Const P_CON_NEWOLD_KUBUN_NEW        = 2     '新

'**作成ステータス**
Const P_CON_CREATESTATUS_NON            = 0 '未作成
Const P_CON_CREATESTATUS_TEMPORARY      = 1 '一時保存
Const P_CON_CREATESTATUS_CREATED        = 2 '作成済み
Const P_CON_CREATESTATUS_CREATEDANDTMP  = 3 '作成済み（一時保存あり）

'**公開ステータス**
Const P_CON_KOUKAISTATUS_NON            = 0 '未公開（初期値） 
Const P_CON_KOUKAISTATUS_KOUKAI         = 1 '公開中
Const P_CON_KOUKAISTATUS_KOUKAI_NOWEDIT = 2 '公開中＋最新データ未公開
Const P_CON_KOUKAISTATUS_STOP_NOWEDIT   = 3 '公開停止＋最新データ未公開
Const P_CON_KOUKAISTATUS_STOP           = 4 '公開停止
    
'**公開ログDBの処理ステータス**
Const P_CON_SHORISTATUS_OK = 100                '正常
Const P_CON_SHORISTATUS_KOBETSU_TENPO_NG = 997  '一部店舗公開エラー（エラー店舗情報あり）
Const P_CON_SHORISTATUS_TARGET_NOTHING   = 998  '対象なし
Const P_CON_SHORISTATUS_NG = 999                '公開失敗

'**M_調理工程帳票レイアウト詳細.出力形式**
Const P_CON_LAYOUT_FORMAT_NONE              = 0 '書式指定なし
Const P_CON_LAYOUT_FORMAT_YMD_SLASH         = 1 'YYYY/MM/DD
Const P_CON_LAYOUT_FORMAT_YMD_NENGETSU      = 2 'YYYY年MM月DD日
Const P_CON_LAYOUT_FORMAT_YMDHM_SLASH       = 3 'YYYY/MM/DD HH:mm
Const P_CON_LAYOUT_FORMAT_YMDHM_NENGETSU    = 4 'YYYY年MM月DD日 HH:mm

'**M_調理工程帳票レイアウト詳細.端数処理区分**
'G_CON_HASU_SHORI_METHOD_XXXXX　を使用

'**アレルゲン情報タブの項目数**
Const P_CON_ALLERGEN_COUNT_MAX  = 29    'アレルゲン情報
Const P_CON_CALORY_COUNT_MAX    = 6     '栄養成分表示	

'**カロリー桁数（4桁、4桁＋小数1桁）**
Const P_CON_CALORY_4KETA     = 1     '整数4桁
Const P_CON_CALORY_DECIMAL   = 2     '4桁＋小数1桁


'**MNT_調理工程表_表示内容ID.区分**
Const P_CON_HYOJINAIYO_KUBUN_LABEL      = 0     'ラベル表示
Const P_CON_HYOJINAIYO_KUBUN_FULL_PITCH = 1     '全角
Const P_CON_HYOJINAIYO_KUBUN_HALF_PITCH = 2     '半角
Const P_CON_HYOJINAIYO_KUBUN_NUMBER     = 3     '数値
Const P_CON_HYOJINAIYO_KUBUN_IMAGE      = 4     '画像
Const P_CON_HYOJINAIYO_KUBUN_SPECIAL    = 5     '半製品の倍率などの特殊パターン
Const P_CON_HYOJINAIYO_KUBUN_SYSTEM     = 6     'システム設定値
Const P_CON_HYOJINAIYO_KUBUN_DB_MENU    = 7     'DB値（メニュー）
Const P_CON_HYOJINAIYO_KUBUN_DB_RECIPE  = 8     'DB値（レシピ）


'【数値設定】
'アップロード画像のサイズ制限（kbyte）
Const P_CON_IMAGE_MAXSIZE_MENU   = 1024     'メニュー画像用
Const P_CON_IMAGE_MAXSIZE_KOUTEI = 1024     '調理工程画像用

Const P_CON_KOUTEI_COUNT_MAX       = 20     '調理工程の工程追加可能数（20までOK）

'画像アップローダーの画像ドロップ場所のサイズ指定（メニュー用、調理工程用）
Const P_CON_DROPAREA_SIZE_MENU_WIDTH    = 520   'メニュー画像：幅（px）
Const P_CON_DROPAREA_SIZE_MENU_HEIGHT   = 100   'メニュー画像：高さ（px）
Const P_CON_DROPAREA_SIZE_KOUTEI_WIDTH  = 535   '調理工程画像：幅（px）
Const P_CON_DROPAREA_SIZE_KOUTEI_HEIGHT =  60   '調理工程画像：高さ（px）

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA


'【固定文字列】
'**アレルゲン項目名**
ReDim aparrAllergenName(P_CON_ALLERGEN_COUNT_MAX)
    aparrAllergenName(0) = ""        '未使用
    aparrAllergenName(1) = "えび"
    aparrAllergenName(2) = "かに"
    aparrAllergenName(3) = "小麦"
    aparrAllergenName(4) = "そば"
    aparrAllergenName(5) = "卵"
    aparrAllergenName(6) = "乳"
    aparrAllergenName(7) = "落花生"
    aparrAllergenName(8) = "あわび"
    aparrAllergenName(9) = "いか"
    aparrAllergenName(10) = "いくら"
    aparrAllergenName(11) = "オレンジ"
    aparrAllergenName(12) = "カシューナッツ"
    aparrAllergenName(13) = "キウイフルーツ"
    aparrAllergenName(14) = "牛肉"
    aparrAllergenName(15) = "くるみ"
    aparrAllergenName(16) = "ごま"
    aparrAllergenName(17) = "さけ"
    aparrAllergenName(18) = "さば"
    aparrAllergenName(19) = "大豆"
    aparrAllergenName(20) = "鶏肉"
    aparrAllergenName(21) = "バナナ"
    aparrAllergenName(22) = "豚肉"
    aparrAllergenName(23) = "まつたけ"
    aparrAllergenName(24) = "もも"
    aparrAllergenName(25) = "やまいも"
    aparrAllergenName(26) = "りんご"
    aparrAllergenName(27) = "ゼラチン"
    aparrAllergenName(28) = "魚介類"
    aparrAllergenName(29) = "アーモンド"

'**表示項目順**
ReDim aparrDisplayOrder(P_CON_ALLERGEN_COUNT_MAX)
    aparrDisplayOrder(1) = 1
    aparrDisplayOrder(2) = 2
    aparrDisplayOrder(3) = 3
    aparrDisplayOrder(4) = 4
    aparrDisplayOrder(5) = 5
    aparrDisplayOrder(6) = 6
    aparrDisplayOrder(7) = 7
    aparrDisplayOrder(8) = 29
    aparrDisplayOrder(9) = 8
    aparrDisplayOrder(10) = 9
    aparrDisplayOrder(11) = 10
    aparrDisplayOrder(12) = 11
    aparrDisplayOrder(13) = 12
    aparrDisplayOrder(14) = 13
    aparrDisplayOrder(15) = 14
    aparrDisplayOrder(16) = 15
    aparrDisplayOrder(17) = 16
    aparrDisplayOrder(18) = 17
    aparrDisplayOrder(19) = 18
    aparrDisplayOrder(20) = 19
    aparrDisplayOrder(21) = 20
    aparrDisplayOrder(22) = 21
    aparrDisplayOrder(23) = 22
    aparrDisplayOrder(24) = 23
    aparrDisplayOrder(25) = 24
    aparrDisplayOrder(26) = 25
    aparrDisplayOrder(27) = 26
    aparrDisplayOrder(28) = 27
    aparrDisplayOrder(29) = 28

'**栄養成分項目名**
ReDim aparrNutritionName(P_CON_CALORY_COUNT_MAX)
    aparrNutritionName(0) = ""        '未使用
    aparrNutritionName(1) = "ｶﾛﾘｰ"
    aparrNutritionName(2) = "たんぱく質"
    aparrNutritionName(3) = "脂質"
    aparrNutritionName(4) = "炭水化物"
    aparrNutritionName(5) = "ナトリウム"
    aparrNutritionName(6) = "食塩相当量"

'【DB項目番号】
'**C_調理工程表**
Const P_CON_IDX_STD_KOUTEI_HEADER_KOUTEIHYOID     = 0   '調理工程表ID
Const P_CON_IDX_STD_KOUTEI_HEADER_KOUTEI_KUBUN    = 1   '調理工程区分
Const P_CON_IDX_STD_KOUTEI_HEADER_CREATE_DATETIME = 2   '作成日時
Const P_CON_IDX_STD_KOUTEI_HEADER_KOUKAI_STATUS   = 3   '公開ステータス
Const P_CON_IDX_STD_KOUTEI_HEADER_KOUKAI_DATETIME = 4   '公開日時
Const P_CON_IDX_STD_KOUTEI_HEADER_KIGYOCODE       = 5   '企業CD
Const P_CON_IDX_STD_KOUTEI_HEADER_GYOTAICODE      = 6   '業態CD
Const P_CON_IDX_STD_KOUTEI_HEADER_TENPOCODE       = 7   '店舗CD
Const P_CON_IDX_STD_KOUTEI_HEADER_MENUKUBUN       = 8   'ﾒﾆｭｰ区分
Const P_CON_IDX_STD_KOUTEI_HEADER_MENUCODE        = 9   'ﾒﾆｭｰCD
Const P_CON_IDX_STD_KOUTEI_HEADER_NEWOLDKUBUN     = 10  '新旧区分
Const P_CON_IDX_STD_KOUTEI_HEADER_RECIPE_KUBUN    = 11  'ﾚｼﾋﾟ区分
Const P_CON_IDX_STD_KOUTEI_HEADER_SUBMENUCODE     = 12  'ｻﾌﾞﾒﾆｭｰCD
Const P_CON_IDX_STD_KOUTEI_HEADER_LAYOUT_CODE     = 13  '選択レイアウトCD
Const P_CON_IDX_STD_KOUTEI_HEADER_USERID          = 14  'ﾕｰｻﾞID
Const P_CON_IDX_STD_KOUTEI_HEADER_UPDATE_DATETIME = 15  '更新日付

'**C_調理工程表詳細は個別に定義**

'**C_一時保存_調理工程表**
Const P_CON_IDX_TMP_KOUTEI_HEADER_KOUTEIHYOID     = 0   '調理工程表ID
Const P_CON_IDX_TMP_KOUTEI_HEADER_KOUTEI_KUBUN    = 1   '調理工程区分
Const P_CON_IDX_TMP_KOUTEI_HEADER_LAYOUT_CODE     = 2   '選択レイアウトCD

'**C_一時保存_調理工程表詳細は個別に定義**

'**C_履歴_調理工程表（スナップショット）**
Const P_CON_IDX_SNP_KOUTEI_HEADER_KOUTEIHYOID     = 0   '調理工程表ID
Const P_CON_IDX_SNP_KOUTEI_HEADER_KOUTEI_KUBUN    = 1   '調理工程区分
Const P_CON_IDX_SNP_KOUTEI_HEADER_CREATE_DATETIME = 2   '作成日時
Const P_CON_IDX_SNP_KOUTEI_HEADER_KOUKAI_STATUS   = 3   '公開ステータス
Const P_CON_IDX_SNP_KOUTEI_HEADER_KOUKAI_DATETIME = 4   '公開日時
Const P_CON_IDX_SNP_KOUTEI_HEADER_KIGYOCODE       = 5   '企業CD
Const P_CON_IDX_SNP_KOUTEI_HEADER_GYOTAICODE      = 6   '業態CD
Const P_CON_IDX_SNP_KOUTEI_HEADER_TENPOCODE       = 7   '店舗CD
Const P_CON_IDX_SNP_KOUTEI_HEADER_MENUKUBUN       = 8   'ﾒﾆｭｰ区分
Const P_CON_IDX_SNP_KOUTEI_HEADER_MENUCODE        = 9   'ﾒﾆｭｰCD
Const P_CON_IDX_SNP_KOUTEI_HEADER_NEWOLDKUBUN     = 10  '新旧区分
Const P_CON_IDX_SNP_KOUTEI_HEADER_RECIPE_KUBUN    = 11  'ﾚｼﾋﾟ区分
Const P_CON_IDX_SNP_KOUTEI_HEADER_SUBMENUCODE     = 12  'ｻﾌﾞﾒﾆｭｰCD
Const P_CON_IDX_SNP_KOUTEI_HEADER_LAYOUT_CODE     = 13  '選択レイアウトCD

'**C_履歴_調理工程表詳細（スナップショット）**
Const P_CON_IDX_SNP_KOUTEI_DETAIL_KOUTEIHYOID      = 0   '調理工程表ID
Const P_CON_IDX_SNP_KOUTEI_DETAIL_KOUKAI_DATETIME  = 1   '公開日時
Const P_CON_IDX_SNP_KOUTEI_DETAIL_HYOJI_NAIYOUID   = 2   '表示内容ID
Const P_CON_IDX_SNP_KOUTEI_DETAIL_CHOHYO_KOUMOKUID = 3   '帳票項目ID
Const P_CON_IDX_SNP_KOUTEI_DETAIL_EDABAN           = 4   '枝番
Const P_CON_IDX_SNP_KOUTEI_DETAIL_VALUE            = 5   '入力値

'**M_調理工程レイアウト詳細＋MNT_調理工程表_帳票項目ID＋MNT_調理工程表_表示内容ID**
Const P_CON_IDX_LAYOUT_MIX_DTL_LAYOUT_CODE         = 0   'レイアウトCD
Const P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUID    = 1   '帳票項目ID
Const P_CON_IDX_LAYOUT_MIX_DTL_KOUMOKU_NO          = 2   '項目No
Const P_CON_IDX_LAYOUT_MIX_DTL_KOUMOKU_NONDISPLAY  = 3   '項目非表示化
Const P_CON_IDX_LAYOUT_MIX_DTL_HYOJI_NAIYOID       = 4   '表示内容ID
Const P_CON_IDX_LAYOUT_MIX_DTL_CHOHYO_KOUMOKUNAME  = 5   '帳票項目名
Const P_CON_IDX_LAYOUT_MIX_DTL_DISPLAY_POSITION    = 6   '表示位置
Const P_CON_IDX_LAYOUT_MIX_DTL_HASU_KUBUN          = 7   '端数処理区分
Const P_CON_IDX_LAYOUT_MIX_DTL_HASU_KETA           = 8   '端数処理有効桁数
Const P_CON_IDX_LAYOUT_MIX_DTL_OUTPUT_FORMAT       = 9   '出力書式
Const P_CON_IDX_LAYOUT_MIX_DTL_TENPO_NONDISPLAY    = 10  '店舗非表示化
Const P_CON_IDX_LAYOUT_MIX_DTL_NOTINPUT_NONDISPLAY = 11  '未入力時非表示化
Const P_CON_IDX_LAYOUT_MIX_CHO_LOOP_ONOFF                 = 12  '繰返し有無
Const P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_COLUMUN_BYTE      = 13  '列バイト数
Const P_CON_IDX_LAYOUT_MIX_CHO_NUMBEROF_ROW               = 14  '行数
Const P_CON_IDX_LAYOUT_MIX_NAY_KUBUN               = 15 '区分
Const P_CON_IDX_LAYOUT_MIX_NAY_INPUT_SOURCE        = 16 '入力元
Const P_CON_IDX_LAYOUT_MIX_NAY_DEFAULT_NAME        = 17 '標準帳票項目名
Const P_CON_IDX_LAYOUT_MIX_NAY_FORMAT_TYPE         = 18 '書式種別
Const P_CON_IDX_LAYOUT_MIX_NAY_HINTS               = 19 '入力時注意事項

'**M_企業食材（半製品用）**
Const P_CON_IDX_K_SHOKUZAI_KIGYOCODE                    = 0     '企業CD
Const P_CON_IDX_K_SHOKUZAI_K_SHOKUZAICODE               = 1     '企業食材CD
Const P_CON_IDX_K_SHOKUZAI_K_SHOKUZAINAME               = 2     '企業食材名称
Const P_CON_IDX_K_SHOKUZAI_K_SHOKUZAIKANA               = 3     '企業食材ｶﾅ名称
Const P_CON_IDX_K_SHOKUZAI_HANSEIHINKUBUN               = 4     '半製品区分
Const P_CON_IDX_K_SHOKUZAI_NEWSIIRESAKI_STARTDAY        = 5     '新仕入先開始日
Const P_CON_IDX_K_SHOKUZAI_SHOKUZAI_ID_OLD              = 6     '旧食材ID
Const P_CON_IDX_K_SHOKUZAI_SHOKUZAI_ID_NEW              = 7     '新食材ID
Const P_CON_IDX_K_SHOKUZAI_DAIBUNRUICODE                = 8     '大分類CD
Const P_CON_IDX_K_SHOKUZAI_CHUBUNRUICODE                = 9     '中分類CD
Const P_CON_IDX_K_SHOKUZAI_HAISOKUBUN                   = 10    '配送区分
Const P_CON_IDX_K_SHOKUZAI_HAISOBUMONCODE               = 11    '配送部門CD
Const P_CON_IDX_K_SHOKUZAI_CHORITANICODE                = 12    '調理単位CD
Const P_CON_IDX_K_SHOKUZAI_CHORI_BAIRITSU               = 13    '調理倍率
Const P_CON_IDX_K_SHOKUZAI_HAIKIRITSU                   = 14    '廃棄率
Const P_CON_IDX_K_SHOKUZAI_SIIREKUBUN                   = 15    '仕入区分
Const P_CON_IDX_K_SHOKUZAI_KEIHIKUBUN                   = 16    '経費区分
Const P_CON_IDX_K_SHOKUZAI_TANABANCODE                  = 17    '棚番CD
Const P_CON_IDX_K_SHOKUZAI_HONBU_ZAIKOTANI              = 18    '本部在庫単位
Const P_CON_IDX_K_SHOKUZAI_HONBU_HACCHUTANI             = 19    '本部発注単位
Const P_CON_IDX_K_SHOKUZAI_HONBU_IRISU                  = 20    '本部入数
Const P_CON_IDX_K_SHOKUZAI_NEWFURIKAETANKA_STARTDAY     = 21    '新振替単価開始日
Const P_CON_IDX_K_SHOKUZAI_FURIKAETANKA_OLD             = 22    '振替単価
Const P_CON_IDX_K_SHOKUZAI_FURIKAETANKAKUBUN_OLD        = 23    '振替単価適用区分
Const P_CON_IDX_K_SHOKUZAI_FURIKAETANKA_NEW             = 24    '新振替単価
Const P_CON_IDX_K_SHOKUZAI_FURIKAETANKAKUBUN_NEW        = 25    '新振替単価適用区分
Const P_CON_IDX_K_SHOKUZAI_HANSEIHIN_GENKA_OLD          = 26    '半製品原価
Const P_CON_IDX_K_SHOKUZAI_HAISO_PATTERNCODE            = 27    '本部配送ﾊﾟﾀｰﾝCD
Const P_CON_IDX_K_SHOKUZAI_SHOHINKUBUN                  = 28    '商品区分
Const P_CON_IDX_K_SHOKUZAI_JISHA_KANRIKOUMOKU           = 29    '自社管理項目
Const P_CON_IDX_K_SHOKUZAI_LOSS_KANRIKUBUN              = 30    'ロス管理対象区分
Const P_CON_IDX_K_SHOKUZAI_NEWHANSEIHIN_STARTDAY        = 31    '新半製品開始日
Const P_CON_IDX_K_SHOKUZAI_HANSEIHIN_GENKA_NEW          = 32    '新半製品原価
Const P_CON_IDX_K_SHOKUZAI_SHOKUZAI_OYA_CODE            = 33    '食材親CD
Const P_CON_IDX_K_SHOKUZAI_HANSEIHIN_STARTDAY           = 34    '半製品取扱開始日
Const P_CON_IDX_K_SHOKUZAI_HANSEIHIN_ENDDAY             = 35    '半製品取扱終了日
Const P_CON_IDX_K_SHOKUZAI_USERID                       = 36    'ﾕｰｻﾞID
Const P_CON_IDX_K_SHOKUZAI_UPDATE_DATETIME              = 37    '更新日付

%>
