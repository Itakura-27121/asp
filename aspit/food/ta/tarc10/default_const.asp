<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tarc10"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_URIAGE                 'ポータルシステムID
    apSpec.strTitleBrowser   = "時間別客層売上"                     'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TA_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../tarc10/default.css?20141211a"    'プログラム固有CSS'
    apSpec.strProgramJs      = "../tarc10/default.js?20141211a"     'プログラム固有JS'

'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 1007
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
Const P_CON_SHORI_MODE_KENSAKU    = 1    '検索画面

'【結果コード】
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE        = 101   '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE        = 102   '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_GYOTAI_MASTER_NONE       = 103   '業態マスタに必要なデータが存在しませんでした。
Const P_CON_RESULT_CODE_CHIKU_MASTER_NONE        = 104   '地区マスタに必要なデータが存在しませんでした。
Const P_CON_RESULT_CODE_JIKANTAI_MASTER_NONE     = 105   '時間帯マスタ(売上基本マスタ)に必要なデータが存在しませんでした。
Const P_CON_RESULT_CODE_URIAGEKIHON_MASTER_NONE  = 106   '売上基本マスタに必要なデータが存在しませんでした。
Const P_CON_RESULT_CODE_JIKANTAI_MST_SOUI_ARI    = 107   '時間帯の設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。
Const P_CON_RESULT_CODE_URIAGEKIHON_MST_SOUI_ARI = 108   '売上基本マスタの設定が異なりますので合計は表示できません。<br>同一条件になるように条件を絞って検索してください。
Const P_CON_RESULT_CODE_SANSHOUKIKAN_GAI         = 109   '参照期間外です。<br>年度：yyyy、月度：yyyy/mm、日：yyyy/mm/dd以降のデータが参照可能です。

'【対象期間(指定単位)】
Const P_CON_YEAR  = 1               '年度
Const P_CON_MONTH = 2               '月度
Const P_CON_DAY   = 3               '日

'【対象期間(指定範囲)】
Const P_CON_TANJITU = 1             '単日指定
Const P_CON_HANI    = 2             '範囲指定

'【出力パターン】
Const P_CON_JIKANTAI_BETU = 1       '時間帯別
Const P_CON_JIKAN_BETU    = 2       '時間別
Const P_CON_KYAKUSOU_BETU = 3       '客層別
Const P_CON_KOUMOKU_BETU  = 4       'カテゴリ別

'【出力順】
Const P_CON_CODE_JUN     = 1        'コード順
Const P_CON_KUMISUU_JUN  = 2        '組数順
Const P_CON_KYAKUSUU_JUN = 3        '客数順
Const P_CON_KINGAKU_JUN  = 4        '金額順

'【出力区分】
Const P_CON_CHIKU  = 1              '地区別
Const P_CON_GYOTAI = 2              '業態別
Const P_CON_TENPO  = 3              '店舗別

'【出力内容】
Const P_CON_MEISAI        = 1       '店舗明細
Const P_CON_GOUKEI        = 2       '合計のみ
Const P_CON_MEISAI_GOUKEI = 3       '店舗明細＋総合計

'【組数・客数出力単位】
Const P_CON_KYAKUSUU_TANI_1    = 1  '1/1単位
Const P_CON_KYAKUSUU_TANI_1000 = 2  '1/1000単位

'【金額出力単位】
Const P_CON_KINGAKU_TANI_1    = 1   '一円単位
Const P_CON_KINGAKU_TANI_1000 = 2   '千円単位
Const P_CON_KINGAKU_TANI_100  = 3   '百万円単位

'【時間帯セレクト】
Const P_CON_JIKANTAI_EVERY = "0"    '全ての時間帯
Const P_CON_GYOTAI_EVERY   = 0      '企業の時間帯リストのとき業態CD=0とする
Const P_CON_DUMMY_GYOTAI   = -1     'ダミー業態CD(SQLの分岐のために使用する業態CD)

'【客層セレクト】
Const P_CON_KYAKUSOU_EVERY = "0"    '全ての客層

'【カテゴリセレクト】
Const P_CON_KOUMOKU_EVERY    = 0    '全てのカテゴリ
Const P_CON_KOUMOKU_KUMISUU  = 1    '組数
Const P_CON_KOUMOKU_KYAKUSUU = 2    '客数
Const P_CON_KOUMOKU_KINGAKU  = 3    '金額

'【企業セレクト】
Const P_CON_KIGYO_EVERY = 0         '全ての企業

'【店舗セレクト】
Const P_CON_SOUGOUKEI       = 99999 '総合計
Const P_CON_DUMMY_SOUGOUKEI = 11111 'ダミー総合計(マスタ相違ありのときの総合計のこと)

'【マスタ相違チェック】
Const P_CON_SOUI_NASHI   = 0        '相違なし
Const P_CON_URIAGE_MST   = 1        '売上基本マスタに相違あり
Const P_CON_JIKANTAI_MST = 2        '時間帯マスタに相違あり

'【企業情報をUPDATE】
Const P_CON_TENPO_UPDATE     = 0    '店舗
Const P_CON_SOUGOUKEI_UPDATE = 1    '総合計

'【ワーク登録時、明細行か合計行か総合計行かを判断】
Const P_CON_DETAILS     = 1         '明細
Const P_CON_TOTAL       = 2         '合計
Const P_CON_GRAND_TOTAL = 3         '総合計

'【区分値】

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


%>
