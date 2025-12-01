<!-- default_const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 17.3.23 No.16_074 取引設定マスタの改修  新規作成 by 益田
'*              : Rev 19.3.15 No.18_015 軽減税率対応(s-57) 基本設定、取引設定情報の項目追加 by田原
'*              : Rev 23.4.20   V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 23.6.12   V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 24.02.21  V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285）by メーダーヴィ
'*              : Rev 24.3.6 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.5.15 V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 村山
'*              : Rev 24.5.31 V2A9-869 請求書システムのFC対応（s-1268） by 山下
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.23 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'*              : Rev 25.12.1   V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 高柳
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "tmfd90"                            '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_SHIIRE                 'ポータルシステムID
    apSpec.strTitleBrowser   = "取引設定マスタ"                     'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TM_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../tmfd90/default.css?20251201"    'プログラム固有CSS'
    apSpec.strProgramJs      = "../tmfd90/default.js?20141211a"    'プログラム固有JS'


'【共通スタイル】
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13051
Const P_CON_SUB_TITLE_NO = 0

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
Dim apstrWkComType
Dim apblnIsAspit    'Aspit管理者の場合True（年のテキスト表示判定など）
apstrComType    = Trim(Session("ComType"))                      '※非ajaxではセッションチェック後に再設定
apstrWkComType  = Trim(Session("wk_ComType"))                   '※非ajaxではセッションチェック後に再設定
apblnIsAspit    = (apstrComType = CON_ASPIT)                    '※非ajaxではセッションチェック後に再設定

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION                          （[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI                         （[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO                          （[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION                   （[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO   （[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim aplngMstReferType
aplngMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd  = cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim aplngLogonEigyoshoCd
aplngLogonEigyoshoCd    = cfTryCLng(Trim(Session("wk_BrcCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId    = Trim(Session("LogonId"))                  '※非ajaxではセッションチェック後に再設定

'【サーバー名】
Dim apstrServerName
apstrServerName     = cfGetServerName()

'【店舗区分】※定数はfood/common_t/vbs_const.aspで定義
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
Const P_CON_SHORI_MODE_KENSAKU      = 1    '検索画面
Const P_CON_SHORI_MODE_CSV_DOWNLOAD = 2    '自社管理コードCSVダウンロード


'【結果コード】※G_CON_…はfood/common_t/vbs_const.aspで定義
'Const G_CON_RESULT_CODE_SUCCESSFUL                 = 0         '成功
'Const G_CON_RESULT_CODE_NO_DATA                    = 1         'データ無し
'Const G_CON_RESULT_CODE_DUPLICATE                  = 2         '重複あり
'Const G_CON_RESULT_CODE_UPDATED_OTHER              = 3         '他ユーザ更新済
'Const G_CON_RESULT_CODE_REPORT_SERVER_ERROR        = 4         'レポートサーバーエラー
Const P_CON_RESULT_CODE_KIGYO_MASTER_NONE           = 101       '企業マスタが登録されていません。
Const P_CON_RESULT_CODE_TENPO_MASTER_NONE           = 102       '店舗マスタが登録されていません。
Const P_CON_RESULT_CODE_JUCHU_KIHON_MASTER_NONE     = 103       '受注基本マスタが登録されていません。
Const P_CON_RESULT_CODE_SHIIRESAKI_MASTER_NONE      = 104       '企業仕入先マスタが登録されていません。
Const P_CON_RESULT_CODE_OTHER_DEL                   = 200       '他ユーザによりデータが削除されています。
'Const G_CON_RESULT_CODE_NG_RETRY_POSSIBLE          = 8888      'エラー（リトライ可能）
'Const G_CON_RESULT_CODE_NG                         = 9999      'エラー


'【区分値】
'検索条件部：設定有無項目
Const P_CON_SETTING_EXISTS         = 0    '設定済
Const P_CON_SETTING_NONE           = 1    '未設定
Const P_CON_SETTING_ALLSETTING     = 2    '全て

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
'月末日
Const P_CON_MONTH_LAST_DAY = 99

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【営業所設定表示件数リスト】
Dim aparrEigyoshoSearchMaxCount(4)
aparrEigyoshoSearchMaxCount(0) = 5
aparrEigyoshoSearchMaxCount(1) = 10
aparrEigyoshoSearchMaxCount(2) = 15
aparrEigyoshoSearchMaxCount(3) = 20
aparrEigyoshoSearchMaxCount(4) = 25

'【自社管理コード設定表示件数リスト】
Dim aparrJishaKanriCodeSearchMaxCount(4)
aparrJishaKanriCodeSearchMaxCount(0) = 5
aparrJishaKanriCodeSearchMaxCount(1) = 10
aparrJishaKanriCodeSearchMaxCount(2) = 15
aparrJishaKanriCodeSearchMaxCount(3) = 20
aparrJishaKanriCodeSearchMaxCount(4) = 25

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

'【銀行セレクトボックス用レイヤ階層】
Const P_CON_BANK_SELECT_LAYER_LEVEL_TWO = 2
Const P_CON_BANK_SELECT_LAYER_LEVEL_THREE = 3

'【銀行セレクトボックス用選択肢】
Const P_CON_BANK_SELECT_NON = 0
Const P_CON_BANK_BRANCH_SELECT_NON = 0


'【基本設定レイヤ】
'項目インデックス
Const P_CON_BASE_SETTING_DATA_INDEX_CODE = 0        
Const P_CON_BASE_SETTING_DATA_INDEX_NAME = 1
Const P_CON_BASE_SETTING_DATA_INDEX_RYAKUSHO = 2
Const P_CON_BASE_SETTING_DATA_INDEX_ZIPCODE = 3
Const P_CON_BASE_SETTING_DATA_INDEX_ADDR1 = 4
Const P_CON_BASE_SETTING_DATA_INDEX_ADDR2 = 5
Const P_CON_BASE_SETTING_DATA_INDEX_TEL = 6
Const P_CON_BASE_SETTING_DATA_INDEX_FAX = 7
Const P_CON_BASE_SETTING_DATA_INDEX_BANK_CODE = 8
Const P_CON_BASE_SETTING_DATA_INDEX_BANK_BRANCH_CODE = 9
Const P_CON_BASE_SETTING_DATA_INDEX_YOKIN_TYPE = 10
Const P_CON_BASE_SETTING_DATA_INDEX_KOUZA_NUMBER = 11
Const P_CON_BASE_SETTING_DATA_INDEX_KOUZA_NAME = 12
'軽減税率対応分
Const P_CON_BASE_SETTING_DATA_INDEX_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO = 13
Const P_CON_BASE_SETTING_DATA_INDEX_DAIHYO_TAX_RATE_KUBUN = 14
Const P_CON_BASE_SETTING_DATA_INDEX_ZIGYOSYA_KUBUN = 15
Const P_CON_BASE_SETTING_DATA_INDEX_TAX_SANTEI_KUBUN = 16
Const P_CON_BASE_SETTING_DATA_INDEX_DATE_ZIGYOSYA_NO = 17
Const P_CON_BASE_SETTING_DATA_INDEX_ZIGYOSYA_KUBUN_NEW = 18
Const P_CON_BASE_SETTING_DATA_INDEX_TAX_SANTEI_KUBUN_NEW = 19
Const P_CON_BASE_SETTING_DATA_INDEX_DATE_ZIGYOSYA_START = 20

Const P_CON_DATA_VALUE_YOKIN_TYPE_FUTSU = 0    ' 預金種別_普通
Const P_CON_DATA_VALUE_YOKIN_TYPE_TOUZA = 1    ' 預金種別_当座
Const P_CON_DATA_VALUE_YOKIN_TYPE_NON = 9      ' 預金種別_選択なし

Const INITIALS_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO = "T"

Const P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN = 0 '軽減税率
Const P_CON_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_HYOZYUN = 1 '標準税率

'事業者区分
Const P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_NON = 0       '未選択
Const P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_KAZEI = 1     '課税事業者
Const P_CON_DATA_VALUE_ZIGYOSYA_KUBUN_MENZEI = 2    '免税事業者

'税額算定区分
Const P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_GENERAL = 0    '一般課税
Const P_CON_DATA_VALUE_TAX_SANTEI_KUBUN_SIMPLE = 1     '簡易課税
    
'事業者登録番号出力適用日カレンダー垂直位置
Const P_CON_TOP_ZIGYOSYA_TOUROKU_NUM_CALENDER = 160

'【取引設定レイヤ】
' 取引設定ﾏｽﾀの選択企業の有無
Const P_CON_KIGYO_SETTING_DATA_EXIST = 1     ' 取引設定に存在する
Const P_CON_KIGYO_SETTING_DATA_NOT_EXIST = 0 ' 取引設定に存在しない

' 取引設定ﾏｽﾀの処理区分
Const P_CON_KIGYO_SETTING_INSERT = 0        ' 登録
Const P_CON_KIGYO_SETTING_UPDATE = 1        ' 更新

'タブ切り替え
Const P_CON_TAB_TORIHIKI   = 1   '取引設定情報タブ
Const P_CON_TAB_SEIKYUSAKI = 2   '請求先情報タブ
Const P_CON_TAB_SEIKYUMOTO = 3   '請求元情報タブ

' ラベル切り替えによる更新対象ﾌﾗｸﾞ
Const P_CON_KIGYO_SETTING_DATA_LABEL_UPDATE_OFF = 0     ' 更新対象
Const P_CON_KIGYO_SETTING_DATA_LABEL_UPDATE_ON = 1      ' 更新非対象

' ラベル切り替えによる更新対象ﾌﾗｸﾞ
Const P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_ON = 1    ' ﾏｽﾀ表示（ラベル表示
Const P_CON_KIGYO_SETTING_DATA_MASTER_DISPLAY_OFF = 0   ' ﾏｽﾀ非表示（テキストボックス表示

' 伝票制御区分
Const P_CON_KIGYO_SETTING_DATA_DENPYO_SEIGYO_NON = 0            ' 無し
Const P_CON_KIGYO_SETTING_DATA_DENPYO_SEIGYO_ALWAYS = 1         ' 発注分常時
Const P_CON_KIGYO_SETTING_DATA_DENPYO_SEIGYO_SOHO_ALWAYS = 2    ' 双方確定後（発注分常時）
Const P_CON_KIGYO_SETTING_DATA_DENPYO_SEIGYO_SOHO = 3           ' 双方確定後

'支払区分
Const P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_BEFORE = 1       '土日祝祭日前
Const P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_AFTER  = 2       '土日祝祭日明け
Const P_CON_KIGYO_SETTING_DATA_PAYMENT_KBN_UNRELATED = 0    '土日祝祭日考慮しない


' 項目インデックス
' 取引設定情報タブ
Const P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_NAME = 0                         ' 企業名称
Const P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_CODE = 1                         ' 企業CD
Const P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_RYAKUSHO = 2                     ' 企業略称
Const P_CON_KIGYO_SETTING_DATA_INDEX_JIDO_SYUKKA_KBN = 3                    ' 自動出荷区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_KENPIN_SEIGYO_KBN = 4                  ' 検品制御区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_DENPYO_SEIGYO_KBN = 5                  ' 伝票制御区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_SOUBAHIN_KBN = 6                       ' 相場品使用区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_OROSHIZAIKO_KBN = 7                    ' 卸在庫管理使用区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_FTP_SYUKKA_DATA_KBN = 8                ' FTP出荷ﾃﾞｰﾀ更新区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_HACCHU_COMMENT_KBN = 9                 ' 発注時ｺﾒﾝﾄ使用区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_HACCHU_COMMENT_MAIL_KBN = 10           ' 発注ｺﾒﾝﾄﾒｰﾙ受信区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_TSUIKA_HAISO_KBN = 11                  ' 追加配送区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_NKA_USE_KBN = 12                       ' N価使用区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_KIGYO_EIGYOSHO_KBN = 13                ' 企業営業所設定区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_SYUKKA_DATA_AUTO_SYOKUZAI_CD_KBN = 14  ' 出荷ﾃﾞｰﾀ自動企業食材CD設定区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_SHIMEBI = 15                           ' 締日
Const P_CON_KIGYO_SETTING_DATA_INDEX_ZANDAKA_KANRI_KBN = 16                 ' 残高管理区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_SITE = 17                      ' 支払ｻｲﾄ
Const P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_KBN = 18                       ' 支払区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_DAY = 19                       ' 支払日
Const P_CON_KIGYO_SETTING_DATA_INDEX_PAYMENT_METHOD = 20                    ' 支払方法
Const P_CON_KIGYO_SETTING_DATA_INDEX_TAX_CALC_KBN = 21                      ' 消費税計算区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KBN = 22                           ' 消費税区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_TAX_HASU_DIGIT = 23                    ' 消費税端数桁数
Const P_CON_KIGYO_SETTING_DATA_INDEX_TAX_HASU_EXEC_KBN = 24                 ' 消費税端数処理区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_SETTEI_KENGEN_KBN = 75                 ' 特定項目設定権限区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYU_SYSTEM_SYUTSURYOKU_KBN = 76     ' 請求システム出力区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_JISHA_KANRI_CODE_USE_KUBUN = 77        ' 自社管理コード使用区分
' 請求先情報タブ
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_DISPLAY_KBN = 25             ' 企業名表示区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME = 26                         ' 表示企業名称
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_MASTER = 27                  ' 表示企業名称_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_DISPLAY_KBN = 28          ' 請求先住所表示区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ZIPCODE = 29                      ' 請求先郵便番号
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDR1 = 30                        ' 請求先所在地1
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDR2 = 31                        ' 請求先所在地2
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ZIPCODE_MASTER = 32               ' 請求先郵便番号_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDR1_MASTER = 33                 ' 請求先所在地1_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDR2_MASTER = 34                 ' 請求先所在地2_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_FC_KBN = 35                       ' FCオーナー名表示設定
' 請求元情報タブ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_DISPLAY_KBN = 36             ' 自社名表示区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME = 37                         ' 表示自社名称
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_MASTER = 38                  ' 表示自社名称_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_DISPLAY_KBN = 39          ' 請求元住所表示区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ZIPCODE = 40                      ' 請求元郵便番号
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDR1 = 41                        ' 請求元所在地1
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDR2 = 42                        ' 請求元所在地2
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_TEL = 43                          ' 請求元電話番号
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_FAX = 44                          ' 請求元FAX番号
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ZIPCODE_MASTER = 45               ' 請求元郵便番号_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDR1_MASTER = 46                 ' 請求元所在地1_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDR2_MASTER = 47                 ' 請求元所在地2_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_TEL_MASTER = 48                   ' 請求元電話番号_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_FAX_MASTER = 49                   ' 請求元FAX番号_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_FURIKOMI_DISPLAY_KBN = 50         ' 振込先情報表示設定
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_CODE = 51                    ' 請求元取引銀行CD
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_BRANCH_CODE = 52             ' 請求元取引銀行支店CD
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_YOKIN_TYPE = 53                   ' 請求元予金種別
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_ACCOUNT_NUMBER = 54          ' 請求元口座番号
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_ACCOUNT_NAME = 55            ' 請求元口座名
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_CODE_MASTER = 56             ' 請求元取引銀行CD_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_NAME_MASTER = 57             ' 請求元取引銀行名_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_BRANCH_CODE_MASTER = 58      ' 請求元取引銀行支店CD_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_BRANCH_NAME_MASTER = 59      ' 請求元取引銀行支店名_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_YOKIN_TYPE_MASTER = 60            ' 請求元予金種別_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_ACCOUNT_NUMBER_MASTER = 61   ' 請求元口座番号_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_ACCOUNT_NAME_MASTER = 62     ' 請求元口座名_ﾏｽﾀ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_EIGYOSHO_OUTPUT_KBN = 63          ' 営業所指定出力時設定
Const P_CON_KIGYO_SETTING_DATA_INDEX_EXIST_SELECTED_KIGYO_SETTING = 64      ' 選択企業の取引設定ﾏｽﾀの有無
' 請求先情報_表示制御用
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_NAME_MASTER_DISPLAY_FLG = 65      ' 表示企業名称ﾏｽﾀ表示ﾌﾗｸﾞ
Const P_CON_KIGYO_SETTING_DATA_INDEX_SAKI_ADDRESS_MASTER_DISPLAY_FLG = 66   ' 請求先所在地ﾏｽﾀ表示ﾌﾗｸﾞ
' 請求元情報_表示制御用
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_NAME_MASTER_DISPLAY_FLG = 67      ' 自社表示名称ﾏｽﾀ表示ﾌﾗｸﾞ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_ADDRESS_MASTER_DISPLAY_FLG = 68   ' 請求元所在地ﾏｽﾀ表示ﾌﾗｸﾞ
Const P_CON_KIGYO_SETTING_DATA_INDEX_MOTO_BANK_MASTER_DISPLAY_FLG = 69      ' 請求元取引銀行ﾏｽﾀ表示ﾌﾗｸﾞ
'軽減税率対応分
Const P_CON_KIGYO_SETTING_DATA_INDEX_DAIHYO_TAX_RATE_KUBUN = 70                     ' 代表消費税率区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KEISANHOUHOU_KIRIKAE_GETSUDO = 71          ' 消費税計算方法切替月度
Const P_CON_KIGYO_SETTING_DATA_INDEX_TAX_KEISANHOUHOU_KUBUN = 72                    ' 消費税計算方法区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_SEIKYUSYO_HAKKOU_ZIGYOSYA_NO_OUTPUT_KUBUN = 73 '適格請求書発行事業者登録番号出力区分
'店舗毎単価使用区分
Const P_CON_KIGYO_SETTING_DATA_INDEX_TENPOGOTO_TANKA_USE_KUBUN = 74 '店舗毎単価使用区分
Const P_CON_COL_INVOICE_REGISTRATION_NUMBER                    = 78         '適格請求書発行事業者登録番号

' DBテーブル項目用定数
' 取引設定情報タブ
Const P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_NON = 0                    ' 自動出荷区分_なし
Const P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_ON = 1                     ' 自動出荷区分_発注分
Const P_CON_KIGYO_SETTING_DATA_VALUE_JIDO_SYUKKA_ALL = 2                    ' 自動出荷区分_前伝票
Const P_CON_KIGYO_SETTING_DATA_VALUE_FTP_JISYA = 0                          ' FTP出荷ﾃﾞｰﾀ更新区分_自社
Const P_CON_KIGYO_SETTING_DATA_VALUE_FTP_ASPIT = 1                          ' FTP出荷ﾃﾞｰﾀ更新区分_ASPIT
'軽減税率対応分
Const P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_BASE_CONFORM = -1 '基本設定に準拠する
Const P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_KEIGEN = 0        '軽減税率
Const P_CON_KIGYO_SETTING_DATA_VALUE_DAIHYO_TAX_RATE_KUBUN_HYOZYUN = 1       '標準税率

'特定項目設定権限区分
Const P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO = 1       '企業
Const P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI = 2  '仕入先

'支払ｻｲﾄ
Const P_CON_SHIHARAI_SITE_TOUGETSU = 0        '当月
Const P_CON_SHIHARAI_SITE_ONE_MONTH  = 1      '翌月
Const P_CON_SHIHARAI_SITE_TWO_MONTHS = 2      '翌々月
Const P_CON_SHIHARAI_SITE_THREE_MONTHS = 3    '3ヶ月後

'支払方法
Const P_CON_SHIHARAI_HOUHOU_FURIKOMI = 0    '振込
Const P_CON_SHIHARAI_HOUHOU_GENKIN   = 1    '現金
Const P_CON_SHIHARAI_HOUHOU_KOGITTE  = 2    '小切手
Const P_CON_SHIHARAI_HOUHOU_TEGATA   = 3    '手形
Const P_CON_SHIHARAI_HOUHOU_SOUSAI   = 4    '相殺

'消費税区分
Const P_CON_SHOHIZEI_KUBUN_SOTOZEI = 0          '外税
Const P_CON_SHOHIZEI_KUBUN_UCHIZEI = 1          '内税
Const P_CON_SHOHIZEI_KUBUN_HIKAZEI = 2          '非課税

'消費税計算区分
Const P_CON_SHOHIZEI_KEISAN_KUBUN_KIGYO  = 0          '企業請求単位
Const P_CON_SHOHIZEI_KEISAN_KUBUN_DENPYO = 1          '伝票請求単位
Const P_CON_SHOHIZEI_KEISAN_KUBUN_TENPO  = 2          '店舗請求単位
Const P_CON_SHOHIZEI_KEISAN_KUBUN_BUMON  = 3          '部門請求単位
Const P_CON_SHOHIZEI_KEISAN_KUBUN_EIGYOUSYO  = 4      '営業所請求単位

'請求システム出力区分
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_A = "A"   'A：発行先企業
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_B = "B"   'B：発行先企業>発行先店舗
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_C = "C"   'C：発行先企業>発行先店舗>発行先部門
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_D = "D"   'D：発行元営業所>発行先企業
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_E = "E"   'E：発行元営業所>発行先企業>発行先店舗
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_F = "F"   'F：発行元営業所>発行先企業>発行先店舗>発行先部門
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_G = "G"   'G：発行先FCオーナー企業
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_H = "H"   'H：発行先FCオーナー企業>発行先店舗
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_I = "I"   'I：発行先FCオーナー企業>発行先店舗>発行先部門
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_J = "J"   'J：発行元営業所>発行先FCオーナー企業
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_K = "K"   'K：発行元営業所>発行先FCオーナー企業>発行先店舗
Const P_CON_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN_L = "L"   'L：発行元営業所>発行先FCオーナー企業>発行先店舗>発行先部門

'消費税端数処理区分
Const P_CON_HASU_SHORIKUBUN_KIRISUTE     = 0       '切り捨て
Const P_CON_HASU_SHORIKUBUN_SHISHAGONYU  = 1       '四捨五入
Const P_CON_HASU_SHORIKUBUN_KIRIAGE      = 2       '切り上げ


' 請求先情報タブ
Const P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_KIGYO_NAME = 2                   ' 企業名称表示区分_空白表示
Const P_CON_KIGYO_SETTING_DATA_VALUE_BLANK_JISYA_NAME = 2                   ' 自社名称表示区分_空白表示

' 請求元情報タブ
Const P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_EIGYOSHO = 0      ' 営業所指定出力時設定_営業所情報を表示
Const P_CON_KIGYO_SETTING_DATA_VALUE_MOTO_EIGYOSHO_OUTPUT_SHIIRESAKI = 1    ' 営業所指定出力時設定_仕入先情報を表示

' 後述のON/OFF形式の値を持つ項目の区分用
Const P_CON_KIGYO_SETTING_DATA_VALUE_KBN_OFF = 0
Const P_CON_KIGYO_SETTING_DATA_VALUE_KBN_ON = 1
' 発注時ｺﾒﾝﾄ使用区分             使用しない/使用する
' 発注ｺﾒﾝﾄﾒｰﾙ受信区分            受信しない/受信する
' 追加配送区分                   使用しない/使用する
' N価使用区分                    使用しない/使用する
' 自社管理コード使用区分         使用しない/使用する
' 企業営業所設定区分             不可/可
' 出荷ﾃﾞｰﾀ自動企業食材CD設定区分 自動設定しない/自動設定する
' 企業名表示区分                 表示しない/表示する
' 請求先住所表示区分             表示しない/表示する
' FCオーナー名表示設定           表示しない/表示する
' 自社名表示区分                 表示しない/表示する
' 請求元住所表示区分             表示しない
' 振込先情報表示設定             表示しない

'【営業所設定レイヤ】
Const P_CON_EIGYOSHO_SETTING_CHECK_ALL_ON = 1                    ' 「全ての営業所」選択_あり

'【自社管理コード設定レイヤ】
Const P_CON_IDX_JISHAKANRICODE_AJAX_SEARCH           = 1   '検索実行
Const P_CON_IDX_JISHAKANRICODE_AJAX_PAGINATION       = 2   'ページネーション
Const P_CON_IDX_JISHAKANRICODE_AJAX_TEMPSAVE         = 3   '一時保存
Const P_CON_IDX_JISHAKANRICODE_AJAX_DOWNLOAD         = 4   'レイヤ内ダウンロードボタン

'テーブルカラム用
Const P_CON_IDX_JISHAKANRICODE_SETTING_KIGYOCD       = 0   '企業CD
Const P_CON_IDX_JISHAKANRICODE_SETTING_TENPOCD       = 1   '店舗CD
Const P_CON_IDX_JISHAKANRICODE_SETTING_BUMONCD       = 2   '部門CD
Const P_CON_IDX_JISHAKANRICODE_SETTING_JISHAKANRICD  = 3   '自社管理CD
Const P_CON_IDX_JISHAKANRICODE_SETTING_TANNIKUBUN    = 4   '設定単位区分
Const P_CON_IDX_JISHAKANRICODE_SETTING_VALIDKUBUN    = 5   '有効設定区分
Const P_CON_IDX_JISHAKANRICODE_SETTING_MEISHO        = 6   '名称
Const P_CON_IDX_JISHAKANRICODE_SETTING_ROWNUMBER     = 7   '行番号
'設定単位区分・有効設定区分
Const P_CON_IDX_JISHAKANRICODE_SETTINGTANI_KIGYO     = "1"   '企業
Const P_CON_IDX_JISHAKANRICODE_SETTINGTANI_TENPO     = "2"   '店舗
Const P_CON_IDX_JISHAKANRICODE_SETTINGTANI_BUMON     = "3"   '部門

'【自社管理コードCSVダウンロード】
Const P_CON_CSV_DOWNLOAD_FILENAME = "jishakanri.csv"

' ダウンロード対象テーブルのIDX
Const P_CON_IDX_CSVDOWNLOAD_SHIIRESAKICD    = 0   '仕入先CD
Const P_CON_IDX_CSVDOWNLOAD_KIGYOCD         = 1   '企業CD
Const P_CON_IDX_CSVDOWNLOAD_TENPOCD         = 2   '店舗CD
Const P_CON_IDX_CSVDOWNLOAD_BUMONCD         = 3   '部門CD
Const P_CON_IDX_CSVDOWNLOAD_JISHAKANRICD    = 4   '自社管理CD

'【自社管理コードCSVアップロード】
' アップロード対象テーブルのIDX
Const P_CON_IDX_CSVUPLOAD_SHIIRESAKICD    = 0   '仕入先CD
Const P_CON_IDX_CSVUPLOAD_KIGYOCD         = 1   '企業CD
Const P_CON_IDX_CSVUPLOAD_TENPOCD         = 2   '店舗CD
Const P_CON_IDX_CSVUPLOAD_BUMONCD         = 3   '部門CD
Const P_CON_IDX_CSVUPLOAD_JISHAKANRICD    = 4   '自社管理CD

Const P_CON_AJAX_TIMEOUT = 150000
Const P_CON_FORREADING = 1 '読み込み
Const P_CON_UPLOAD_FILENAME = "jishakanri.csv"
Const P_CON_HEADER_FORMAT = "仕入先CD,企業CD,店舗CD,部門CD,自社管理CD"
'ヘッダー名
Const P_CON_HEADER_SHIIRESAKICD = "仕入先CD"
Const P_CON_HEADER_KIGYOCD      = "企業CD"
Const P_CON_HEADER_TENPOCD      = "店舗CD"
Const P_CON_HEADER_BUMONCD      = "部門CD"
Const P_CON_HEADER_JISHAKANRICD = "自社管理CD"

%>
