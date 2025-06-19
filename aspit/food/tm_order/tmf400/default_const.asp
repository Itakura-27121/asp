<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.7.3   新規作成 by 安田
'*              : Rev 15.7.13  引き継ぎ製造 by 藤本
'*              : Rev 15.11.10 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.5.9   センターフィー設定の項目追加と全企業オープン（No.15_086 仕入データアップロード） by 高木
'*              : Rev 16.9.16  [残高管理][科目違い伝票登録否認区分]項目追加（No.16_043 科目チェック機能強化(#623)） by 酒匂
'*              : Rev 17.3.23  No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554) by 力久
'*        　　　: Rev 17.9.5   No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'*        　　　: Rev 18.11.21 No.18_041 食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*        　　　: Rev 19.3.27 No.18_015 軽減税率対応(s-57) by 藤本
'*              : Rev 22.5.26 V2A9-300 ファームバンキング対応（s-1133） by 川上
'*              : Rev 23.4.17 V2A9-488 トーホー様買掛システム（1次フェーズ）（s-1190） by 徳永
'*              : Rev 23.6.12 V2A9-464 適格請求書事業者管理機能の追加（s-1213） by 吉田
'*              : Rev 23.10.27 V2A9-963 企業仕入先マスタにて項目が増え適格事業者番号が出力できない by 吉田
'*              : Rev 24.2.26 V2A9-949 請求書システムへのマスタ同期（s-1286） by 鶴丸
'*              : Rev 24.3.15 V2A9-935 適格請求書発行事業者情報 登録仕様の変更（s-1285） by 伊藤
'*              : Rev 24.5.31 V2A9-869 請求書システムのFC対応（s-1268） by 山下
'*              : Rev 24.6.13 V2A9-1000 調整伝票における科目CD、部門CD指定の件（s-1308） by 山下
'*              : Rev 24.12.13 V2A9-1010 仕入先営業所毎の消費税計算対応（s-1303） by メーダーヴィ
'*              : Rev 25.2.19 V2A9-1126 請求書システムのFC対応(営業所出力パターン追加)（s-1376） by 戸田
'*              : Rev 25.4.9 V2A9-937 事業者登録番号出力先 設定仕様の変更（s-1281） by 伊藤
'*              : Rev 25.6.18 V2A9-1118 請求書システムへのマスタ同期対応(支払情報)（s-1368） by 伊藤
'************************************************************************

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【CSSファイル・JSファイル・共通スタイル】
Dim apstrSystemCss                          '機能別スタイルCSS'
Dim apstrProgramCss                         'プログラム固有CSS'
Dim apstrProgramJs                          'プログラム固有JS'
Const P_CON_MOBILE_HEADER_WIDTH = "800px"   'PC以外でのヘッダ部の幅(100%にすると不具合が出るため)'
    apstrSystemCss = TM_CSS '画面に合わせて'
    apstrProgramCss = "../tmf400/default.css?20190327a"
    apstrProgramJs  = "../tmf400/default.js?20150713a"


'【タイトル】
Const P_CON_TITLE_BROWSER = "企業仕入先マスタ"  'ブラウザのタイトルバーに表示されるタイトル

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13041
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
Dim apintLogonTenpoCd
apintLogonTenpoCd   = cfTryCInt(Trim(Session("wk_BrcCd")), 0)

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

' 【セレクトボックス(仕入先)】
Const P_CON_SHIIRESAKI_EXISTCHECK_KIGYO_ONLY = 1  '絞り込み条件企業限定フラグ = 1:企業のみで絞り込む


'【区分値】
'検索条件部：設定有無項目
Const P_CON_SETTING_EXISTS         = 0    '設定済
Const P_CON_SETTING_NONE           = 1    '未設定
Const P_CON_SETTING_ALLSETTING     = 2    '全て

'検索条件部：表示純項目
Const P_CON_HYOJIJUN_SHIIRESAKI         = 0    '仕入先CD順
Const P_CON_HYOJIJUN_JISHA_SHIIRESAKI   = 1    '自社仕入先CD順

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

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【企業仕入先設定レイヤ】
    'タブ切り替え
Const P_CON_TAB_SHIIRESAKI = 1   '仕入先情報タブ
Const P_CON_TAB_TORIHIKI   = 2   '取引情報タブ
Const P_CON_TAB_CENTER_FEE = 3   'センターフィータブ

'企業仕入先情報 Column定数
'〇仕入先情報タブ
Const P_CON_COL_SHIIRESAKI_CODE             = 0             '仕入先CD
Const P_CON_COL_SHIIRESAKI_NAME             = 1             '仕入先名称
Const P_CON_COL_SHIIRESAKI_KANA_NAME        = 2             '仕入先ｶﾅ名称
Const P_CON_COL_SHIIRESAKI_RYAKU_NAME       = 3             '仕入先略称
Const P_CON_COL_DAIHYOSHA_NAME              = 4             '代表者名
Const P_CON_COL_YUBINBANGO                  = 5             '所在地郵便番号
Const P_CON_COL_SHOZAICHI_1                 = 6             '所在地1
Const P_CON_COL_SHOZAICHI_2                 = 7             '所在地2
Const P_CON_COL_TEL_NUMBER                  = 8             '電話番号
Const P_CON_COL_FAX_NUMBER                  = 9             'FAX番号
Const P_CON_COL_ASP_TANTO_NAME              = 10            'ASP担当窓口
Const P_CON_COL_ASP_TANTO_TEL               = 11            'ASP担当窓口連絡先
Const P_CON_COL_ASP_TANTO_MAIL              = 12            'ASP担当窓口メールアドレス
Const P_CON_COL_ASP_TANTO_NAME_SUB          = 13            'ASP担当副窓口
Const P_CON_COL_ASP_TANTO_TEL_SUB           = 14            'ASP担当副窓口連絡先
Const P_CON_COL_ASP_TANTO_MAIL_SUB          = 15            'ASP担当副窓口メールアドレス
Const P_CON_COL_JISHA_SHIIRESAKI_CODE       = 16            '自社仕入先コード
Const P_CON_COL_INVOICE_REGISTRATION_NUMBER_OUTPUT_KUBUN    = 85     '適格請求書発行事業者登録番号出力区分
Const P_CON_COL_ZIGYOSYA_KUBUN              = 99            '事業者区分
Const P_CON_COL_TAX_SANTEI_KUBUN            = 100           '税額算定区分
Const P_CON_COL_DATE_ZIGYOSYA_TOUROKU_NUM   = 101           '事業者登録番号出力適用日
Const P_CON_COL_SHINZIGYOSYA_KUBUN_START_DATE  = 108        '新事業者区分開始日
Const P_CON_COL_SHINZIGYOSYA_KUBUN             = 109        '新事業者区分
Const P_CON_COL_SHINZIGYOSYA_TAX_SANTEI_KUBUN  = 110        '新税額算定区分

'〇取引情報タブ
Const P_CON_COL_TORIHIKI_GINKO_CODE         = 17            '取引銀行コード
Const P_CON_COL_TORIHIKI_GINKO_NAME         = 18            '取引銀行名称
Const P_CON_COL_TORIHIKI_GINKO_SHITEN_CODE  = 19            '取引銀行支店コード
Const P_CON_COL_TORIHIKI_GINKO_SHITEN_NAME  = 20            '取引銀行支店名称
Const P_CON_COL_YOKIN_SHUBETU               = 21            '預金種別
Const P_CON_COL_KOZA_NUMBER                 = 22            '口座番号
Const P_CON_COL_KOZA_NAME                   = 23            '口座名
Const P_CON_COL_SHIMEBI                     = 24            '締日
Const P_CON_COL_ZANDAKAKANRI_KUBUN          = 65            '残高管理区分
Const P_CON_COL_SHIHARAI_SITE               = 25            '支払サイト
Const P_CON_COL_SHIHARAI_KUBUN              = 26            '支払区分
Const P_CON_COL_SHIHARAIBI                  = 27            '支払日
Const P_CON_COL_SHIHARAI_HOUHOU             = 28            '支払方法
Const P_CON_COL_GOKEI_HASU_KETA             = 29            '合計端数桁数
Const P_CON_COL_GOKEI_HASUSHORI_KUBUN       = 30            '合計端数処理区分
Const P_CON_COL_SHOHIZEI_KUBUN              = 31            '消費税区分
Const P_CON_COL_DAIHYO_TAXRATE_KUBUN        = 79            '代表消費税率区分
Const P_CON_COL_SHOHIZEI_KEISAN_KUBUN       = 32            '消費税計算区分
Const P_CON_COL_SHOHIZEI_HASU_KETA          = 33            '消費税端数桁数
Const P_CON_COL_SHOHIZEI_HASUSHORI_KUBUN    = 34            '消費税端数処理区分
Const P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO      = 80    '消費税計算方法切替月度
Const P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO_FROM = 81    '消費税計算方法切替月度_年月範囲開始
Const P_CON_COL_TAX_CALC_METHOD_CHANGE_GATSUDO_TO   = 82    '消費税計算方法切替月度_年月範囲終了
Const P_CON_COL_KAIKAKEJIME_MAX_NENGETSU            = 83    '買掛締最大年月
Const P_CON_COL_TAX_CALC_METHOD_KUBUN               = 84    '消費税計算方法区分
Const P_CON_COL_HACCHU_KUBUN                = 35            '発注区分
Const P_CON_COL_HACCHU_FAX_NUMBER_1         = 36            '発注FAX番号1
Const P_CON_COL_HACCHU_FAX_NUMBER_2         = 37            '発注FAX番号2
Const P_CON_COL_SHIHARAI_TUUCHISHO_KUBUN    = 38            '支払通知書明細区分
Const P_CON_COL_JISHA_DENPYO_NUMBER_KAISHI  = 39            '自社開始伝票番号
Const P_CON_COL_JISHA_DENPYO_NUMBER_SYURYO  = 40            '自社終了伝票番号
Const P_CON_COL_JISHA_DENPYO_NUMBER_SAISYU  = 41            '自社最終伝票番号
Const P_CON_COL_DENPYO_SEIGYO_KUBUN         = 42            '伝票制御区分
Const P_CON_COL_KENPIN_CONTROL_KBN          = 67            '検品制御区分
Const P_CON_COL_NEW_DENPYO_INSERT_KUBUN     = 61            '新規伝票登録制御区分
Const P_CON_COL_KAMOKU_HININ_KUBUN          = 66            '科目違い伝票登録否認区分
Const P_CON_COL_SOUBAHIN_USE_KUBUN          = 43            '相場品使用区分
Const P_CON_COL_GYOSHA_ININ_FLG             = 44            '業者委任ﾌﾗｸﾞ
Const P_CON_COL_KAIKAKESHIME_SHONIN_KUBUN   = 45            '買掛締承認区分
Const P_CON_COL_SHOKUZAI_JIDO_SHONIN_KUBUN  = 46            '食材自動承認区分
Const P_CON_COL_MASTER_TANKA_HANEI_KUBUN    = 47            'ﾏｽﾀ単価自動反映区分
Const P_CON_COL_TENPO_SHIIRETANKA_KUBUN     = 48            '店舗仕入単価設定区分
Const P_CON_COL_OB_MAINT_KUBUN              = 49            'OBﾒﾝﾃ区分
Const P_CON_COL_CHOSEIDENPYO_OUTPUT_TENPO   = 50            '調整伝票出力店舗
Const P_CON_COL_HACCHU_MISHIYO_KUBUN        = 51            '発注未使用区分
Const P_CON_COL_TENPOTANKA_KYOSEI_KUBUN     = 52            '店舗単価強制自動反映区分
Const P_CON_COL_DENPYO_TANKA_CONTROL_KUBUN  = 53            '伝票単価制御区分
Const P_CON_COL_SHOKUZAI_JIDO_KIRIKAE_KUBUN = 54            '食材自動切替区分
Const P_CON_COL_SHOKUCHI_TORIATUKAI_KUBUN   = 55            '諸口企業食材CD取扱区分
Const P_CON_COL_SHOKUCHI_SHOKUZAI_CODE      = 56            '諸口企業食材CD
Const P_CON_COL_SHOKUCHI_SHOKUZAI_NAME      = 57            '諸口企業食材名称
Const P_CON_COL_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN   = 68  '仕入先使用食材設定可否区分
Const P_CON_COL_SHOKUZAI_SHONIN_ROUTE_USE_KIGYO         = 69  '食材承認ルート使用有無(M_企業修正)
Const P_CON_COL_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN     = 70  '食材承認ルート使用有無区分(M_企業仕入先)
Const P_CON_COL_INVOICE_REGISTRATION_NUMBER             = 78  '適格請求書発行事業者登録番号
Const P_CON_COL_KIGYO_INVOICE_SHIIRESAKI_TOUROKU_NUMBER = 86  '企業発行適格請求書_仕入先登録番号
Const P_CON_COL_KIGYO_INVOICE_MESSAGE                   = 87  '企業発行適格請求書_確認メッセージ
Const P_CON_COL_ZENGIN_FORMAT_TESURYO_KUBUN             = 97  '全銀フォーマット手数料区分
Const P_CON_TENPOGOTO_TANKA_USE_KUBUN                   = 98  '店舗毎単価使用区分
Const P_CON_COL_KIGYO_INVOICE_ZIGYOSYA_KUBUN            = 102 '企業発行適格請求書_事業者区分
Const P_CON_COL_KIGYO_INVOICE_TAX_SANTEI_KUBUN          = 103 '企業発行適格請求書_税額算定区分
Const P_CON_COL_KIGYO_INVOICE_DATE_ZIGYOSYA_TOUROKU_NUM = 104 '企業発行適格請求書_事業者登録番号出力適用日
Const P_CON_COL_SHIIRESAKI_HACCHU_KUBUN                 = 105 '仕入先発注区分
Const P_CON_COL_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN  = 106 '特定項目設定権限区分
Const P_CON_COL_SEIKYU_SYSTEM_SYUTSURYOKU_KUBUN         = 107 '請求システム出力区分
Const P_CON_COL_KIGYO_INVOICE_DATE_SHIN_ZIGYOSYA_KUBUN  = 111 '企業発行適格請求書_新事業者区分開始日
Const P_CON_COL_KIGYO_INVOICE_SHIN_ZIGYOSYA_KUBUN       = 112 '企業発行適格請求書_新事業者区分
Const P_CON_COL_KIGYO_INVOICE_SHIN_TAX_SANTEI_KUBUN     = 113 '企業発行適格請求書_新税額算定区分
Const P_CON_COL_CHOSEIDENPYO_OUTPUT_BUMON               = 114 '調整伝票出力部門
Const P_CON_COL_CHOSEIDENPYO_OUTPUT_KAMOKU              = 115 '調整伝票出力科目
Const P_CON_COL_CHOSEIDENPYO_OUTPUT_KAMOKU_HYOJIJYUN    = 116 '調整伝票出力店舗表示順

'〇割戻設定タブ
Const P_CON_COL_REBATE_SETTINGS_USE_KUBUN    = 58           '割戻設定使用区分
Const P_CON_COL_REBATE_KINGAKU_TAXRATE_KUBUN = 88           '割戻金額税率区分
Const P_CON_COL_OLD_TAXRATE_DENPYO_EXIST_FLG = 89           '旧税率伝票存在フラグ(最終買掛締日～軽減税率開始日を含む月度の終了日の間に伝票が存在するかどうかを示すフラグ)
Const P_CON_COL_CENTER_FEE_SHOKUZAI_CODE         = 59       'ｾﾝﾀｰﾌｨｰ対象企業食材CD(標準税率)
Const P_CON_COL_CENTER_FEE_SHOKUZAI_NAME         = 60       'ｾﾝﾀｰﾌｨｰ対象企業食材名称(標準税率)
Const P_CON_COL_CENTER_FEE_SHOKUZAI_CODE_KEIGEN  = 90       'ｾﾝﾀｰﾌｨｰ対象企業食材CD(軽減税率)
Const P_CON_COL_CENTER_FEE_SHOKUZAI_NAME_KEIGEN  = 91       'ｾﾝﾀｰﾌｨｰ対象企業食材名称(軽減税率)
Const P_CON_COL_CENTER_FEE_SHOKUZAI_CODE_HIKAZEI = 92       'ｾﾝﾀｰﾌｨｰ対象企業食材CD(非課税)
Const P_CON_COL_CENTER_FEE_SHOKUZAI_NAME_HIKAZEI = 93       'ｾﾝﾀｰﾌｨｰ対象企業食材名称(非課税)
Const P_CON_COL_SHOKUZAI_EXISTS_FLG_NORMAL   = 94           '標準税率対象食材 存在フラグ
Const P_CON_COL_SHOKUZAI_EXISTS_FLG_KEIGEN   = 95           '軽減税率対象食材 存在フラグ
Const P_CON_COL_SHOKUZAI_EXISTS_FLG_HIKAZEI  = 96           '非課税対象食材   存在フラグ
Const P_CON_COL_REBATE_DENPYO_TENPO_INDEX    = 62           '割戻伝票出力店舗INDEX
Const P_CON_COL_REBATE_DENPYO_BUMON_CODE     = 63           '割戻伝票出力部門CD
Const P_CON_SHIIREDATA_UL_AUTO_SYUKKA_KUBUN  = 64           '仕入ﾃﾞｰﾀUL自動出荷区分
Const P_CON_COL_REBATE_DENPYO_CREATE_KUBUN   = 71           '割戻伝票作成区分
Const P_CON_COL_REBATE_DENPYO_OUTPUT_KUBUN   = 72           '割戻伝票出力区分
Const P_CON_COL_REBATE_CALCULATE_TIMING      = 73           '割戻計算タイミング
Const P_CON_COL_REBATE_TANKA_KETA_SU         = 74           '割戻単価桁数
Const P_CON_COL_REBATE_TANKA_HASU_SHORI      = 75           '割戻単価端数処理
Const P_CON_COL_REBATE_KINGAKU_CALC_TANNI    = 76           '割戻金額計算単位
Const P_CON_COL_REBATE_KINGAKU_HASU_SHORI    = 77           '割戻金額端数処理


'事業者区分
Const P_CON_ZIGYOSYA_KUBUN_NON = 0     '未設定
Const P_CON_ZIGYOSYA_KUBUN_KAZEI = 1   '課税事業者
Const P_CON_ZIGYOSYA_KUBUN_MENZEI = 2  '免税事業者

'税額算定区分
Const P_CON_TAX_SANTEI_KUBUN_GENERAL = 0  '一般課税
Const P_CON_TAX_SANTEI_KUBUN_SIMPLE = 1   '簡易課税
    
'食材承認ルート情報 Column定数
Const P_CON_ROUTE_COL_KIGYO_CODE = 0   '企業CD
Const P_CON_ROUTE_COL_ROUTE_CODE = 1   '食材承認ルートCD
Const P_CON_ROUTE_COL_ROUTE_NAME = 2   '食材承認ルート名称
Const P_CON_ROUTE_COL_IS_DEFALT  = 3   '初期値区分

'銀行リスト配列 Column
Const P_CON_COL_GINKOARR_CODE = 0
Const P_CON_COL_GINKOARR_NAME = 1

'銀行支店リスト配列 Column
Const P_CON_COL_GINKOSHITENARR_CODE = 0
Const P_CON_COL_GINKOSHITENARR_NAME = 1

'調整伝票出力店舗リスト配列 Column
Const P_CON_COL_TENPOARR_CODE = 0
Const P_CON_COL_TENPOARR_NAME = 1

'預金種別
Const P_CON_YOKIN_FUTU = 0          '普通
Const P_CON_YOKIN_TOZA = 1          '当座
Const P_CON_YOKIN_NOSELECT = 9      '選択無し
    
'残高管理
Const P_CON_ZANDAKAKANRI_ON  = 1    'する
Const P_CON_ZANDAKAKANRI_OFF = 0    'しない

'支払ｻｲﾄ
Const P_CON_SHIHARAI_SITE_TOUGETSU = 0        '当月
Const P_CON_SHIHARAI_SITE_ONE_MONTH  = 1      '翌月
Const P_CON_SHIHARAI_SITE_TWO_MONTHS = 2      '翌々月
Const P_CON_SHIHARAI_SITE_THREE_MONTHS = 3    '3ヶ月後

'支払区分
Const P_CON_SHIHARAI_KUBUN_BEFORE = 1       '土日祝祭日前
Const P_CON_SHIHARAI_KUBUN_AFTER  = 2       '土日祝祭日明け
Const P_CON_SHIHARAI_KUBUN_UNRELATED = 0    '土日祝祭日考慮しない

'支払方法
Const P_CON_SHIHARAI_HOUHOU_FURIKOMI = 0    '振込
Const P_CON_SHIHARAI_HOUHOU_GENKIN   = 1    '現金
Const P_CON_SHIHARAI_HOUHOU_KOGITTE  = 2    '小切手
Const P_CON_SHIHARAI_HOUHOU_TEGATA   = 3    '手形
Const P_CON_SHIHARAI_HOUHOU_SOUSAI   = 4    '相殺

'合計端数桁数
Const P_CON_HASU_KETA_1   = 1       '1円
Const P_CON_HASU_KETA_10  = 2       '10円
Const P_CON_HASU_KETA_100 = 3       '100円

'合計端数処理区分
Const P_CON_HASU_SHORIKUBUN_KIRISUTE     = 0       '切り捨て
Const P_CON_HASU_SHORIKUBUN_SHISHAGONYU  = 1       '四捨五入
Const P_CON_HASU_SHORIKUBUN_KIRIAGE      = 2       '切り上げ

'特定項目設定権限区分
Const P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_KIGYO = 1       '企業
Const P_CON_SEIKYU_SYUTSURYOKU_KEISAN_KENGEN_KUBUN_SHIIRESAKI = 2  '仕入先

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

'発注区分
Const P_CON_HACCHU_KUBUN_EOS     = 0   'EOS  (WEB(DAT))
Const P_CON_HACCHU_KUBUN_FTP     = 1   'FTP
Const P_CON_HACCHU_KUBUN_HTML    = 2   'HTML (WEB)
Const P_CON_HACCHU_KUBUN_FAX     = 3   'FAX
Const P_CON_HACCHU_KUBUN_MISANKA = 4   '未参加

'支払通知書明細区分
Const P_CON_SHIHARAI_TUUCHISHO_KUBUN_NASHI  = 1
Const P_CON_SHIHARAI_TUUCHISHO_KUBUN_TENPO  = 2
Const P_CON_SHIHARAI_TUUCHISHO_KUBUN_DENPYO = 0

'伝票制御区分
Const P_CON_DENPYO_CONTROL_KUBUN_NASHI = 0             '無し
Const P_CON_DENPYO_CONTROL_KUBUN_HACCHUJOJI = 1        '発注常時
Const P_CON_DENPYO_CONTROL_KUBUN_SOHO_HACCHUJOJI = 2   '双方(発注常時)
Const P_CON_DENPYO_CONTROL_KUBUN_SOHO = 3              '双方

'伝票制御区分の下に出るラベルの文字列
Const P_CON_MSG_DENPYO_UPD_NG_ALL_TIME                     = "常に伝票訂正(数量、金額)できません"
Const P_CON_MSG_DENPYO_UPD_NG_AFTER_KAIKAKE_EXECUTE        = "買掛締実行以後、伝票訂正できません"
Const P_CON_MSG_DENPYO_UPD_NG_AFTER_SYUKKA_KANRYO          = "出荷完了以後、伝票訂正できません<br>出荷確定時も違算が発生する内容での伝票確定できません"
Const P_CON_MSG_DENPYO_UPD_NG_AFTER_KENPIN_KANRYO          = "検品完了以後、伝票訂正できません<br>検品時も違算が発生する内容での伝票確定できません"
Const P_CON_MSG_DENPYO_UPD_NG_AFTER_SYUKKA_KENPIN_KANRYO   = "出荷と検品が双方完了以後、伝票訂正できません"

'検品制御区分
Const P_CON_KENPIN_CONTROL_KBN_NOT_EXIST         = 0      'なし
Const P_CON_KENPIN_CONTROL_KBN_IMPOSSIBLE_KENPIN = 1      '未出荷時は検品不可

'新規伝票登録制御区分
Const P_CON_NEW_DENPYO_INSERT_KBN_ALL   = 0
Const P_CON_NEW_DENPYO_INSERT_KBN_HONBU = 1
Const P_CON_NEW_DENPYO_INSERT_KBN_NONE  = 2

'科目違い伝票登録否認区分
Const P_CON_KAMOKU_HININ_KBN_OK = 0      '認める
Const P_CON_KAMOKU_HININ_KBN_NG = 1      '認めない

'相場品使用区分
Const P_CON_SOUBAHIN_USE_KUBUN_ON  = 1   '使用可
Const P_CON_SOUBAHIN_USE_KUBUN_OFF = 0   '使用不可

'業者委任
Const P_CON_GYOSHA_ININ_ON  = 1    '可
Const P_CON_GYOSHA_ININ_OFF = 0    '不可

'買掛締承認区分
Const P_CON_KAIKAKESHIME_SHONIN_KUBUN_NASHI           = 0     '無し
Const P_CON_KAIKAKESHIME_SHONIN_KUBUN_ARI_SHONINARI   = 1     '有り(承認有り)
Const P_CON_KAIKAKESHIME_SHONIN_KUBUN_ARI_SHONINNASHI = 2     '    (承認無し)

'食材自動承認区分
Const P_CON_SHOKUZAI_JIDO_KUBUN_NASHI        = 0
Const P_CON_SHOKUZAI_JIDO_KUBUN_ARI_NEWONLY  = 1
Const P_CON_SHOKUZAI_JIDO_KUBUN_ARI_UPDONLY  = 2
Const P_CON_SHOKUZAI_JIDO_KUBUN_ARI_ALL      = 3

'マスタ単価自動反映区分
Const P_CON_MASTER_TANKA_JIDO_HANEI_KUBUN_MIKENPIN  = 1
Const P_CON_MASTER_TANKA_JIDO_HANEI_KUBUN_NASHI     = 0

'店舗仕入単価設定区分
Const P_CON_TENPOSHIIRE_TANKA_KUBUN_NASHI = 0
Const P_CON_TENPOSHIIRE_TANKA_KUBUN_KIGYOSETTEI_ETURAN_NG = 1
Const P_CON_TENPOSHIIRE_TANKA_KUBUN_KIGYOSETTEI_ETURAN_OK   = 2

'OBメンテ区分
Const P_CON_OB_MAINT_KUBUN_NG                    = 0
Const P_CON_OB_MAINT_KUBUN_OK                    = 1
Const P_CON_OB_MAINT_KUBUN_OK_TOKUTEIKUBUN_ONLY  = 2

'承認２重化使用フラグ
Const P_CON_SHONIN_NIJUKA_USE_FLG_ON  = 1
Const P_CON_SHONIN_NIJUKA_USE_FLG_OFF = 0

'発注未使用区分
Const P_CON_HACCHU_MISHIYO_KUBUN_SHIYO   = 0
Const P_CON_HACCHU_MISHIYO_KUBUN_MISHIYO = 1

'店舗単価強制自動反映区分
Const P_CON_TENPOTANKA_KYOSEI_KUBUN_OFF = 0
Const P_CON_TENPOTANKA_KYOSEI_KUBUN_ON  = 1

'伝票単価制御区分
Const P_CON_DENPYO_TANKA_CONTROL_KUBUN_MISHONIN_TANKA_OK = 1
Const P_CON_DENPYO_TANKA_CONTROL_KUBUN_MISHONIN_TANKA_NG = 0

'食材自動切替区分
Const P_CON_SHOKUZAI_JIDO_KIRIKAE_ON  = 1
Const P_CON_SHOKUZAI_JIDO_KIRIKAE_OFF = 0

'諸口企業食材CD取扱区分(セレクトボックス値)
Const P_CON_SHOKUCHI_TORIATUKAI_KUBUN_ON   = 1
Const P_CON_SHOKUCHI_TORIATUKAI_KUBUN_OFF  = 2

'諸口企業食材CD取扱区分(DB値)
Const P_CON_DBVAL_SHOKUCHI_TORIATUKAI_KUBUN_ON_SHOKUZAI_NASHI = 0
Const P_CON_DBVAL_SHOKUCHI_TORIATUKAI_KUBUN_ON_SHOKUZAI_ARI   = 1
Const P_CON_DBVAL_SHOKUCHI_TORIATUKAI_KUBUN_OFF               = 2

'仕入先使用食材設定可否区分
Const P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_NG = 0
Const P_CON_SHIIRESAKI_USE_SHOKUZAI_SETTING_KUBUN_OK = 1

'食材承認ルート使用有無区分
Const P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_OFF = 0
Const P_CON_SHOKUZAI_SHONIN_ROUTE_SETTING_KUBUN_ON  = 1

'企業発行適格請求書_事業者区分
Const P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_NON = 0     '未設定
Const P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_KAZEI = 1   '課税事業者
Const P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_ZIGYOSYA_KUBUN_MENZEI = 2  '免税事業者

'企業発行適格請求書_税額算定区分
Const P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_GENERAL = 0    '一般課税
Const P_CON_DATA_VALUE_KIGYO_TEKIKAKU_SEIKYUSYO_TAX_SANTEI_KUBUN_SIMPLE = 1     '簡易課税

'割戻設定使用区分
Const P_CON_REBATE_SETTINGS_USE_KUBUN_OFF = 0
Const P_CON_REBATE_SETTINGS_USE_KUBUN_ON  = 1
   
'割戻金額税率区分
Const P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_STANDARD          = 1   '標準税率
Const P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_ANNBUN            = 2   '税率毎の請求額で按分
Const P_CON_REBATE_KINGAKU_TAXRATE_KUBUN_TORIHIKI_TAXRATE  = 3   '取引税率に準拠

'割戻伝票作成区分
Const P_CON_REBATE_DENPYO_CREATE_KUBUN_OFF = 0
Const P_CON_REBATE_DENPYO_CREATE_KUBUN_ON  = 1

'割戻伝票出力区分
Const P_CON_REBATE_DENPYO_OUTPUT_KUBUN_SHITEI_TENPO = 0
Const P_CON_REBATE_DENPYO_OUTPUT_KUBUN_TENPO_BUMON  = 1

'割戻計算タイミング
Const P_CON_REBATE_CALCULATE_TIMING_SHIME_ONLY         = 0
Const P_CON_REBATE_CALCULATE_TIMING_SHIME_AND_KAKUNIN  = 1

'割戻単価桁数
Const P_CON_REBATE_TANKA_KETA_SHOSU_1  = 1    '小数第1位
Const P_CON_REBATE_TANKA_KETA_SHOSU_2  = 2    '小数第2位

'ｾﾝﾀｰﾌｨｰ対象区分
Const P_CON_CENTER_FEE_KUBUN_TAISHO     = 1
Const P_CON_CENTER_FEE_KUBUN_TAISHOGAI  = 0

'仕入ﾃﾞｰﾀUL自動出荷区分（0:しない、1:する）
Const P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SURU   = 1
Const P_CON_SHIIREDATA_UL_AUTO_SYUKKA_SHINAI = 0

'諸口の食材検索か、ｾﾝﾀｰﾌｨｰの食材検索かを判断
Const P_CON_SHOKUZAI_KENSAKU_SHOKUCHI   = 0
Const P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_NORMAL  = 1
Const P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_KEIGEN  = 2
Const P_CON_SHOKUZAI_KENSAKU_CENTER_FEE_HIKAZEI = 3

'全銀フォーマット手数料区分
Const P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_TOHO = 1    '当方負担
Const P_CON_ZENGIN_FORMAT_TESURYO_KUBUN_SENPOU = 2  '先方負担

'店舗毎単価使用区分
Const P_CON_TENPOGOTO_TANKA_USE_KUBUN_NG = 0    '使用しない
Const P_CON_TENPOGOTO_TANKA_USE_KUBUN_OK = 1  '使用する

'【結果コード】
Const P_CON_RESULT_CODE_MISHIME_HACCHU_DATA_EXIST = 101     '見締め発注データが存在する
Const P_CON_RESULT_CODE_LINKAGE_DATA_NONE_ROUTE_CODE = 105  '対象ﾙｰﾄCD関連付け無しエラー

'【画像パス】
'検索条件開閉ボタン
Dim P_CON_IMG_BTN_CLOSE_SEARCH_LAYER
Dim P_CON_IMG_BTN_OPEN_SEARCH_LAYER
    P_CON_IMG_BTN_CLOSE_SEARCH_LAYER = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
    P_CON_IMG_BTN_OPEN_SEARCH_LAYER  = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA

'遷移先プログラムID
Const P_CON_SHONIN_ROUTE_SETTINGS_PROGRAM_ID = "tmfl70"

'企業発行適格請求書_事業者登録番号出力適用日カレンダー垂直位置
Const P_CON_TOP_KIGYO_TEKIKAKU_SEIKYUSYO_DATE_ZIGYOSYA_TOUROKU_NUM_CALENDER = 160

%>
