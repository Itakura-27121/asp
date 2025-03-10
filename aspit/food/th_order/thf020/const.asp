<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 13.12.23 新規作成 by 田坂
'*              : Rev 14. 9. 9 商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 14.11.19 即受け追加発注対応 by 森川
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'*              : Rev 15.05.21 No.15_014 全部門発注タブレット対応（Edge対応） by 安田
'*              : Rev 15.9.3   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.6.14  No.16_007 ホンダ開発 by 力久
'*              : Rev 16.9.9   No.16_028 スマホ一発発注　他（Tab部門、発注ﾚｽﾎﾟﾝｽ)by 力久
'*              : Rev 16.11.2  共通関数の引数変更対応 by 吉村
'*              : Rev 17.4.24  No.17_010 【タイムアウト・内部エラー改善①、③】エラー改善を実施 by 吉村
'*              : Rev 18.5.9  【保守対応】発注分類リスト取得失敗時の不具合修正（help-2335） by 末永
'*              : Rev 19.5.24  No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 吉村み
'*              : Rev 21.9.3   No.261 発注支援機能の強化（s-1122） by 鈴木
'*              : Rev 22.2.1   No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21&23 by 吉村
'*              : Rev 22.4.7   No.321 発注支援機能の強化（s-1149） by 川上
'*              : Rev 23.3.3   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************

'【画面別固有情報のSpecificInfoオブジェクト】
Dim apSpec
    Set apSpec = New SpecificInfo
    apSpec.strId             = "thf020"                             '固有ID
    apSpec.lngSystemPortalId = SYS_PORTAL_ID_ORDER                  'ポータルシステムID
    apSpec.strTitleBrowser   = "発注入力"                           'ブラウザのタイトルバーに表示されるタイトル
    apSpec.strSystemCss      = TH_CSS '画面に合わせて'              '機能別スタイルCSS'
    apSpec.strProgramCss     = "../thf020/program.css?Rev=22.2.1"   'プログラム固有CSS'
    apSpec.strProgramJs      = ""                                   'プログラム固有JS'


'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【タイトル】
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 8002
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))                '※非ajaxではセッションチェック後に再設定

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【店舗FC区分】
Dim apintTenpoFcKubun

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)                '※非ajaxではセッションチェック後に再設定

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))                '※非ajaxではセッションチェック後に再設定
    
Dim apstrTanaoroshiDate                         '棚卸日
Dim apstrUriageShukkoDate                       '最終売上出庫日
Dim apintHatchuTanaoroshiDifDayCnt_Master       '発注棚卸差異日数（マスタ設定値）
Dim apintHatchuTanaoroshiDifDayCnt_Fact         '発注棚卸差異日数（実際の差異日数）
Dim apintHatchuSupportCompositeKubun            '発注支援複合設定区分（0:利用しない、1:利用する）
Dim apintHatchuSupportCalculateKubun            '発注支援計算区分（0:棚卸数参照、1:在庫数参照）
Dim apintHatchuSupportFloorFlag                 '発注支援方式_発注点発注方式_小数以下切上フラグ（0:小数以下２位を切上げ、1:小数以下１位を切上げ）
Dim apintHatchuSupportYouhiKubun                '発注支援方式_発注点発注方式_発注要否判定区分（1：小数発注しない食材は理論在庫数の小数第１位以下を切捨て、2：理論在庫数の小数第２位以下を切捨て）
Dim apintHacchuSupportUriageShukkoMishoriKamiKubun  '発注支援売上出庫未処理加味有無（0:加味しない、1:加味する）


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
Const P_CON_SHORI_MODE_SEARCH	                =  1 '検索
Const P_CON_SHORI_MODE_SEARCH_ENTERD            =  2 '発注入力済検索
Const P_CON_SHORI_MODE_PAGE_MOVE                =  3 'ページ遷移(検索)
Const P_CON_SHORI_MODE_PAGE_MOVE_SEARCH_ENTERD  =  4 'ページ遷移(発注入力済検索)
Const P_CON_SHORI_MODE_UPDATE                   =  5 '更新
Const P_CON_SHORI_MODE_SHOKUZAI_HYOJI           =  6 '食材レイヤ表示
Const P_CON_SHORI_MODE_TEKIYO_UPDATE            =  7 '摘要更新
Const P_CON_SHORI_MODE_ORDERBOOK_HYOJI          =  8 'オーダーブック追加レイヤ表示
Const P_CON_SHORI_MODE_ORDERBOOK_INSERT         =  9 'オーダーブック追加
Const P_CON_SHORI_MODE_ORDERBOOK_DELETE         = 10 'オーダーブック削除
Const P_CON_SHORI_MODE_TRANSITION_THF010        = 11 '発注条件設定へ遷移(アクションログ出力用)
Const P_CON_SHORI_MODE_TRANSITION_THF100        = 12 '発注状況一覧へ遷移(アクションログ出力用)
Const P_CON_SHORI_MODE_ORDERBOOK_SETTING        = 13 'オーダーブック設定(アクションログ出力用)
Const P_CON_SHORI_MODE_COMMENT_DISPLAY          = 14 'コメントレイヤ表示
Const P_CON_SHORI_MODE_COMMENT_INSERT           = 15 'コメント登録

'【AJAX処理結果(meisai_ajax.aspの結果)】
Const P_CON_AJAX_RESULT_SUCCESS                             =  1    '処理成功
Const P_CON_AJAX_RESULT_SEARCH_HATCHUSOTEIBI_PAST           =  2	'発注想定日が過ぎた
Const P_CON_AJAX_RESULT_SEARCH_MNT_HATCHUHYOJIKOMOKU_NODATA =  3	'発注表示項目データ無し
Const P_CON_AJAX_RESULT_SEARCH_NODATA                       =  4    'データ無し
Const P_CON_AJAX_RESULT_SEARCH_MAX_COUNT_OVER               =  5    '最大表示件数オーバー
Const P_CON_AJAX_RESULT_UPDATE_NODATA                       =  6    '更新対象データ無し
Const P_CON_AJAX_RESULT_UPDATE_DATE_PAST                    =  7    '更新時日付跨ぎ
Const P_CON_AJAX_RESULT_ORDERBOOK_INSERT_FAILED             =  8    'オーダーブック追加失敗
Const P_CON_AJAX_RESULT_ORDERBOOK_DELETE_FAILED             =  9    'オーダーブック削除失敗
Const P_CON_AJAX_RESULT_SEARCH_PARAMETER_SHORTNESS          =  10   'パラメータ不足
Const P_CON_AJAX_RESULT_BUMON_HACCHUBUNRUI_NONE             =  11   '部門-発注分類 設定無し
Const P_CON_AJAX_RESULT_BUMON_IS_REQUIRED                   =  12   '部門の指定が必須
'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100


'ここからthf020独自に追加した項目
Const P_CON_DEFAULT_ERRCD_M_HATCHUCONTROL_NODATA            =  1  'M_発注ｺﾝﾄﾛｰﾙデータ無し
Const P_CON_DEFAULT_ERRCD_MNT_HATCHUNYURYOKUHYOJIJUN_NODATA =  2  'MNT_発注入力表示順データ無し
Const P_CON_DEFAULT_ERRCD_KAMOKUSHITEI_ZENBUMON_FUKA        =  3  '科目指定あり、全部門発注、科目変換マスタにデータ有り
Const P_CON_DEFAULT_ERRCD_HATCHUBUNRUI_SELECT_NODATA        =  4  '発注分類セレクトデータ無し
Const P_CON_DEFAULT_ERRCD_SHIIRESAKI_SELECT_NODATA          =  5  '仕入先セレクトデータ無し
Const P_CON_DEFAULT_ERRCD_DAIBUNRUI_SELECT_NODATA           =  6  '大分類セレクトデータ無し
Const P_CON_DEFAULT_ERRCD_USE_SOFT_MERIT                    =  7  'ログイン企業のM_発注ｺﾝﾄﾛｰﾙ.ｿﾌﾒﾘ使用区分が1の場合、発注入力は使用できない
Const P_CON_DEFAULT_ERRCD_PARAMETER_SHORTNESS               =  10   'パラメータ不足
Const P_CON_DEFAULT_ERRCD_SQLERROR                          = 99  'SQLエラー

'【最大表示件数デフォルト値】'M_発注表示件数にデータが無い場合の予備
Const P_CON_MAX_DISPLAY_COUNT = 10000

'【検索条件食材コードマルチの最大入力件数】
Const P_CON_MAX_JYOKEN_MULTI = 500

'【摘要区分】
Const P_CON_TEKIYOKUBUN_SHIYOFUKA = 0   '使用不可
Const P_CON_TEKIYOKUBUN_CD        = 1   'CDのみ
Const P_CON_TEKIYOKUBUN_MONGON    = 2   '文言のみ
Const P_CON_TEKIYOKUBUN_CD_MONGON = 3   'CD+文言

'【OB設定区分】
Const P_CON_OBSETTEI_HIDE    = 0    '非表示
Const P_CON_OBSETTEI_ADD     = 1    '追加
Const P_CON_OBSETTEI_DELETE  = 2    '削除
Const P_CON_OBSETTEI_SETTING = 3    '設定

'【合計端数処理区分】
Const P_CON_FRACTIONS_ROUND_DOWN    = 0     '切捨て
Const P_CON_FRACTIONS_ROUND_OFF     = 1     '四捨五入
Const P_CON_FRACTIONS_ROUND_UP      = 2     '切上げ

'【合計端数桁数】
Const P_CON_FRACTIONS_KETA_1    = 1     '1円
Const P_CON_FRACTIONS_KETA_10   = 2     '10円
Const P_CON_FRACTIONS_KETA_100  = 3     '100円

'【消費税区分】
Const P_CON_TAX_KUBUN_SOTOZEI = 0	'外税
Const P_CON_TAX_KUBUN_UCHIZEI = 1	'内税
Const P_CON_TAX_KUBUN_HIKAZEI = 2	'非課税

'【自動発注区分】
Const P_CON_AUTO_HATCHU_NONE        = 0 'しない
Const P_CON_AUTO_HATCHU_FORECAST    = 1 '予測
Const P_CON_AUTO_HATCHU_BUDGET      = 2 '予算

'【発注点数量パターン設定区分】
Const P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_NONE   = 0    '設定無し
Const P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_GYOTAI = 1    '業態設定を使用
Const P_CON_HATCHU_AMOUNT_PATTERN_KUBUN_TENPO  = 2    '店舗設定を使用

'【即受追加発注区分】
Const P_CON_TUIKA_HATCHU_KUBUN_NORMAL       = 0     '通常発注
Const P_CON_TUIKA_HATCHU_KUBUN_ADDITIONAL   = 1     '即受追加発注

'【テーブル名区分（即受追加発注時に使用）】
Const P_CON_TBL_KUBUN_HF        = 1         '[TMP_入出荷予定伝票_即受追加HF]
Const P_CON_TBL_KUBUN_MF        = 2         '[TMP_入出荷予定伝票_即受追加MF]
Const P_CON_TBL_KUBUN_SUB_HF    = 3         '[TMP_入出荷予定伝票_即受追加ｻﾌﾞHF]


'【全部門】
Const P_CON_ZENBUMON_DISPLAY_ID_CSV = "1,2,3,4,5,7,12,16,13,14,15"              '全部門モード時、表示可能項目ID
Const P_CON_ZENBUMON_TABLE_DISPLAY_ID_CSV = "1,2,3,4,5,7,8,12,16,13,14,15"      '全部門モード時(タブレット)、表示可能項目

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("divKomokuOBSettei", 1)			'OB設定
Call apDescriptionIdList.Add("divKomokuTekiyo", 1)				'摘要
Call apDescriptionIdList.Add("divKomokuSyokuzaiCD", 1)			'食材コード
Call apDescriptionIdList.Add("divKomokuSyokuzaiName", 1)		'食材名【規格】
Call apDescriptionIdList.Add("divKomokuNouhinDay", 1)			'納品日
Call apDescriptionIdList.Add("divKomokuHaisouPattern", 1)		'配送パターン
Call apDescriptionIdList.Add("divKomokuHacchuRyou", 1)			'発注量
Call apDescriptionIdList.Add("divKomokuHacchuSimeSumi", 1)		'発注締済量
Call apDescriptionIdList.Add("divKomokuGoukeiHacchu", 1)		'合計発注量
Call apDescriptionIdList.Add("divKomokuHacchuTani", 1)			'発注単位
Call apDescriptionIdList.Add("divKomokuNyuusuu", 1)				'入数
Call apDescriptionIdList.Add("divKomokuTanka", 1)				'単価
Call apDescriptionIdList.Add("divKomokuHacchuTanka", 1)			'発注単価
Call apDescriptionIdList.Add("divKomokuMoney", 1)				'金額
Call apDescriptionIdList.Add("divKomokuZensyuResult", 1)		'前週実績
Call apDescriptionIdList.Add("divKomokuZenkaiHacchuDay", 1)		'前回発注日
Call apDescriptionIdList.Add("divKomokuZenkaiJisseki", 1)		'前回実績
Call apDescriptionIdList.Add("divKomokuShiiresakiName", 1)		'仕入先名
Call apDescriptionIdList.Add("divKomokuDaibunruiName", 1)		'大分類名
Call apDescriptionIdList.Add("divKomokuChubunruiName", 1)		'中分類名
Call apDescriptionIdList.Add("divKomokuTani", 1)				'単位
Call apDescriptionIdList.Add("divKomokuKitenDay_Zenzitu", 1)	'基点日前日
Call apDescriptionIdList.Add("divKomokuKiten_1Week", 1)			'基点日を含む1週間
Call apDescriptionIdList.Add("divKomokuTankaTani", 1)			'単価単位

'【即受追加発注時・更新対象データインデックス】
Const P_CON_UPDATEDATA_IDX_KIGYO_CODE           = 0             '企業CD
Const P_CON_UPDATEDATA_IDX_KIGYO_NAME           = 1             '企業名称
Const P_CON_UPDATEDATA_IDX_TENPO_CODE           = 2             '店舗CD
Const P_CON_UPDATEDATA_IDX_TENPO_NAME           = 3             '店舗名称
Const P_CON_UPDATEDATA_IDX_BUMON_CODE           = 4             '部門CD
Const P_CON_UPDATEDATA_IDX_BUMON_NAME           = 5             '部門名称
Const P_CON_UPDATEDATA_IDX_SHIIRESAKI_CODE      = 6             '仕入先CD
Const P_CON_UPDATEDATA_IDX_SHIIRESAKI_NAME      = 7             '仕入先名称
Const P_CON_UPDATEDATA_IDX_EIGYOSHO_CODE        = 8             '営業所CD
Const P_CON_UPDATEDATA_IDX_EIGYOSHO_NAME        = 9             '営業所名称
Const P_CON_UPDATEDATA_IDX_KAMOKU_CODE          = 10            '科目CD
Const P_CON_UPDATEDATA_IDX_HATCHU_DATE          = 11            '発注日
Const P_CON_UPDATEDATA_IDX_SHIIRE_DATE          = 12            '仕入日（精算仕入日）
Const P_CON_UPDATEDATA_IDX_KENPIN_KUBUN         = 13            '検品区分
Const P_CON_UPDATEDATA_IDX_SHUKKA_FLG           = 14            '出荷確定ﾌﾗｸﾞ（出荷修正ﾌﾗｸﾞ）
Const P_CON_UPDATEDATA_IDX_SOUSHINSAKI_FAX      = 15            '送信先FAX番号
Const P_CON_UPDATEDATA_IDX_TENPO_FAX            = 16            '店舗FAX番号
Const P_CON_UPDATEDATA_IDX_KIGYOSHOKUZAI_CODE   = 17            '企業食材CD
Const P_CON_UPDATEDATA_IDX_KIGYOSHOKUZAI_NAME   = 18            '企業食材名称
Const P_CON_UPDATEDATA_IDX_KIKAKU               = 19            '規格
Const P_CON_UPDATEDATA_IDX_GYOSHASHOKUZAI_CODE  = 20            '業者食材CD
Const P_CON_UPDATEDATA_IDX_HATCHU_IRISU         = 21            '発注入数
Const P_CON_UPDATEDATA_IDX_HATCHU_AMOUNT        = 22            '発注数量
Const P_CON_UPDATEDATA_IDX_HATCHU_TANNI         = 23            '発注単位
Const P_CON_UPDATEDATA_IDX_SHUKKA_AMOUNT        = 24            '出荷数量（仕入数量）
Const P_CON_UPDATEDATA_IDX_TANKA_TANNI          = 25            '単価単位
Const P_CON_UPDATEDATA_IDX_TENPO_BAIKA          = 26            '店舗仕入単価
Const P_CON_UPDATEDATA_IDX_TENPO_SHIIREKINGAKU  = 27            '店舗仕入金額
Const P_CON_UPDATEDATA_IDX_HONBU_BAIKA          = 28            '仕入単価
Const P_CON_UPDATEDATA_IDX_HONBU_SHIIREKINGAKU  = 29            '仕入金額
Const P_CON_UPDATEDATA_IDX_TEKIYOU_CODE         = 30            '摘要CD
Const P_CON_UPDATEDATA_IDX_TEKIYOU_WORDS        = 31            '摘要文言
Const P_CON_UPDATEDATA_IDX_FRACTIONS_KUBUN      = 32            '合計端数処理区分
Const P_CON_UPDATEDATA_IDX_FRACTIONS_KETA       = 33            '合計端数桁数
Const P_CON_UPDATEDATA_IDX_TAX_KUBUN            = 34            '消費税区分
Const P_CON_UPDATEDATA_IDX_TAX_FRACTIONS_KUBUN  = 35            '消費税端数処理区分
Const P_CON_UPDATEDATA_IDX_TAX_FRACTIONS_KETA   = 36            '消費税端数桁数
Const P_CON_UPDATEDATA_IDX_TENPOTANKA_FLG       = 37            '店舗単価適用ﾌﾗｸﾞ
Const P_CON_UPDATEDATA_IDX_HAISOPATTERN_CODE    = 38            '配送ﾊﾟﾀｰﾝCD
Const P_CON_UPDATEDATA_IDX_KAMOKU_CODE_HATCHU_F = 39            '科目CD([H_発注F]登録用)
Const P_CON_UPDATEDATA_IDX_TAX_RATE_KUBUN       = 40            '消費税率区分
%>
