<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 15.2.19 新規作成 by末永
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  グローバル変数のデバッグモードフラグに反映
    agblnDebugMode = apblnConst_DebugMode

'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "在庫照会"  'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 7006
Dim P_CON_SUB_TITLE_NO
Dim apstrSubTitle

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

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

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
Const P_CON_SHORI_MODE_ZAIKOKAITEN      = 1   '在庫回転期間画面
Const P_CON_SHORI_MODE_LOSSRATE         = 2   'ロス率画面
Const P_CON_SHORI_MODE_NYUSHUKKO        = 3   '入出庫画面
'【区分値】

'対象期間区分
Const P_CON_KIKAN_SINGLE_MONTH          = 1   '単月指定
Const P_CON_KIKAN_SINGLE_DATE           = 2   '単日指定
Const P_CON_KIKAN_RANGE                 = 3   '範囲指定

'半製品区分
Const P_CON_HANSEIHIN_KBN_SHOKUZAI      = 0   '食材のみ
Const P_CON_HANSEIHIN_KBN_HANSEIHIN     = 1   '半製品のみ
Const P_CON_HANSEIHIN_KBN_ALL           = 99  '全て

'明細行区分
Const P_CON_KBN_MEISAI_GYO_SHOKUZAI     = 1   '食材明細
Const P_CON_KBN_MEISAI_GYO_TENPOBUMON   = 2   '店舗部門明細

'明細値区分
Const P_CON_KBN_MEISAI_VALUE_MONEY        = 1 '金額
Const P_CON_KBN_MEISAI_VALUE_MONEY_ROUND  = 2 '金額(千円以下四捨五入)
Const P_CON_KBN_MEISAI_VALUE_AMOUNT       = 3 '数量
Const P_CON_KBN_MEISAI_VALUE_AMOUNT_ROUND = 4 '数量(小数点以下四捨五入)

'ロス管理区分
Const P_CON_KBN_LOSS_KANRI_ALL              = 0 '全て
Const P_CON_KBN_LOSS_KANRI_HAIKI_TANAOROSHI = 1 '廃棄＋棚卸ロスのみ
Const P_CON_KBN_LOSS_KANRI_HAIKI            = 2 '廃棄ロスのみ

'ロス率区分
Const P_CON_KBN_LOSS_RATE_KBN_RATE      = 0   'ロス率
Const P_CON_KBN_LOSS_RATE_KBN_MONEY     = 1   'ロス数(金額)

'ロス率条件区分
Const P_CON_KBN_LOSS_RATE_IJOU          = 0   '以上
Const P_CON_KBN_LOSS_RATE_IKA           = 1   '以下
Const P_CON_KBN_LOSS_RATE_YORIUE        = 2   'より上
Const P_CON_KBN_LOSS_RATE_MIMAN         = 3   '未満

'ResultCode値
Const P_CON_RESULT_CODE_SURYO_SHUKEI_ERROR   = 5
Const P_CON_RESULT_CODE_LOSSKBN_SHUKEI_ERROR = 6

'表示順
Const P_CON_KBN_SORT_SHOKUZAICD         = 0   '食材CD
Const P_CON_KBN_SORT_LOSS_COUNT         = 1   'ロス金額(数)
Const P_CON_KBN_SORT_LOSS_RATE          = 2   'ロス率
Const P_CON_KBN_SORT_SHUKKO_COUNT       = 3   '出庫金額(数)計
Const P_CON_KBN_SORT_HAIKI_SHUKKO       = 4   '廃棄出庫金額(数)
Const P_CON_KBN_SORT_TANAOROSHI_SHUKKO  = 5   '棚卸出庫金額(数)

'【数値設定】
'SQLタイムアウト(sec)
Const P_CON_SQL_TIMEOUT = 60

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
'コマンドボタン
Const P_CON_IMG_CMD_ZAIKO_KAITEN              = "../tgf480/images/cmd_zaiko_kaiten.gif"        '在庫回転期間
Const P_CON_IMG_CMD_LOSS_RATE                 = "../tgf480/images/cmd_loss_rate.gif"           'ロス率
Const P_CON_IMG_CMD_NYUSHUKKO                 = "../tgf480/images/cmd_nyushukko.gif"           '入出庫一覧
Const P_CON_IMG_BTN_LOSS_PDF_LINK             = "../tgf480/images/LossPdfLink.gif"             '説明PDFリンク(ロス)
Const P_CON_IMG_BTN_KAITENSU_PDF_LINK         = "../tgf480/images/KaitenSuPdfLink.gif"         '説明PDFリンク(回転数)
Const P_CON_IMG_BTN_ZAIKOKAITENKIKAN_PDF_LINK = "../tgf480/images/ZaikoKaitenKikanPdfLink.gif" '説明PDFリンク(在庫回転期間)

'【帳票パス】
Const P_CON_PDF_NYUSHUKKO_MEISAI        = "tgf480_meisai"                   '縦の帳票(受注条件一覧)
Const P_CON_PDF_LOSS_SHOKUZAI_1         = "tgf480_loss_shokuzai_1"          '横の帳票(ロス率・食材明細・単位単価列なし)
Const P_CON_PDF_LOSS_SHOKUZAI_2         = "tgf480_loss_shokuzai_2"          '横の帳票(ロス率・食材明細・単価単位列あり)
Const P_CON_PDF_LOSS_TENPOBUMON_1       = "tgf480_loss_tenpobumon_1"        '横の帳票(ロス率・店舗部門明細・単価単位列なし)
Const P_CON_PDF_LOSS_TENPOBUMON_2       = "tgf480_loss_tenpobumon_2"        '横の帳票(ロス率・店舗部門明細・単価単位列あり)
Const P_CON_PDF_NYUSHUKKO_SHOKUZAI_1    = "tgf480_nyushukko_shokuzai_1"     '横の帳票(入出庫一覧・食材明細・単価単位列なし)
Const P_CON_PDF_NYUSHUKKO_SHOKUZAI_2    = "tgf480_nyushukko_shokuzai_2"     '横の帳票(入出庫一覧・食材明細・単価単位列あり)
Const P_CON_PDF_NYUSHUKKO_TENPOBUMON_1  = "tgf480_nyushukko_tenpobumon_1"   '横の帳票(入出庫一覧・店舗部門明細・単価単位列なし)
Const P_CON_PDF_NYUSHUKKO_TENPOBUMON_2  = "tgf480_nyushukko_tenpobumon_2"   '横の帳票(入出庫一覧・店舗部門明細・単価単位列あり)

'【在庫照会用ResultCode値】
Const P_CON_RESULT_CODE_NOT_OUTPUT      = 100 '帳票・ダウンロード出力不可
'【在庫照会用ﾒｯｾｰｼﾞ】
Const P_CON_RESULT_MSG_NOT_OUTPUT       = "複数食材の数量の集計は出力できません。"


'【結果コード定数】
Const P_CON_RESULT_CODE_BATCH_PROCESSING_WAIT = 6   'バッチが処理中である場合

%>
