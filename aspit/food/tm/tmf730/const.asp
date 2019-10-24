<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.3.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
'apblnConst_DebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_SHIIRE

'【タイトル】
Const P_CON_TITLE_BROWSER = "オーダーブックマスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13022
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("LastUpdateDate", 1)
Call apDescriptionIdList.Add("RegistStatus", 1)

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION			（M_企業選択を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI			（M_企業仕入先を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO			（M_仕入先営業所設定を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION	（M_店舗仕入先選択を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI

'【メンテナンス企業限定フラグ】
Dim apblnFlagMaintenanceOnly
apblnFlagMaintenanceOnly = False

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim apintLogonEigyoshoCd
apintLogonEigyoshoCd	= cfTryCInt(Trim(Session("wk_BrcCd")), 0)

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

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
Const P_CON_SHORI_MODE_MEISAI	 = 1	'明細検索・表示画面表示


'【区分値】
'指定条件
Const P_CON_SHITEI_METHOD_VALUE					= 1		'値指定
Const P_CON_SHITEI_METHOD_MULTIPLE				= 2		'複数指定
Const P_CON_SHITEI_METHOD_PREFIX_SEARCH 		= 3		'前方一致
Const P_CON_SHITEI_METHOD_RANGE					= 4		'範囲指定
'取扱食材
Const P_CON_TORIATSUKAI_KUBUN_ALL				= 9		'全て
Const P_CON_TORIATSUKAI_KUBUN_CURRENT			= 1		'取扱中
Const P_CON_TORIATSUKAI_KUBUN_DISCON			= 2		'取扱終了
'登録状況
Const P_CON_REGIST_STATUS_ALL					= 9		'全て
Const P_CON_REGIST_STATUS_REGISTERED			= 1		'設定済
Const P_CON_REGIST_STATUS_NONE					= 0		'未設定
'表示パターン
Const P_CON_DISPLAY_PATTERN_HEAD_0_LF_0			= 0		'仕入先ヘッダ表示無し、改ページ条件無
Const P_CON_DISPLAY_PATTERN_HEAD_0_LF_1			= 1		'仕入先ヘッダ表示無し、改ページ仕入先毎
Const P_CON_DISPLAY_PATTERN_HEAD_1_LF_0			= 2		'仕入先ヘッダ表示、改ページ条件無
Const P_CON_DISPLAY_PATTERN_HEAD_1_LF_1			= 3		'仕入先ヘッダ表示、改ページ仕入先毎
'表示食材コード
Const P_CON_DISPLAY_CODE_TYPE_JISHA_CODE		= 1		'自社コード
Const P_CON_DISPLAY_CODE_TYPE_KIGYO_SHOKUZAI	= 2		'企業食材コード
'出力単位
Const P_CON_OUTPUT_UNIT_KIGYO					= 0		'企業単位
Const P_CON_OUTPUT_UNIT_TEMPO					= 1		'店舗単位
'表示選択状態
Const P_CON_DISPLAY_SELECTION_FLAG_ALL			= 9		'全て
Const P_CON_DISPLAY_SELECTION_FLAG_FALSE		= 0		'未選択
Const P_CON_DISPLAY_SELECTION_FLAG_TRUE			= 1		'選択
'直倉区分
Const P_CON_CHOKU_KURA_KUBUN_DEFAULT			= 0		'空白
Const P_CON_CHOKU_KURA_KUBUN_CHOKUSOU			= 1		'直送
Const P_CON_CHOKU_KURA_KUBUN_KURADASHI			= 2		'倉出
'帳票種別
Const P_CON_PDF_TYPE_ORDERBOOK					= "tmf730_1"		'オーダーブック
Const P_CON_PDF_TYPE_JUCHU_JOKEN_ICHIRAN		= "tmf730_2"		'受注条件一覧
Const P_CON_PDF_TYPE_PDF_DOWNLOAD				= "PdfDownload"		'PDFダウンロード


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
P_CON_MAX_YEAR = (Year(Now)+2)
'メーカー別受注条件一覧・納品時刻オフセット
Const P_CON_JUCHU_JOKEN_ICHIRAN_OFFSET_HOUR		= -1
Const P_CON_JUCHU_JOKEN_ICHIRAN_OFFSET_MINUTE	= 0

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
Const P_CON_IMG_CMD_PREVIEW1	= "../tmf730/images/cmd_preview1.gif"			'オーダーブック
Const P_CON_IMG_CMD_PREVIEW2	= "../tmf730/images/cmd_preview2.gif"			'受注条件一覧
Const P_CON_IMG_CMD_PDFDOWNLOAD	= "../tmf730/images/cmd_PdfDownload.gif"		'PDFダウンロード
Const P_CON_IMG_CMD_CSVDOWNLOAD	= "../tmf730/images/cmd_CsvDownload.gif"		'CSVダウンロード

%>
