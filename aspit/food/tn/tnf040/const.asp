<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev14.5.14　No.12_012 国分(受発注) 新規作成 by 森川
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
Const P_CON_TITLE_BROWSER = "発注データダウンロード"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 14003
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
'不要

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【マスタ参照区分】
'0:G_CON_MASTER_REFER_TYPE_KIGYO_SELECTION							（[M_企業選択]を参照）
'1:G_CON_MASTER_REFER_TYPE_KIGYO_SHIIRESAKI							（[M_企業仕入先]を参照）
'2:G_CON_MASTER_REFER_TYPE_SHIIRE_EIGYOSHO							（[M_仕入先営業所設定]を参照）
'3:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION					（[M_店舗仕入先選択]を参照）
'4:G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO	（[M_店舗仕入先選択]と[M_仕入先営業所設定]を参照）
Dim apintMstReferType
apintMstReferType = G_CON_MASTER_REFER_TYPE_TENPO_SHIIRE_SELECTION_SHIIRE_EIGYOSHO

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

'【エラーコード】
Const P_CON_ERROR_CODE_JUCHUKIHON_NONE          = 1     '受注基本マスタ無し
Const P_CON_ERROR_CODE_KIGYO_NONE               = 2     '企業マスタ無し
Const P_CON_ERROR_CODE_SHIIRESAKI_KANREN_NONE   = 3     '仕入先関連付けマスタ無し
Const P_CON_ERROR_CODE_EIGYOSHO_KANREN_NONE     = 4     '営業所関連付けマスタ無し
Const P_CON_ERROR_CODE_HACCHUSAKI_NONE          = 5     '発注営業所選択マスタ無し
Const P_CON_ERROR_CODE_DENPYOKANRI_NONE         = 6     '買掛伝票番号管理マスタ無し
Const P_CON_ERROR_CODE_MEISAI_DATA_NONE         = 90
Const P_CON_ERROR_CODE_ERROR_ELSE               = 99

'【Ajax明細表示タイプ】
Const P_CON_MEISAI_TYPE_SEARCH   = 1    '検索結果表示
Const P_CON_MEISAI_TYPE_CHECK    = 2    '確認結果表示


'【区分値】
'指定日（発注日／納品日）
Const P_CON_SHITEI_DATE_HACCHU                  = 1     '発注日
Const P_CON_SHITEI_DATE_NOUHIN                  = 2     '納品日
'指定日範囲（単日指定／範囲指定）
Const P_CON_DATE_RANGE_KUBUN_A_DAY              = 1     '単日指定
Const P_CON_DATE_RANGE_KUBUN_RANGE              = 2     '範囲指定

'ダウンロード
Const P_CON_DOWNLOAD_OFF				        = 0		'チェックオフ
Const P_CON_DOWNLOAD_ON     			        = 1		'チェックオン
'表示順
Const P_CON_DISPLAY_ORDER_DENPYONUMBER          = 1     '伝票番号
Const P_CON_DISPLAY_ORDER_HACCHUSAKI            = 2     '発注先
Const P_CON_DISPLAY_ORDER_NOUHINSAKI            = 3     '納品先

'ボタンタイプ区分
Const P_CON_BUTTON_TYPE_DOWNLOAD_MEISAI         = 1     '明細・ダウンロードボタン
Const P_CON_BUTTON_TYPE_REDOWNLOAD_MEISAI       = 2     '明細・再ダウンロードボタン

'【テーブル区分値】
'直倉区分
Const P_CON_CHOKU_KURA_KUBUN_ALL                = 0     '全て
Const P_CON_CHOKU_KURA_KUBUN_CHOKUSOU           = 1     '直送のみ
Const P_CON_CHOKU_KURA_KUBUN_KURADASHI          = 2     '倉出のみ
'送信内容区分
Const P_CON_SOUSHIN_INFO_KUBUN_HACCHU           = 1     '発注書
Const P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI     = 2     '受注確定書
'企業区分
Const P_CON_KIGYO_KUBUN_SHIIRESAKI              = 2     '仕入先
Const P_CON_KIGYO_KUBUN_KIGYO                   = 3     '企業
'送信先区分
Const P_CON_SOUSHINSAKI_KUBUN_HACCHUSAKI_SHIIRESAKI = 1 '発注先仕入先
Const P_CON_SOUSHINSAKI_KUBUN_HACCHUMOTO_SHIIRESAKI = 2 '発注元仕入先
Const P_CON_SOUSHINSAKI_KUBUN_NAKACHOAI             = 3 '中帳合
Const P_CON_SOUSHINSAKI_KUBUN_NOUHINSAKI            = 4 '納品先
'送信方法区分
Const P_CON_SOUSHIN_METHOD_KUBUN_NOT_REQUIRED   = 0     '送信不要
Const P_CON_SOUSHIN_METHOD_KUBUN_FAX            = 1     'FAX
Const P_CON_SOUSHIN_METHOD_KUBUN_MAIL           = 2     'MAIL
Const P_CON_SOUSHIN_METHOD_KUBUN_CSVDL          = 9     'CSVDL  
'伝票分割区分
Const P_CON_DENPYO_DIVIDE_KUBUN_HACCHUSAKI      = 1     '発注先単位
Const P_CON_DENPYO_DIVIDE_KUBUN_NAKACHOAI       = 2     '中帳合単位
Const P_CON_DENPYO_DIVIDE_KUBUN_NOUHINSAKI      = 3     '納品先単位
Const P_CON_DENPYO_DIVIDE_KUBUN_DENPYONUMBER    = 4     '発注元受信伝票番号
Const P_CON_DENPYO_DIVIDE_KUBUN_DENPYO_DIVIDED  = 9     '伝票分割済み（入出荷予定伝票のデータ）

'ダウンロード区分
Const P_CON_DLKUBUN_CAN_DOWNLOAD            = 1     'ダウンロード可
Const P_CON_DLKUBUN_RE_DOWNLOAD             = 2     '再ダウンロード
Const P_CON_DLKUBUN_ALREADY_DOWNLOADED      = 9     'ダウンロード済

'処理結果区分
Const P_CON_BATCH_DOWNLOAD_ERROR                = 1     '異常終了
Const P_CON_BATCH_DOWNLOAD_SUCCESS              = 9     '正常終了

'【明細INDEX】
Const P_CON_IDX_RECORD_NUMBER			    = 0
Const P_CON_IDX_DENPYO_NUMBER			    = 1
Const P_CON_IDX_RECEIVED_DENPYO_NUMBER	    = 2
Const P_CON_IDX_NOUHINSAKI_NAME			    = 3
Const P_CON_IDX_MOTOSHIIRE_NAME		        = 4
Const P_CON_IDX_HACCHUSAKI_NAME			    = 5
Const P_CON_IDX_CHOKU_KURA_KUBUN 			= 6
Const P_CON_IDX_TRANSMIT_METHOD_KUBUN		= 7
Const P_CON_IDX_DOWNLOAD_KUBUN              = 8
Const P_CON_IDX_HACCHU_DATE				    = 9
Const P_CON_IDX_NOUHIN_DATE   			    = 10
Const P_CON_IDX_HEADER_CODE   			    = 11

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 20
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
Const P_CON_IMG_BTN_SHOW_REDOWNLOAD   = "../tnf040/images/show_redownload.gif"			'再ダウンロード表示ボタン
Const P_CON_IMG_BTN_DOWNLOAD_OFF      = "../tnf040/images/download_off.gif"			    'ダウンロードoff
Const P_CON_IMG_BTN_DOWNLOAD_ON       = "../tnf040/images/download_on.gif"			    'ダウンロードon
Const P_CON_IMG_BTN_RE_DOWNLOAD_OFF   = "../tnf040/images/re_download_off.gif"	        '再ダウンロードoff（明細）
Const P_CON_IMG_BTN_RE_DOWNLOAD_ON    = "../tnf040/images/re_download_on.gif"		    '再ダウンロードon（明細）



%>
