<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev14.4.25　No.12_012 国分(受発注) 新規作成 by 森川
'*              : Rev14.7.22　受注確定書一括送信機能追加 by 森川
'*              : Rev15.3.18　検索条件に発注元伝票番号、企業食材コードを追加 by 藤本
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
Const P_CON_TITLE_BROWSER = "発注伝票一覧"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle
Const P_CON_TITLE_LAYER = "送信先指定"	            '送信先指定送信レイヤー
Const P_CON_TITLE_LAYER_STATUS = "送信ステータス"	'送信ステータスレイヤー

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 14004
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
Const P_CON_SHORI_MODE_KOUSHIN	 = 4	'伝票更新(tnf070へ遷移時に使用)

'【エラーコード】
Const P_CON_ERROR_CODE_JUCHUKIHON_NONE          = 1     '受注基本マスタ無し
Const P_CON_ERROR_CODE_KIGYO_NONE               = 2     '企業マスタ無し
Const P_CON_ERROR_CODE_SHIIRESAKI_KANREN_NONE   = 3     '仕入先関連付けマスタ無し
Const P_CON_ERROR_CODE_EIGYOSHO_KANREN_NONE     = 4     '営業所関連付けマスタ無し
Const P_CON_ERROR_CODE_HACCHUSAKI_NONE          = 5     '発注営業所選択マスタ無し
Const P_CON_ERROR_CODE_MEISAI_DATA_NONE         = 90
Const P_CON_ERROR_CODE_ERROR_ELSE               = 99

'【Ajax明細表示タイプ】
Const P_CON_MEISAI_TYPE_SEARCH          = 1    '検索結果表示
Const P_CON_MEISAI_TYPE_ALLTRANSMIT     = 2    '受注確定書一括送信表示

'【レイヤー表示タイプ】
Const P_CON_LAYER_TYPE_STATUS      = 1    '送信ステータス表示
Const P_CON_LAYER_TYPE_TRANSMIT    = 2    '送信先指定送信表示

'【ワークテーブル】
Const P_CON_WK_TABLE_DENPYO_ICHIRAN             = "WTN_発注伝票一覧"
Const P_CON_WK_TABLE_JUCHUKAKUTEI_ALLTRANSMIT   = "WTN_発注伝票一覧_受注一括送信"

'【区分値】
'指定日（発注日／納品日）
Const P_CON_SHITEI_DATE_HACCHU                  = 1     '発注日
Const P_CON_SHITEI_DATE_NOUHIN                  = 2     '納品日
'指定日範囲（単日指定／範囲指定）
Const P_CON_DATE_RANGE_KUBUN_A_DAY              = 1     '単日指定
Const P_CON_DATE_RANGE_KUBUN_RANGE              = 2     '範囲指定
'伝票番号区分(自社伝票番号/発注元伝票番号)
Const P_CON_DENPYO_NUMBER_KUBUN_JISHA           = 1     '自社伝票番号
Const P_CON_DENPYO_NUMBER_KUBUN_HACCHUMOTO      = 2     '発注元伝票番号
'発注締区分
Const P_CON_SIME_KUBUN_ALL				        = 0		'全て
Const P_CON_SIME_KUBUN_TIGHT			        = 1		'締済みのみ
Const P_CON_SIME_KUBUN_UNTIGHT			        = 2		'未締のみ
'発注書/受注確定書送信区分
Const P_CON_SOUSHIN_KUBUN_ALL     		        = 0		'全て
Const P_CON_SOUSHIN_KUBUN_UNSENT_ONLY	        = 1		'未送信のみ
'表示順
Const P_CON_DISPLAY_ORDER_DENPYONUMBER          = 1     '伝票番号
Const P_CON_DISPLAY_ORDER_HACCHUSAKI            = 2     '発注先
Const P_CON_DISPLAY_ORDER_NOUHINSAKI            = 3     '納品先
'食材コード指定区分
Const P_CON_SHOKUZAI_CODE_JISHA                 = 1     '自社食材コード
Const P_CON_SHOKUZAI_CODE_KIGYOSHOKUZAI         = 2     '企業食材コード

'送信ステータス
Const P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT     = 0     '送信不要
Const P_CON_SOUSHIN_STATUS_CAN_TRANSMIT             = 1     '送信可
Const P_CON_SOUSHIN_STATUS_MANUAL_TRANSMIT          = 2     '手動送信
Const P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED      = 3     '送信済
Const P_CON_SOUSHIN_STATUS_RE_TRANSMIT              = 4     '再送信
Const P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR           = 8     '送信失敗
Const P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS         = 9     '送信成功

Const P_CON_FORMATDATE_STATUS_DENPYO                = 99    '明細表示・伝票最終更新日時


'送信起動区分
Const P_CON_TRANSMIT_KIDOU_KUBUN_MEISAI         = 0     '明細から送信
Const P_CON_TRANSMIT_KIDOU_KUBUN_LAYER          = 1     '送信先指定レイヤーから送信

'明細表示関数・呼び出し元区分
Const P_CON_CREATE_MEISAI_CALL_KUBUN_AJAX       = 0     'Ajaxから表示
Const P_CON_CREATE_MEISAI_CALL_KUBUN_BACK       = 1     '戻るボタンから表示

'ボタンタイプ区分
Const P_CON_BUTTON_TYPE_TRANSMIT_MEISAI         = 1     '明細・送信ボタン
Const P_CON_BUTTON_TYPE_RETRANSMIT_MEISAI       = 2     '明細・再送信ボタン
Const P_CON_BUTTON_TYPE_TRANSMIT_LAYER          = 3     'レイヤー・送信ボタン


'【テーブル区分値】
'送信内容区分
Const P_CON_SOUSHIN_INFO_KUBUN_HACCHU                   = 1     '発注書
Const P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI             = 2     '受注確定書
Const P_CON_SOUSHIN_INFO_KUBUN_ALLTRANSMIT_JUCHUKAKUTEI = 3     '受注確定書(一括送信)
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
'処理結果区分
Const P_CON_BATCH_TRANSMIT_UNPROCESSED          = 0     '未処理
Const P_CON_BATCH_TRANSMIT_ERROR                = 1     '異常終了
Const P_CON_BATCH_TRANSMIT_SUCCESS              = 9     '正常終了

'【明細INDEX】
'**検索ボタン押下時**
Const P_CON_IDX_RECORD_NUMBER			            = 0     '行番号
Const P_CON_IDX_DENPYO_NUMBER			            = 1     '発注元仕入先買掛伝票番号
Const P_CON_IDX_DENPYO_CREATE_NOUHINBI			    = 2     '伝票作成時納品日
Const P_CON_IDX_RECEIVED_DENPYO_NUMBER			    = 3     '発注元受信伝票番号
Const P_CON_IDX_NOUHINSAKI_NAME			            = 4     '納品先表示名称
Const P_CON_IDX_NOUHINSAKI_SOUSHIN_METHOD			= 5     '納品先送信方法区分
Const P_CON_IDX_NOUHINSAKI_CONTACT			        = 6     '納品先送信先
Const P_CON_IDX_NOUHINSAKI_SOUSHIN_STATUS		    = 7     '納品先送信ステータス
Const P_CON_IDX_NOUHINSAKI_LAST_TRANSMIT_DATE	    = 8     '納品先最終送信日時
Const P_CON_IDX_MOTOSHIIRE_EXIST_FLG                = 9     '中帳合存在フラグ
Const P_CON_IDX_MOTOSHIIRE_NAME		                = 10    '中帳合表示名称
Const P_CON_IDX_MOTOSHIIRE_SOUSHIN_METHOD			= 11    '中帳合送信方法区分
Const P_CON_IDX_MOTOSHIIRE_CONTACT		            = 12    '中帳合送信先
Const P_CON_IDX_MOTOSHIIRE_SOUSHIN_STATUS		    = 13    '中帳合送信ステータス
Const P_CON_IDX_MOTOSHIIRE_LAST_TRANSMIT_DATE	    = 14    '中帳合最終送信日時
Const P_CON_IDX_HACCHUSAKI_NAME			            = 15    '発注先表示名称
Const P_CON_IDX_HACCHUSAKI_SOUSHIN_METHOD			= 16    '発注先送信方法区分
Const P_CON_IDX_HACCHUSAKI_CONTACT		            = 17    '発注先送信先
Const P_CON_IDX_HACCHUSAKI_SOUSHIN_STATUS		    = 18    '発注先送信ステータス
Const P_CON_IDX_HACCHUSAKI_LAST_TRANSMIT_DATE       = 19    '発注書最終送信日時
Const P_CON_IDX_DENPYO_LAST_UPDATE_DATE             = 20    '伝票最終更新日時
Const P_CON_IDX_HACCHU_DATE				            = 21    '発注日
Const P_CON_IDX_NOUHIN_DATE   			            = 22    '納品日
Const P_CON_IDX_KUBUN 			                    = 23    '伝票区分
Const P_CON_IDX_GYOSU 			                    = 24    '伝票行数
Const P_CON_IDX_HEADER_CD			                = 25    'ヘッダーコード

'**受注確定書一括送信ボタン押下時**
Const P_CON_JUCHUALL_IDX_RECORD_NUMBER                      = 0     '行番号
Const P_CON_JUCHUALL_IDX_NOUHINSAKI_NAME                    = 1     '納品先送信先表示名称
Const P_CON_JUCHUALL_IDX_NOUHINSAKI_SOUSHIN_METHOD          = 2     '納品先送信方法
Const P_CON_JUCHUALL_IDX_NOUHINSAKI_CONTACT                 = 3     '納品先送信先
Const P_CON_JUCHUALL_IDX_NOUHINSAKI_SOUSHIN_STATUS          = 4     '納品先送信ステータス
Const P_CON_JUCHUALL_IDX_NOUHINSAKI_LAST_TRANSMIT_DATE      = 5     '納品先最終送信日時
Const P_CON_JUCHUALL_IDX_MOTOSHIIRE_EXIST_FLG               = 6     '中帳合存在フラグ
Const P_CON_JUCHUALL_IDX_MOTOSHIIRE_NAME		            = 7     '中帳合表示名称
Const P_CON_JUCHUALL_IDX_MOTOSHIIRE_SOUSHIN_METHOD		    = 8     '中帳合送信方法区分
Const P_CON_JUCHUALL_IDX_MOTOSHIIRE_CONTACT		            = 9     '中帳合送信先
Const P_CON_JUCHUALL_IDX_MOTOSHIIRE_SOUSHIN_STATUS		    = 10    '中帳合送信ステータス
Const P_CON_JUCHUALL_IDX_MOTOSHIIRE_LAST_TRANSMIT_DATE	    = 11    '中帳合最終送信日時
Const P_CON_JUCHUALL_IDX_HACCHUSAKI_NAME			        = 12    '発注先表示名称
Const P_CON_JUCHUALL_IDX_HACCHU_DATE				        = 13    '発注日
Const P_CON_JUCHUALL_IDX_NOUHIN_DATE   			            = 14    '納品日
Const P_CON_JUCHUALL_IDX_RECEIVED_DENPYO_NUMBER			    = 15    '発注元受信伝票番号
Const P_CON_JUCHUALL_IDX_DENPYO_NUMBER			            = 16    '発注元仕入先買掛伝票番号
Const P_CON_JUCHUALL_IDX_DENPYO_DENPYO_CREATE_NOUHINBI      = 17    '伝票作成時納品日
Const P_CON_JUCHUALL_IDX_JUCHUKAKUTEI_SOUSHIN_STATUS        = 18    '受注確定書送信ステータス
Const P_CON_JUCHUALL_IDX_DENPYO_LAST_UPDATE_DATE            = 19    '伝票最終更新日時
Const P_CON_JUCHUALL_IDX_GYOSU 			                    = 20    '伝票行数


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
Const P_CON_IMG_CMD_ALLTRANSMIT_JUCHUKAKUTEI  = "../tnf060/images/alltransmit_juchukakutei.gif"	'受注確定書一括送信ボタン（コマンド）
Const P_CON_IMG_BTN_SHOW_RETRANSMIT           = "../tnf060/images/show_retransmit.gif"			'再送信表示ボタン
Const P_CON_IMG_BTN_TRANSMIT_OFF              = "../tnf060/images/transmit_off.gif"			    '送信off
Const P_CON_IMG_BTN_TRANSMIT_ON               = "../tnf060/images/transmit_on.gif"			    '送信on
Const P_CON_IMG_BTN_RE_TRANSMIT_OFF           = "../tnf060/images/re_transmit_off.gif"	        '再送信off（明細）
Const P_CON_IMG_BTN_RE_TRANSMIT_ON            = "../tnf060/images/re_transmit_on.gif"		    '再送信on（明細）



%>
