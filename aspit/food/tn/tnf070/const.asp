<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.5.29　新規作成 by森川
'*              : Rev 15.3.19　ヘッダ情報が同じ新規伝票の連続作成に対応 by 藤本
'*              : Rev 16.1.15　発注書備考2の文言変更対応 by 森川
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
Const P_CON_TITLE_BROWSER = "発注伝票入力"	'ブラウザのタイトルバーに表示されるタイトル
Const P_CON_TITLE_LAYER = "送信先指定"	            '送信先指定送信レイヤー
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 14005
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
Const P_CON_SHORI_MODE_SHINKI	 = 1	'新規伝票登録
Const P_CON_SHORI_MODE_HENPIN	 = 2	'返品伝票登録
Const P_CON_SHORI_MODE_TEISEI	 = 3	'訂正伝票登録
Const P_CON_SHORI_MODE_KOUSHIN	 = 4	'伝票更新
Const P_CON_SHORI_MODE_ETSURAN	 = 5	'伝票閲覧
Const P_CON_SHORI_MODE_ICHIRAN	 = 6	'伝票一覧

'【エラーコード】
Const P_CON_ERROR_CODE_JUCHUKIHON_NONE          = 1     '受注基本マスタ無し
Const P_CON_ERROR_CODE_KIGYO_NONE               = 2     '企業マスタ無し
Const P_CON_ERROR_CODE_SHIIRESAKI_KANREN_NONE   = 3     '仕入先関連付けマスタ無し
Const P_CON_ERROR_CODE_EIGYOSHO_KANREN_NONE     = 4     '営業所関連付けマスタ無し
Const P_CON_ERROR_CODE_HACCHUSAKI_NONE          = 5     '発注営業所選択マスタ無し
Const P_CON_ERROR_CODE_HEADER_RELOAD            = 6     'ヘッダ変更時の再読み込み
Const P_CON_ERROR_CODE_CANNOT_EDIT              = 7     '発注先営業所データ無し
Const P_CON_ERROR_CODE_UPDATEDATA_NONE          = 8     '更新対象データ無し
Const P_CON_ERROR_CODE_MEISAI_DATA_NONE         = 90
Const P_CON_ERROR_CODE_ERROR_ELSE               = 99


'【区分値】
'伝票区分
Const P_CON_DENPYOU_KUBUN_NORMAL    = 1     '通常伝票
Const P_CON_DENPYOU_KUBUN_HENPIN    = 2     '返品伝票

'送信ステータス
Const P_CON_SOUSHIN_STATUS_NOT_REQUIRE_TRANSMIT     = 0     '送信不要
Const P_CON_SOUSHIN_STATUS_CAN_TRANSMIT             = 1     '送信可
Const P_CON_SOUSHIN_STATUS_MANUAL_TRANSMIT          = 2     '手動送信
Const P_CON_SOUSHIN_STATUS_ALREADY_TRANSMITTED      = 3     '送信済
Const P_CON_SOUSHIN_STATUS_RE_TRANSMIT              = 4     '再送信
Const P_CON_SOUSHIN_STATUS_DOWNLOAD_ERROR           = 6     'ダウンロード失敗
Const P_CON_SOUSHIN_STATUS_DOWNLOAD_SUCCESS         = 7     'ダウンロード成功
Const P_CON_SOUSHIN_STATUS_TRANSMIT_ERROR           = 8     '送信失敗
Const P_CON_SOUSHIN_STATUS_TRANSMIT_SUCCESS         = 9     '送信成功

'伝票分割区分
Const P_CON_DENPYO_DIVIDE_KUBUN_DENPYO_DIVIDED  = 9


'送信起動区分
Const P_CON_TRANSMIT_KIDOU_KUBUN_MEISAI         = 0     '明細から送信
Const P_CON_TRANSMIT_KIDOU_KUBUN_LAYER          = 1     '送信先指定レイヤーから送信

'ボタンタイプ区分
Const P_CON_BUTTON_TYPE_TRANSMIT_MEISAI         = 1     '明細・送信ボタン
Const P_CON_BUTTON_TYPE_RETRANSMIT_MEISAI       = 2     '明細・再送信ボタン
Const P_CON_BUTTON_TYPE_TRANSMIT_LAYER          = 3     'レイヤー・送信ボタン
Const P_CON_BUTTON_TYPE_DOWNLOAD_MEISAI         = 4     '明細・ダウンロードボタン
Const P_CON_BUTTON_TYPE_REDOWNLOAD_MEISAI       = 5     '明細・再ダウンロードボタン
Const P_CON_BUTTON_TYPE_MEISAI_UP               = 6     '明細・上へボタン
Const P_CON_BUTTON_TYPE_MEISAI_DOWN             = 7     '明細・下へボタン

'明細編集可能区分
Const P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_NONE  = 1    '新規行・食材コード無し（全て編集可）
Const P_CON_EDITABLE_KUBUN_NEW_RECORD_CODE_EXIST = 2    '新規行・食材コード有（数量・単位・操作のみ編集可） 
Const P_CON_EDITABLE_KUBUN_REGISTERED_CODE_NONE  = 3    '更新行・食材コード無し（食材情報・数量のみ編集可）
Const P_CON_EDITABLE_KUBUN_REGISTERED_CODE_EXIST = 4    '更新行・食材コード有（数量のみ編集可）
Const P_CON_EDITABLE_KUBUN_HENPIN                = 5    '返品モード時（数量・単位のみ編集可）
Const P_CON_EDITABLE_KUBUN_TEISEI                = 6    '訂正モード時（数量・単位のみ編集可）
Const P_CON_EDITABLE_KUBUN_ETSURAN               = 7    '閲覧モード時（全て編集不可）

'【テーブル区分値】
'送信内容区分
Const P_CON_SOUSHIN_INFO_KUBUN_HACCHU           = 1     '発注書
Const P_CON_SOUSHIN_INFO_KUBUN_JUCHUKAKUTEI     = 2     '受注確定書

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
Const P_CON_BATCH_DOWNLOAD_ERROR                = 1     '異常終了
Const P_CON_BATCH_TRANSMIT_SUCCESS              = 9     '正常終了
COnst P_CON_BATCH_DOWNLOAD_SUCCESS              = 9     '正常終了

'単位区分
Const P_CON_TANNI_KUBUN_CASE                    = 1     'ケース
Const P_CON_TANNI_KUBUN_SEPARATE                = 2     'バラ

'企業区分
Const P_CON_KIGYO_KUBUN_SHIIRESAKI              = 2     '仕入先
Const P_CON_KIGYO_KUBUN_KIGYO                   = 3     '企業

'【発注書備考文言】
Const P_CON_MSG_HACCHU_BIKOU_1  = "納品先様発注No:"
Const P_CON_MSG_HACCHU_BIKOU_2  = "要返信、運賃が発生する場合は金額を明記下さい。  国分への納品書にはAS直送分と明記下さい。"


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
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+2)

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
Const P_CON_IMG_BTN_INSERT_RECORD           = "../tnf070/images/insert_record.gif"	            '行追加
Const P_CON_IMG_BTN_INSERT_RECORD_CD_NONE	= "../tnf070/images/insert_record_cd_none.gif"	    '食材コード無し行追加
Const P_CON_IMG_BTN_SHOW_RETRANSMIT         = "../tnf070/images/show_retransmit.gif"			'再送信表示ボタン
Const P_CON_IMG_BTN_SHOW_REDOWNLOAD         = "../tnf070/images/show_redownload.gif"			'再ダウンロード表示ボタン
Const P_CON_IMG_BTN_TRANSMIT_OFF            = "../tnf070/images/transmit_off.gif"			    '送信off
Const P_CON_IMG_BTN_TRANSMIT_ON             = "../tnf070/images/transmit_on.gif"			    '送信on
Const P_CON_IMG_BTN_RE_TRANSMIT_OFF         = "../tnf070/images/re_transmit_off.gif"	        '再送信off（明細）
Const P_CON_IMG_BTN_RE_TRANSMIT_ON          = "../tnf070/images/re_transmit_on.gif"		        '再送信on（明細）
Const P_CON_IMG_BTN_DOWNLOAD_OFF            = "../tnf070/images/download_off.gif"			    'ダウンロードoff
Const P_CON_IMG_BTN_DOWNLOAD_ON             = "../tnf070/images/download_on.gif"			    'ダウンロードon
Const P_CON_IMG_BTN_RE_DOWNLOAD_OFF         = "../tnf070/images/re_download_off.gif"	        '再ダウンロードoff（明細）
Const P_CON_IMG_BTN_RE_DOWNLOAD_ON          = "../tnf070/images/re_download_on.gif"		        '再ダウンロードon（明細）
Const P_CON_IMG_MEISAI_UP_OFF               = "../tnf070/images/icon_up_off.gif"			    '上へボタンoff
Const P_CON_IMG_MEISAI_UP_ON                = "../tnf070/images/icon_up_on.gif"			        '上へボタンon
Const P_CON_IMG_MEISAI_DOWN_OFF             = "../tnf070/images/icon_down_off.gif"			    '下へボタンoff
Const P_CON_IMG_MEISAI_DOWN_ON              = "../tnf070/images/icon_down_on.gif"			    '下へボタンon


%>
