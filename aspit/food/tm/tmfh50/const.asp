<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.3.7   No.12_012 国分(受発注) 新規作成 by 江崎
'*              : Rev 21.6.2  No.158 仕入先間発注の利用エリア拡大対応 by 倉元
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
Const P_CON_TITLE_BROWSER = "営業所マスタ登録申請一覧"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 13025

Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

'【項目説明】
'不要

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

'【ログオンユーザ】
Dim apstrLogonUserId
apstrLogonUserId	= Trim(Session("LogonId"))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【処理モード】
Const P_CON_SHORI_MODE_MEISAI	 = 1	'明細検索・表示画面表示
Const P_CON_SHORI_MODE_KAKUNIN	 = 2	'確認

'【明細の列INDEX】
Const P_CON_COL_SEARCH_SINSEI_ID = 0	'申請ID
Const P_CON_COL_SEARCH_STATUS = 1		'ステータス
Const P_CON_COL_SEARCH_OYA_CD = 2	    '親の申請CD
Const P_CON_COL_SEARCH_SINSEI_NM = 3	'申請名称
Const P_CON_COL_SEARCH_HUYO_CD = 4		'付与CD
Const P_CON_COL_SEARCH_KYAKKA = 5		'却下
Const P_CON_COL_SEARCH_KANRI_CD = 6	    '自社管理CD
Const P_CON_COL_SEARCH_SIRE_CD = 7		'申請者企業CD
Const P_CON_COL_SEARCH_SIRE_NM = 8		'仕入先名称

'【確認画面の列INDEX】
Const P_CON_COL_KAKUNIN_SINSEI_ID = 0	    '申請ID
Const P_CON_COL_KAKUNIN_SINSEI_OYA_NM = 1	'申請企業名
Const P_CON_COL_KAKUNIN_SINSEI_NM = 2	    '申請店舗名
Const P_CON_COL_KAKUNIN_HUYO_CD = 3	        '付与CD
Const P_CON_COL_KAKUNIN_KYAKKA = 4		    '却下
Const P_CON_COL_KAKUNIN_MESSAGE = 5		    'メッセージ
Const P_CON_COL_KAKUNIN_SIRE_CD = 6		    '申請者企業CD
Const P_CON_COL_KAKUNIN_SIRE_NM = 7		    '仕入先名称

'【最大表示ページ】
Const P_CON_MAX_COUNT = 10

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 20

'【表示件数リスト】
Dim aparrMaxCount(6)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
aparrMaxCount(5) = 50
aparrMaxCount(6) = 100

'【メッセージ】
Const P_CON_KAKUTEI_CONFIRM	 = "確定処理を実行します。よろしいですか？"
Const P_CON_KAKUTEI_ERROR    = "確認対象のデータが存在しません"
Const P_CON_KAKUTEI_END      = "確定処理が完了しました"
Const P_CON_HUYO_ERROR       = "入力営業所CDは既に存在します"
Const P_CON_OYA_CHK          = "申請仕入先名"

'【確定取得データのINDEX】
Const P_CON_IDX_KAKUTEI_SINSEI_ID = 0	'申請ID
Const P_CON_IDX_KAKUTEI_OYA_CD = 1	    '親CD
Const P_CON_IDX_KAKUTEI_HUYO_CD = 2	    '付与CD
Const P_CON_IDX_KAKUTEI_KYAKKA = 3		'却下

'【ストアドプロシージャ名】
Const P_CON_PROCEDURE_NAME = "PM_ユーザ申請承認"

'【データパス】
Const P_CON_DATA_RCV_PASS_NAME = "m:\recvdata\"
Const P_CON_DATA_SND_PASS_NAME = "m:\senddata\"

'【仕入先表示メッセージ】
Const P_CON_OYANONE_MSG = "仕入先マスタが存在しません"

'【仕入先最大値(マスタ上有りえないもの・空白判定用)】
Const P_CON_OYA_OUTSIDE = 999999999

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン仕入先CD】
Dim aplngLogonShiiresakiCd
aplngLogonShiiresakiCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン営業所CD】
Dim apintLogonEigyoshoCd
apintLogonEigyoshoCd	= cfTryCInt(Trim(Session("wk_BrcCd")), 0)

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)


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

'【ストアドエラーメッセージ】
Dim aparrErrMsg(1, 3)
aparrErrMsg(0, 0) = 10
aparrErrMsg(1, 0) = "一時テーブル登録エラー"
aparrErrMsg(0, 1) = 20
aparrErrMsg(1, 1) = "ASPITコード登録エラー"
aparrErrMsg(0, 2) = 30
aparrErrMsg(1, 2) = "マスタテーブルコピーエラー"
aparrErrMsg(0, 3) = 40
aparrErrMsg(1, 3) = "登録申請管理ステータス更新エラー"
%>
