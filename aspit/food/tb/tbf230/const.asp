<!-- const.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<%
'************************************************************************
'*	ファイル名　: const.asp
'*  機能概要　　: 共通定数の設定
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'*  　　　　　　: Rev 12.8.2 ボタン名称改善＆800×600サイズ対応 by 神田
'*  　　　　　　: Rev 14.5.9 日付切替区分対応 by 樋野
'*              : Rev 18.12.26 No.18_046  勤怠データ移行プログラム構築(s-885) by 力久
'************************************************************************
%>

<%
'●共通定数
Const P_CON_TITLE  = "タイムレコーダー"
Const P_CON_PROCID = "tbf230"
'エラーコード定数
Const P_CON_ERR_START_LOGINDATA_NONE   = 1	'クッキーがあるが、ログイン情報が無し
Const P_CON_ERR_START_SESSION_NONE     = 2	'クッキーが無く、SESSION情報が無し
Const P_CON_ERR_START_DOUBLE_LOGIN     = 3	'二重ログイン
Const P_CON_ERR_TENPO_MASTER_NONE      = 4	'M_店舗(M_企業)無し
Const P_CON_ERR_KINTAI_MASTER_NON      = 5	'M_勤怠基本 無し
Const P_CON_ERR_TIMERECORD_MASTER_NONE = 6	'M_ﾀｲﾑﾚｺｰﾀﾞｰ 無し
Const P_CON_ERR_SHAIN_MASTER_NONE      = 7	'M_社員 無し
Const P_CON_ERR_SHAIN_SEARCH_NONE      = 8	'検索社員が存在しない
Const P_CON_ERR_PASSWORD_NONE          = 9	'パスワードが正しくない
Const P_CON_ERR_GPS_INFOMATION_NONE    = 10	'GPS情報取得できない
Const P_CON_ERR_KOUSHIN                = 11	'更新完了
Const P_CON_ERR_DELETE                 = 12	'削除完了
Const P_CON_ERR_KINTAI_DATA_CONVERT    = 13	'勤怠データ移行中
Const P_CON_ERR_KINTAI_DATA_CONVERTED  = 14	'勤怠データ移行後
Const P_CON_ERR_DB_ERROR               = 99	'DBｴﾗｰ

Const P_CON_ERR_MSG_KINTAI_DATA_CONVERT = "データ移行処理中のため打刻することができません"
Const P_CON_ERR_MSG_KINTAI_DATA_CONVERTED = "勤怠データは移行が行われたため、\n現在使用のタイムレコーダーはご利用出来ません。"


'●共通変数
Dim apstrCookieId	'クッキーID情報
Dim aplngErrorCd	'エラーCD
Dim apstrErrorMsg	'エラーメッセージ(Ajax用ｴﾗｰ)
Dim aplngKigyoCd	'企業CD
Dim aplngTenpoCd	'店舗CD
Dim apstrKigyoNm	'企業名
Dim apstrTenpoNm	'店舗名
Dim apstrUserId		'ﾕｰｻﾞID
Dim apintFcKubun	'FC区分
Dim aplngFcKigyoCd	'FC企業かﾛｸﾞｲﾝ企業か(FC企業:M_企業修正.FC店舗設定=1 And 店舗=FC店舗)
Dim apstrServerDate	'サーバー日付
Dim apstrToDay		'本日日付
Dim apstrTomorrowDate		'翌日日付
Dim apintValidTime	'○時間[ログイン情報は無視する経過時間]
Dim apstrChangeoverTime	'日付切替時間
Dim apstrChangeoverKbn	'日付切替区分

'●前日退勤チェック変数
Dim apstrZenjituToday	'前日日付
Dim apblnZenjituCheck	'前日退勤が存在するか[True:存在 False:無い]

'●ﾀｲﾑﾚｺｰﾀﾞｰ画面変数
Dim apintJugyouinDisplayKbn	'従業員表示区分
Dim apintPassWordDisplayKbn	'ﾊﾟｽﾜｰﾄﾞ表示区分(1:項目表示)
Dim apstrNyutenBtnName		'入店ﾎﾞﾀﾝ名称
Dim apstrTaitenBtnName		'退店ﾎﾞﾀﾝ名称
Dim apblnNyutenBtnFlg		'入店ﾎﾞﾀﾝ表示ﾌﾗｸﾞ[True:表示/False:非表示]
Dim apblnTaitenBtnFlg		'退店ﾎﾞﾀﾝ表示ﾌﾗｸﾞ[True:表示/False:非表示]
Dim apblnCount1BtnFlg		'ｶｳﾝﾄ1ﾎﾞﾀﾝ表示ﾌﾗｸﾞ[True:表示/False:非表示]
Dim apblnCount2BtnFlg		'ｶｳﾝﾄ2ﾎﾞﾀﾝ表示ﾌﾗｸﾞ[True:表示/False:非表示]
Dim apblnCount3BtnFlg		'ｶｳﾝﾄ3ﾎﾞﾀﾝ表示ﾌﾗｸﾞ[True:表示/False:非表示]
Dim apintDisplaySizeFlg		'WEB画面ｻｲｽﾞ区分[0:通常/1:800×600]
Dim aplngSearchJugyouinCode	'検索用従業員CD
Dim apstrSearchPassWord		'検索用ﾊﾟｽﾜｰﾄﾞ
Dim apstrCheckNyutenTime	'入力チェック用入店時間[yyyy/mm/dd hh:nn(時刻のみまるめ)]
'従業員一覧変数
Dim apstrJugyouinIchiranData()	'従業員一覧ﾃﾞｰﾀ
Dim aplngJugyouinIchiranCnt		'従業員一覧ﾃﾞｰﾀ総数
Const P_CON_J_ICHIRAN_JITENPO   = 0
Const P_CON_J_ICHIRAN_CODE      = 1
Const P_CON_J_ICHIRAN_NAME      = 2
Const P_CON_J_ICHIRAN_KUBUN     = 3
Const P_CON_J_ICHIRAN_KUBUN_TXT = 4
'勤怠マスタ変数
Dim apstrKintaiMasterData()
Dim aplngKintaiMasterCnt
Const P_CON_KINTAI_M_REST_1  = 0
Const P_CON_KINTAI_M_REST_2  = 1
Const P_CON_KINTAI_M_COUNT_1 = 2
Const P_CON_KINTAI_M_COUNT_2 = 3
Const P_CON_KINTAI_M_COUNT_3 = 4
'検索従業員変数
Dim apstrJugyouinSearchData()
Dim aplngJugyouinSearchCnt

'●出勤者一覧変数
Dim apstrShukkinListData()
Dim apstrShukkinListCnt
Const P_CON_SHUKKIN_CODE = 0	'社員CD
Const P_CON_SHUKKIN_NAME = 1	'氏名
Const P_CON_SHUKKIN_NYUTEN = 2	'入店時間
Const P_CON_SHUKKIN_TAITEN = 3	'退店時間
Const P_CON_SHUKKIN_STATUS = 4	'ステータス
Const P_CON_SHUKKIN_ERROR  = 5	'エラー(0:エラー無し 1:エラー有り)
Const P_CON_SHUKKIN_KUBUN  = 6	'区分(0:通常 1:休憩中 2:退勤orエラー(背景グレー))


'●出勤予定者一覧変数
Const P_CON_HOUR_YOTEI_DISPLAY = 4	'予定表示時間(default:現在の時間帯から4時間を表示)
Dim apstrYoteiListKijunHour			'予定時間の基準時間
Dim apstrYoteiListData()
Dim apstrYoteiListCnt


'●パスワード変更画面変数
Dim apintSubWinExeFlg	'実行ﾌﾗｸﾞ(1:従業員ﾊﾟｽﾜｰﾄﾞ / 2:GPSﾊﾟｽﾜｰﾄﾞ)

'●GPS設定変数
Dim apdblNowLatitude	'現在の緯度
Dim apdblNowLongitude	'現在の経度
Dim aplngNowAccident	'現在の誤差
Dim apdblMasterLatitude	'マスタの緯度
Dim apdblMasterLongitude'マスタの経度
Dim aplngMasterRange	'マスタの許可範囲(半径○m)
Dim apstrConvertNowLat	'現在の緯度(99°99′99″表記)
Dim apstrConvertNowLng	'現在の経度(999°99′99″表記)
Dim apstrConvertMstLat	'マスタの緯度(99°99′99″表記)
Dim apstrConvertMstLng	'マスタの経度(999°99′99″表記)
Dim apstrGPSMasterData()'M_GPS範囲設定ﾃﾞｰﾀ
Dim aplngGPSMasterCnt	'M_GPS範囲設定ﾃﾞｰﾀ総数
Dim aplngInputGPSRange		'入力した許可範囲
Dim apstrInputGPSPassWord	'入力したパスワード
%>