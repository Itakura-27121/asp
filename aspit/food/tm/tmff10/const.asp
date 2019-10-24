<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.9.19 業態・店舗ごとの設定機能、設定項目追加（勤怠シフト改善三次） by 安田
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
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE

'【タイトル】
Const P_CON_TITLE_BROWSER = "シフトパターンマスタ"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
'Const P_CON_SUB_TITLE_ID = 0
'Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle
	apstrSubTitle = ""

'【項目説明】
'不要な場合は削除してください
Set apDescriptionIdList = CreateObject("Scripting.Dictionary")
Call apDescriptionIdList.Add("tmff10Hyojijun", 1)

'【利用者区分】
'1:CON_ASPIT、2:CON_SIIRE、3:CON_HONBU、4:CON_TENPO、5:CON_SV、6:CON_MAKERKBN
Dim apstrComType
apstrComType		 = Trim(Session("ComType"))

Dim apintWkComType
apintWkComType = Trim(CStr(Session("Wk_ComType")))

'【ログ出力用名称】
'Ajax呼出時は適切に受け渡すこと
Dim apstrLogName

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim apintFcMode

'【ログオン企業CD】
Dim aplngLogonKigyoCd
aplngLogonKigyoCd	= cfTryCLng(Trim(Session("wk_ComCd")), 0)

'【ログオン店舗CD】
Dim aplngLogonTempoCd
aplngLogonTempoCd	=  cfTryCLng(Trim(Session("wk_BrcCD")), 0)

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


'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 15


'【表示件数リスト】
Dim aparrMaxCount(4)
aparrMaxCount(0) = 5
aparrMaxCount(1) = 10
aparrMaxCount(2) = 15
aparrMaxCount(3) = 20
aparrMaxCount(4) = 25
'aparrMaxCount(5) = 50
'aparrMaxCount(6) = 100

'【L_ログ用】
Const P_CON_INS_UPD_DEL = 1						'登録・更新・削除

'【パターン名称ラジオボタン】
Const P_CON_PATTERNNAME_AIMAI = 0
Const P_CON_PATTERNNAME_ALLITTI = 1
Const P_CON_PATTERNNAME_ZENPOITTI = 2
Const P_CON_PATTERNNAME_KOUHOITTI = 3

'【表示制御ラジオボタン】
Const  P_CON_HYOJISEIGYO_HYOJI = 0
Const  P_CON_HYOJISEIGYO_HYOJI_NONE = 1
Const  P_CON_HYOJISEIGYO_ALL = 2

'【レイヤー：設定単位ラジオボタン】
Const  P_CON_ALLTENPO_COMMON = 0
Const  P_CON_GYOTAI_COMMON = 1
Const  P_CON_TENPO_ONLY = 2

'【メッセージ】
Const MSG_ERRCHECKBOX           = "チェックボックスに１つ以上チェックしてください。"
Const MSG_ERRSHIHUTOTIME        = "シフト休憩時間はシフト時間内で設定してください。"
Const MSG_ERRM_SHIHUTO          = "シフト基本マスタが存在しません。"
Const MSG_ERR_TIMEINPUT         = "時間を設定して下さい。"
Const MSG_ERR_JUHUKU            = "重複する時間は入力できません。"
Const MSG_ERR_RESTTIME_INPURNUM = "休憩時間の入力順が不正です。"
Const MSG_ERR_INPURNUM_CHECK    = "休憩時間の入力順が不正です。\n　※【確認】入力順、時間帯の重複"
Const MSG_ERR_SYUTAIKIN         = "休憩時間は出退勤時間外の入力はできません。\r\n(※「出勤=休憩開始」「退勤=休憩終了」は無効です)"
Const MSG_ERR_24TIME_UPDATE     = "２４時間シフトはエラーデータとして更新されます。\n※時間：０、人件費：０"
Const MSG_ERR_TIMESETHANI       = "時間設定は、シフト開始時間({0}:00)をまたがない範囲を入力してください。"
Const MSG_ERR_ORVERFLOW         = "シフトパターンの登録可能件数99999件を超えたため、登録できません。"

'【エラーコード】
Const  P_CON_ERR_ORVERFLOW = 1
%>
