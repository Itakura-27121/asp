<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数および、定数的に使用するモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 14.10.3 新規作成 by 安田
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
Const P_CON_TITLE_BROWSER = "期間シフト表"	'ブラウザのタイトルバーに表示されるタイトル
Dim apstrTitle

'【サブタイトル】
Const P_CON_SUB_TITLE_ID = 99999
Const P_CON_SUB_TITLE_NO = 0
Dim apstrSubTitle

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
Const P_CON_SHORI_MODE_MEISAI	 = 1	'ﾌﾟﾚﾋﾞｭｰ

'【区分値】
'帳票種別
Const P_CON_PDF_TYPE_TER220_1	= "ter220_1"		'時間表示
Const P_CON_PDF_TYPE_TER220_2	= "ter220_2"		'ｼﾌﾄﾊﾟﾀｰﾝ表示

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000
'コード入力最大値
Const P_CON_MAX_CODE_MULTIPLE = 200
'表示件数初期値
Const P_CON_MAX_COUNT_DEFAULT = 10
'年最小値・最大値
Dim P_CON_MIN_YEAR
Dim P_CON_MAX_YEAR
P_CON_MIN_YEAR = (Year(Now)-2)
P_CON_MAX_YEAR = (Year(Now)+2)

'【対象期間：ラジオボタン】
Const P_CON_GATUDO_SHITEI = 0
Const P_CON_KIKAN_SHITEI = 1

'【従業員区分：ラジオボタン】
Const P_CON_SYAIN_SHITEI = 0
Const P_CON_PA_SHITEI = 1
Const P_CON_ALL_SHITEI = 2

'【シフト表示区分：ラジオボタン】
Const P_CON_SHIFTPATTERN_SHITEI = 0
Const P_CON_TIME_SHITEI = 1

'【メッセージ】
Const P_CON_MSG_KINTAISHIME = "社員とPAで勤怠締の設定が異なるデータを含んでいます。<br>条件を絞るか、期間指定にて再度検索を行ってください。"
%>
