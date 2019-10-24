<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数宣言
'*  備考        : 
'*  更新履歴    : Rev 13.7.8 新規作成 by 江崎
'************************************************************************

'【デバッグモードフラグ】
Dim apblnConst_DebugMode
apblnConst_DebugMode = False


'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_ZAIKO

'【ログ出力用名称】
Dim apstrLogName

'【タイトル】
Const P_CON_TITLE_BROWSER     = "在庫締"	'ブラウザのタイトルバーに表示されるタイトル

'【締実行メッセージ】
Const P_CON_EXECUTE_MSG       = "{0}年{1}月度の在庫締を行いますか？"
Const P_CON_NO_EXECUTE_MSG    = "{0}年{1}月度の締処理は実行出来ません。"

'【エラー定数】
Const P_CON_NO_EXIST_KIGYO      = 1		'企業
Const P_CON_NO_EXIST_ZAIKO      = 2		'在庫コントロール
Const P_CON_NO_SIME_ZAIKO       = 3		'在庫コントロールに締日が未設定

'【在庫締チェック結果】
Const P_CON_ZAIKO_SIME_OK       = 0		'OK
Const P_CON_ZAIKO_SIME_NG       = 1		'NG

'【処理ステータス】
Const P_CON_ZAIKO_PROCESS       = 1		'処理中

'【実行EXE名称】
Const P_CON_EXECUTE_NAME       = "tgp230.exe"

'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000

%>
