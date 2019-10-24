<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : const.asp
'*  機能概要    : 定数宣言
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************

'【デバッグモードフラグ】
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
Dim apblnConst_DebugMode
apblnConst_DebugMode = False
''apblnConst_DebugMode = True


'【ポータルシステムID】
Dim apintConst_SystemPortalId
apintConst_SystemPortalId = SYS_PORTAL_ID_URIAGE


'【タイトル】
Const P_CON_TITLE_BROWSER = "労働時間アップロード"	'ブラウザのタイトルバーに表示されるタイトル


'【処理モード】
Const P_CON_SHORI_MODE_MEISAI = 1	'明細表示画面表示
Const P_CON_SHORI_MODE_UPLOAD = 2	'アップロード処理（履歴画面表示）


'【数値設定】
'Ajaxタイムアウト(msec)
Const P_CON_AJAX_TIMEOUT = 150000


'【画像パス】
'コマンドボタン


%>
