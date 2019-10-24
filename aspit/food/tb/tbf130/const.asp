<!-- const.asp -->
<%
'************************************************************************
'*	ファイル名　: const.asp
'*  機能概要　　: 共通定数の設定
'*  備考　　　　:
'*  更新履歴　　: Rev 12.7.2 新規作成 by 神田
'************************************************************************
%>

<%
'●●定数●●
Const P_CON_TITLE = "勤怠予定アップロード"
'エラー定数
Const P_CON_ERR_NONE_CONTROL_MASTER = 1		'マスタ受信ファイルパスが存在しない
Const P_CON_ERR_UPLOAD_RESULT       = 2		'アップロード結果
Const P_CON_ERR_DB_ERROR            = 99	'DBｴﾗｰ
'フェーズ定数
Const P_CON_PHASE_DOWNUOLAD = "1"	'ダウンロード
%>

<%
'●●変数●●
Dim aplngErrorCd		'エラーCD
Dim apstrPhase			'フェーズ
Dim apstrUploadResult	'アップロード結果
%>
