<!-- default_const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : ※meisai_Ajax_WorkerList.aspとmeisai_Ajax_Calendar.aspのみ使用可能です(Rev 18.7.5時点)
'*              : 必要であれば追加してください
'*  更新履歴    : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'************************************************************************

'【勤怠使用区分】
Const P_CON_KINTAI_USE_KUBUN_BEFORE_2018 = "1"   '勤怠2018以前
Const P_CON_KINTAI_USE_KUBUN_AFTER_2018  = "2"   '勤怠2018移行済み
%>
