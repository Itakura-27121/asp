<!-- default_const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : ※下記のみ使用可能です(Rev 20.5.28時点)※
'*              : meisai_Ajax_WorkerList.asp
'*              : meisai_Ajax_Calendar.asp
'*              : meisai_Ajax_Nippou.asp
'*              : 
'*              : ※必要であれば追加してください※
'*  更新履歴    : Rev 18.7.5 No.17_001 勤怠大改修PJ_1次（s-682） by 吉村み
'*              : Rev 20.5.28  No.112  テストデータ作成自動化 by 力久
'*              : Rev 24.6.17  V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************

'【勤怠使用区分】
Const P_CON_KINTAI_USE_KUBUN_BEFORE_2018 = "1"   '勤怠2018以前
Const P_CON_KINTAI_USE_KUBUN_AFTER_2018  = "2"   '勤怠2018移行済み

'勤怠基本マスタ取得項目
Const P_CON_COL_KINTAI_MASTER_TIME_DISPLAY_METHOD = 1 '時間表示方法

'画像
Const P_CON_IMG_WARNING = "warning.gif?20240617" '労働時間警告画像
%>
