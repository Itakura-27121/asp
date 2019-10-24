<!-- const.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_const.asp
'*  機能概要    : 定数および、実質的に定数であるモジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 新規作成 by 力久
'************************************************************************

Const P_CON_TITLE = "F/L管理表"  'プログラム名
Const P_CON_COL_WIDTH = "730px"			  '幅設定用
    
'出力形式
Const P_CON_OUTPUT_TYPE_WORK_TIME_NOT_DISPLAY = 0   '労働時間着地予測項目を表示しない
Const P_CON_OUTPUT_TYPE_WORK_TIME_DISPLAY     = 1   '労働時間着地予測項目を表示する 

Const P_CON_HYOJI_KENSAKU = 1           '検索結果表示：明細(画面上)
Const P_CON_HYOJI_PREVIEW = 2           '検索結果表示：プレビュー
Const P_CON_HYOJI_RECALC  = 3           '再計算

Const P_CON_GET_SQL_MEISAI_MODE  = 1    '明細用SQL取得
Const P_CON_GET_SQL_PREVIEW_MODE = 2    '帳票用SQL取得

'勤務予定出力区分
Const P_CON_WORK_PLAN_OUTPUT_KUBUN_WORK_PLAN  = 0   '勤怠予定
Const P_CON_WORK_PLAN_OUTPUT_KUBUN_SHIFT      = 1   'シフト

%>
