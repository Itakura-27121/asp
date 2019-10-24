<%
'************************************************************************
'*  モジュール名　: tb共通関数の一括INCLUDE
'*  機能概要　　　: 必要なincludeﾌｧｲﾙを一括で読み込む
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 11.12.12 新規作成 by 鈴木
'************************************************************************
%>

<!--#INCLUDE FILE="vbs_clsBKintaiF.asp"-->					<%' B_勤怠Fデータクラス%>
<!--#INCLUDE FILE="vbs_clsWBKintaiDataKoushinF.asp"-->		<%' WB_勤怠ﾃﾞｰﾀ更新Fクラス%>
<!--#INCLUDE FILE="vbs_clsWEShiftDataKoushinF.asp"-->		<%' WE_ｼﾌﾄﾃﾞｰﾀ更新データクラス%>

<!--#INCLUDE FILE="vbs_clsDakokuData.asp"-->				<%' 打刻データクラス%>
<!--#INCLUDE FILE="vbs_clsShainSetting.asp"-->				<%' 社員設定クラス%>
<!--#INCLUDE FILE="vbs_clsTankaTimeSetting.asp"-->			<%' 単価時間設定クラス%>
<!--#INCLUDE FILE="vbs_common.asp"-->						<%' 勤怠共通処理%>
<!--#INCLUDE FILE="vbs_kintai_data_update.asp"-->			<%' 勤怠データ更新共通処理%>
<!--#INCLUDE FILE="vbs_kintai_data_update_kin.asp"-->		<%' 勤怠データ更新共通処理(勤怠)%>
<!--#INCLUDE FILE="vbs_kintai_data_update_kinsub.asp"-->	<%' 勤怠サブ更新(バッチから移植分)%>
<!--#INCLUDE FILE="vbs_kintai_data_update_shift.asp"-->		<%' 勤怠データ更新共通処理(シフト)%>
<!--#INCLUDE FILE="vbs_kintai_data_update_time.asp"-->		<%' 勤怠データ更新共通処理(タイムレコーダ)%>




