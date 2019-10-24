<!-- include.asp -->
<%
'************************************************************************
'*	ファイル名　: include.asp
'*  機能概要　　: タイムレコーダー関連ファイルの一括INCLUDE
'*  備考　　　　:
'*  更新履歴　　: Rev 12.2.6 新規作成 by 神田
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/cTime.asp"-->		<%' タイムテーブル共通関数%>
<!--#INCLUDE FILE="../../tb/common/include.asp"-->	<%' tb共通関数%>
<!--#INCLUDE FILE="vbs_dakoku.asp"-->				<%' 打刻関数%>
<!--#INCLUDE FILE="vbs_getdata.asp"-->				<%' データ取得関数%>
<!--#INCLUDE FILE="vbs_gps.asp"-->					<%' GPS関連関数%>
<!--#INCLUDE FILE="vbs_shift.asp"-->				<%' シフトデータ取得関数%>
<!--#INCLUDE FILE="vbs_shukkinList.asp"-->			<%' 出勤データ取得関数%>