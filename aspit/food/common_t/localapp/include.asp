<!-- include -->
<%
'************************************************************************
'*  モジュール名	: ローカルアプリケーション通信用共通関数の一括INCLUDE
'*	ファイル名		: include.asp
'*	機能概要		: 必要なincludeﾌｧｲﾙを一括で読み込む
'*	備考			:
'*	更新履歴		: Rev 11.11.28  新規作成 by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="common_vbs.asp"-->			<%' 共通 %>
<!--#INCLUDE FILE="AspitConfigControl.asp"-->	<%' AspitConfigからの要求を処理 %>
<!--#INCLUDE FILE="MKigyoControl.asp"-->		<%' MKigyoからの要求を処理 %>
<!--#INCLUDE FILE="MTempoControl.asp"-->		<%' MTempoからの要求を処理 %>
<!--#INCLUDE FILE="MShainControl.asp"-->		<%' MShainからの要求を処理 %>
<!--#INCLUDE FILE="MKintaiKihonControl.asp"-->	<%' MKintaiKihonからの要求を処理 %>
<!--#INCLUDE FILE="MTimeRecorderControl.asp"-->	<%' MTimeRecorderからの要求を処理 %>
<!--#INCLUDE FILE="BTimeRecorderControl.asp"-->	<%' BTimeRecorderからの要求を処理 %>
<!--#INCLUDE FILE="MJomonControl.asp"-->		<%' MJomonからの要求を処理 %>

<!--#INCLUDE FILE="../../common_t/timerecorder/include.asp"-->	<%' timerecorder共通%>
