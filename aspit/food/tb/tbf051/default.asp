<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 12.11.15-->
<%
'************************************************************************
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示(ｼﾞｰ機能)
'*  備考　　　　　:
'*  更新履歴　　  : Rev 12.1.5   新規作成 by 西野
'*          　　  : Rev 12.9.3   勤怠4次ﾌｪｰｽﾞ対応 所属店舗名の表示・画面遷移 by 西野
'*          　　  : Rev 12.11.15 iOS6,Android4対応 by 西野
'*  　　　　　　  : Rev 12.11.22 時間四捨五入表示  by 西野
'************************************************************************
%>

<%
	SESSION("PROCID") = "TBF051"
%>
<!--#INCLUDE FILE="../tbf050/common.asp"-->
<%
	Call asMain()
	Call asCreateDefaultHtml()
%>