<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : sessionset.asp
'*  機能概要    : セッション設定用？
'*  備考        : ★メモ（Rev 17.11.27 No.17_034 PHPログオン対応）★
'*              : Session("WK_ComType")も値を設定するようにRev 17.11.27で処理変更。
'*  更新履歴    : Rev ??.??.?? 新規作成 by ？？
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
	Session("WK_ComCD")=Request("selComCD")
	Session("WK_ComName")=Request("hidComName")
	if Request("selBrcCD")="NOSELECT" then
		Session("WK_BrcCD")=0
	else
		Session("WK_BrcCD")=clng(right(Request("selBrcCD"),4))
	end if
	Session("WK_BrcName")=Request("hidBrcName")
	
	if request("hidKbn") = "2" then
		session("hidType")=CON_SIIRE
		Session("WK_ComType") = CON_SIIRE
	'ADD Rev 9.4.6 by doi
	elseif request("hidKbn") = "6" then
		session("hidType")=CON_MAKERKBN
		Session("WK_ComType") = CON_MAKERKBN
	'↑ｺｺまで
	else
		session("hidType")=CON_HONBU
		Session("WK_ComType") = CON_HONBU
	end if
	if left(Request("selBrcCD"),1)="1" then
		Session("WK_Kbn")=CON_HONBU
	else
		Session("WK_Kbn")=CON_TENPO
        If Session("WK_ComType") = CON_HONBU Then
            Session("WK_ComType") = CON_TENPO
        End If
	end if
    
    'ログオン情報テーブルのセッション値を更新
    Call cfUpdateSessionValues(Nothing)
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
</HEAD>
<BODY onload="parent.close();">
</BODY>
</HTML>
