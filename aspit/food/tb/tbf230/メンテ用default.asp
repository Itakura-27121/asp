<% Option Explicit %>
<% Response.Buffer = True %>
<%
'************************************************************************
'*  ファイル名　  : メンテ用default.asp
'*  機能概要　　　: login.aspへ強制的に飛ばす
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 13.2.22 新規作成 by 田坂
'************************************************************************
			if trim(request("ReturnUrl"))="" then
				Response.Redirect "../../../portal/login.asp"
			else
				Response.Redirect trim(request("ReturnUrl"))
			end if		
%>
