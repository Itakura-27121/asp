<%@ Language=VBScript %>
<%
'************************************************************************
'*  モジュール名　: errorselect.asp
'*  版数　　　　　: 001
'*  機能概要　　　: エラーページへ移動
'*  備考　　　　　: 
'*  更新履歴　　　: 2000/12/19 Ver 001 版数を001とする  by 志藤
'************************************************************************
%>
<SCRIPT Language="JavaScript">
<!--
function jump()
{
	top.window.location.href = "errormsg.asp?errorCd=<% = Request("errorCd") %>&FdbFlg=<% = Request("FdbFlg") %>";
}
 -->
</SCRIPT>
</HEAD>
<BODY onLoad="setTimeout('jump()',0);">
</BODY>
</HTML>
