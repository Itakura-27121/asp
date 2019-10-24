<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%
'-------------------------------------------------------------------------------
' ?^?C?g??  ?F???e?i?f?|?A?j?R?1
' ?t?@?C?????FKEI01End.asp
' ?????a?e  ?F???e?R?1?m?F???b?Z?[?W?d?\?|?・?e
' ?o?l      ?F 
' ???i??    ?FAll Rights Reserved. Copyright (C) 2001 ?u?{???j?V?X???R?i?D
'-------------------------------------------------------------------------------
%>

<!-- #include file="./InitProc.inc" -->
<!-- #include file="../AspitConst.inc" -->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="UNISYS Bizaction 2.11">
<!-- %CUSTOMIZE 1(1)% --><title><%= Session("LinkType") %></title>
<link REL="stylesheet" TYPE="text/css" HREF="../ichiran.css">
</head>
<body style="margin:0px;">

<!-- ﾌｫｰﾑﾃﾞｰﾀｸﾘｱ -->
<!-- #include file="./EB004FormClear.inc" -->
<%
    ' 条件用セッション変数をクリア
    Session("S_Keyword") = ""
    Session("S_Title") = ""
    Session("S_Naiyou") = ""
	Session("S_Toukousha") = ""
	Session("S_dropdownYearF") = 0
	Session("S_dropdownMonthF") = 0
	Session("S_dropdownDayF") = 0
	Session("S_dropdownYearT") = 0
	Session("S_dropdownMonthT") = 0
	Session("S_dropdownDayT") = 0
	Session("S_Sentaku") = ""

	Session("S_DateFlagF") = "OK"
	Session("S_DateFlagT") = "OK"

    Session("S_Flg") = 0
    Session("sql_where") =  "(投稿日 between DATEADD(month,-" & ConHyoujiKikan & ",getdate()) and getdate())"	
%>
<table cellspacing="0" cellpadding="0" border="0">
<tr><td><img src="../Image/header/ALL-TK.gif" WIDTH="776" HEIGHT="55"></td></tr>
<tr><td>&nbsp;</td></tr>
<tr><td align="left">
<table width="750" border="0" cellspacing="0" cellpadding="0">
	<tr>
	  <td width="15%" align="center">
	  <form action="<%= Application("portal") %>" method="post">
		<input type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
      </form>
	  </td>
	  <td width="85%"></td>
	</tr>
</table>
</td></tr>
<tr><td align="center">
<!-- %CUSTOMIZE 1(3)% -->投稿が完了しました。
</td></tr>
<tr><td>&nbsp;</td></tr>
<tr><td align="center">
<form action="<%= "../" & Session("AppDirectory") & "/" & Session("AppSubID") & "Ichiran.asp" %>" method="post">
<!-- %CUSTOMIZE 2(1)% --><input type="image" src="../Image/button/back.gif" name="OK" border="0" WIDTH="85" HEIGHT="27">
</form>
</td></tr>
</table>
</body>
</html>
