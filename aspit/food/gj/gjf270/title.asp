<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  機能概要　　　: 
'*  備考　　　　　:
'*  更新履歴　　　: Rev.12.6.22 新規作成 by 田坂
'************************************************************************
%>	
<html>

<%Call asCreateHtml_Head %>

<body>
	<form action="#" method="POST" name="frmKensaku" target="_self">
	<table BORDER="0" CELLSPACING="1" CELLPADDING="1" width="100%">
	    <tr HEIGHT="45px">
		    <td NOWRAP valign="top" WIDTH="180px">
		    <!--タイトル画像-->
			    <img alt="受注一括入力" SRC="images/gjf270.png"  HEIGHT="40"><br>
	        </td>
		    <td NOWRAP WIDTH="*" align="left" valign="top" rowspan="2">
			    <!--ログイン情報-->
			    <table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
			    <tr height="20px">
				    <td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" nowrap>
					    <font color="white">USER</font>	</td>
				    <td colspan="3" NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>">
					    <% = Session("LogonID") %></td></tr>
			    <tr height="20px">
				    <td bgcolor="<% = REFER_TABLE_TITLE %>" NOWRAP>
					    <font color="white">企業名</font></td>
				    <td bgcolor="<% = REFER_TABLE_FIELD %>" NOWRAP>
					    <% = Session("wk_ComName") %></td></tr>
			    <tr height="20px">
				    <td bgcolor="<% = REFER_TABLE_TITLE %>" NOWRAP>
					    <font color="white">営業所名</font></td>
				    <td bgcolor="<% = REFER_TABLE_FIELD %>" NOWRAP>
					    <% = cfSetSpace(Session("wk_BrcName")) %></td></tr>
			    </table>
		    </td>
        </tr>
	</table>
	</form>
</body>
</html>
