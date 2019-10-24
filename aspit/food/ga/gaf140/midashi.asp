<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</HEAD>
<BODY>
<form name="frmMid">
<table ALIGN="center"  VALIGN="top" WIDTH="360px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">

<% '---ins-sta 2001/11/30 by にしむら%>
	<tr >
		<td align="center" rowspan="2" height="18px" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">売上日報</font></td>
		<td align="center" height="9px" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">組数</font></td>
		<td align="center" height="9px" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap><font color="white">客数</font></td>
	</tr>
	<tr align="right" height="15px">
		<td height="15px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(request("hidHiKumisu"),0,,-1) %></td>
		<td height="15px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><% = FormatNumber(request("hidHiKyakusu"),0,,-1) %></td>
	</tr>
<% '---ins-end 2001/11/30 %>

	<tr>
			<td nowrap width="60px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>">
				<label style="width:60px;"><font color="white">客層ｺｰﾄﾞ</font></label>
			</td>
			<td nowrap width="200px"  align="center" bgcolor="<% = SELL_TABLE_TITLE %>">
				<label style="width:200px;"><font color="white">客層名称</font></label>
			</td>
			<td nowrap width="100px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>">
				<label style="width:100px;"><font color="white">組数</font></label>
			</td>
	</tr>
	<tr>
		<td width="260px" align="center" height="15px" bgcolor="<% = SELL_TABLE_TITLE %>"nowrap colspan="2">
			<label style="width:260px;"><font color="white">合計</font></label></td>
		<td width="100px" align="right" height="15px" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>
			<label style="width:100px;height:10px;text-align:middle"  align="right" id="midGoukei"><%=cfKanmaformat(request("hidGoukei"))%></label>
		</td>
	</tr>
</table>
</form>
</BODY>
</HTML>
<%
function cfKanmaformat(xNum)
'************************************************************************
'*  関数名　　: function cfKanmaformat()
'*  版数　　　: 001
'*  機能概要　: カンマ編集(12桁まで)
'*  引数　　　: xNum（編集対象変数)
'*  戻り値　　: 変換後文字列
'*  備考　　　:
'*  更新履歴　: 2001/09/19 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintNum
Dim apintKekka
Dim apintLen
	
	apintNum = xNum
	select case len(apintNum)
	case 1,2,3
		apintKekka = apintNum
	case 6,5,4
		if clng(apintNum) < 0 and len(apintNum) = 4 then     '-対応
			apintKekka = xNum   
		else
		apintLen = len(apintNum) - 3
		apintKekka = left(apintNum,apintLen) & "," & right(apintNum,3)		
		end if		
	case 7,8,9
		if clng(apintNum) < 0 and len(apintNum) = 7 then		'-対応
			apintKekka = left(apintNum,4) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 6
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		end if
	case 10,11,12
		if clng(apintNum) < 0 and len(apintNum) = 10 then		'-対応
			apintLen = len(apintNum) - 6
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 9
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
		end if
	end select 
	cfKanmaformat = apintKekka
end function%>