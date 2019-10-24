<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</HEAD>
<%
dim aglngKigyoCd
dim Yosankin
dim Jissekikin
dim Yosankyaku
dim Jissekikyaku
dim agintJyoken
dim hiritu

	aglngKigyoCd = Request("hidKigyoCd")
	Yosankin = Request("hidYosankin")
	Jissekikin = Request("hidJissekikin")
	Yosankyaku = request("hidYosankyaku")
	Jissekikyaku = request("hidJissekikyaku")
	agintJyoken = request("hidagintJyoken")
	hiritu = request("hidhiritu")
	
%>
<BODY>
<%
if agintJyoken = 2 then%>
<table ALIGN="center" VALIGN="bottom" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="50px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap><font color="white">店舗<br>ｺｰﾄﾞ</font></td>
		<td WIDTH="200px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap><font color="white">店舗名</font></td>
		<td WIDTH="140px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" colspan="2" nowrap><font color="white">予算</font></td>
		<td WIDTH="140px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" colspan="2" nowrap><font color="white">実績</font></td>
		<td WIDTH="60px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap><font color="white">予算比(%)</font></td>
		<td WIDTH="160px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" colspan="4" nowrap><font color="white">実績</font></td>
	</tr>
	<tr>
		<td WIDTH="60px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売上客数</font></td>
		<td WIDTH="80px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売上金額</font></td>
		<td WIDTH="60px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売上客数</font></td>
		<td WIDTH="80px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売上金額</font></td>
		<td WIDTH="40px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">日報</font></td>
		<td WIDTH="40px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">時間</font></td>
		<td WIDTH="40px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">ﾒﾆｭｰ</font></td>
		<td WIDTH="40px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">客層</font></td>
	</tr>
	<tr>
		<td WIDTH="250px" align="center"bgcolor="<% = SELL_TABLE_TITLE %>" colspan="2"nowrap><font color="white">合計</font></td>
		<td WIDTH="60px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idYosanKyaku"><%=cfKanmaformat(YosanKyaku)%></td>
		<td WIDTH="80px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idYosanKin"><%=cfKanmaformat(Yosankin)%></td>
		<td WIDTH="60px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idjissekiKyaku"><%=cfKanmaformat(Jissekikyaku)%></td>
		<td WIDTH="80px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idjissekiKin"><%=cfKanmaformat(Jissekikin)%></td>
		<td WIDTH="60px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idYosanhi"><%=Hiritu%></td>
		<td WIDTH="40px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idnull">　</td>
		<td WIDTH="40px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idnull">　</td>
		<td WIDTH="40px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idnull">　</td>
		<td WIDTH="40px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idnull">　</td>
	</tr>
</table>
<%
else
%>
<table ALIGN="center" VALIGN="bottom" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td WIDTH="140px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap><font color="white">売上日</font></td>
		<td WIDTH="190px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" colspan="2" nowrap><font color="white">予算</font></td>
		<td WIDTH="190px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" colspan="2" nowrap><font color="white">実績</font></td>
		<td WIDTH="70px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" rowspan="2" nowrap><font color="white">予算比(%)</font></td>
		<td WIDTH="160px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" colspan="4" nowrap><font color="white">実績</font></td>
	</tr>
	<tr>
		<td WIDTH="75px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売上客数</font></td>
		<td WIDTH="115px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売上金額</font></td>
		<td WIDTH="75px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売上客数</font></td>
		<td WIDTH="115px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">売上金額</font></td>
		<td WIDTH="40px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">日報</font></td>
		<td WIDTH="40px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">時間</font></td>
		<td WIDTH="40px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">ﾒﾆｭｰ</font></td>
		<td WIDTH="40px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">客層</font></td>
	</tr>
	<tr>
		<td WIDTH="140px" align="center" bgcolor="<% = SELL_TABLE_TITLE %>" nowrap><font color="white">合計</font></td>
		<td WIDTH="75px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap id="idYosanKyaku"><%=cfKanmaformat(yosankyaku)%></td>
		<td WIDTH="115px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap id="idYosanKin"><%=cfKanmaformat(yosankin)%></td>
		<td WIDTH="75px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap id="idjissekiKyaku"><%=cfKanmaformat(Jissekikyaku)%></td>
		<td WIDTH="115px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap id="idjissekiKin"><%=cfKanmaformat(Jissekikin)%></td>
		<td WIDTH="70px" align="right"bgcolor="<% = SELL_TABLE_FIELD %>"nowrap id="idYosanhi"><%=Hiritu%></td>
		<td WIDTH="40px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idnull">　</td>
		<td WIDTH="40px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idnull">　</td>
		<td WIDTH="40px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idnull">　</td>
		<td WIDTH="40px" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap id="idnull">　</td>
	</tr>
</table>
<%
end if
%>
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
		if ccur(apintNum) < 0 and len(apintNum) = 10 then		'-対応
			apintLen = len(apintNum) - 6
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & right(apintNum,3)
		else
		apintLen = len(apintNum) - 9
		apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
		end if
	case 13
		if ccur(apintNum) < 0 and len(apintNum) = 13 then		'-対応
			apintLen = len(apintNum) - 12
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & right(apintNum,3)
		else
			apintLen = len(apintNum) - 12
			apintKekka = left(apintNum,apintLen) & "," & mid(apintNum,apintLen + 1,3) & "," & mid(apintNum,apintLen + 4,3) & "," & mid(apintNum,apintLen + 7,3) & "," & right(apintNum,3)
		end if
	end select 
	cfKanmaformat = apintKekka
end function%>