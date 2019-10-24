<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="common/vbscript_meisai.asp"-->
<%
'************************************************************************
'*  ファイル名	: change.asp
'*  版数		: 001
'*  機能概要	: 改頁ボタンを表示
'*  備考		:
'*  更新履歴	: 2002/09/20 Ver 001 版数を001とする  by 山村
'*				: 2009/01/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'*				: 2011/03/31 Rev 11.3.31 iPhone/iPad対応 by 鈴木
'************************************************************************

	'ﾒｲﾝ処理
	Call asMain
%>

<%
Sub asMain()

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'引継値取得
	aglngRecNum       = Request("hidRecNum")		'ﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	aglngRecCnt       = Request("hidRecCnt")		'ﾚｺｰﾄﾞ件数
	agintHyojiKensu   = Request("selKensu")			'表示件数
	agstrHyojiResult  = Request("hidResult")		'検索結果
	agcurTotalKingaku = Request("hidTotalKingaku")	'当週発注金額
	If agcurTotalKingaku = "" Then
		agcurTotalKingaku = 0
	End If
	agstrBaseDay      = Request("hidBaseDay")
	
	'HTML作成
	Call asMakeHTML
	
End Sub
%>



<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/24 Ver 001 版数を001とする  by 山村
'*            : 2009/01/18 Rev 9.2.18 イートアンド対応　by M.Iiduka
'************************************************************************
	Dim xIdx		'ｶｳﾝﾀ
	Dim xstrBackBtn	'前へﾎﾞﾀﾝ
	Dim xstrNextBtn	'次へﾎﾞﾀﾝ

	'改ページボタン表示判別
	Select Case CInt(agstrHyojiResult)
		Case BUTTON_NONE	'ボタン無し
			xstrBackBtn=""
			xstrNextBtn=""
		Case BUTTON_NEXT	'次へボタン
			xstrBackBtn="<input type='hidden' name='btnBack'>"
			xstrNextBtn="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afChkKoushin(1);'>"
		Case BUTTON_BACK	'前へボタン
			xstrBackBtn="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afChkKoushin(2);'>"
			xstrNextBtn="<input type='hidden' name='btnNext'>"
		Case Else			'両ボタン
			xstrBackBtn="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afChkKoushin(2);'>"
			xstrNextBtn="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afChkKoushin(1);'>"
	End Select
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--

// コマンドボタン動作処理
function afChkKoushin(pIdx)
{
	if (parent.fraMeisai.ChkKoushin()==true) {
		afDisabled();
		afSubmit(pIdx);
	}
}

function afSubmit(pIdx)
{
	parent.fraMeisai.frmKoushin.hidPageHoukou.value=pIdx;
	parent.fraMeisai.frmKoushin.submit();
}

function afMovePage()
{
	if (parent.fraMeisai.ChkKoushin()==true) {
		parent.fraMeisai.MovePage(frmChangePage.selPage.value);
		afDisabled();
	} else {
		frmChangePage.selPage.value=<%=clng(aglngRecNum)/clng(agintHyojiKensu)+1%>;
	}
}

function afDisabled()
{
	frmChangePage.btnNext.disabled=true;
	frmChangePage.btnBack.disabled=true;
	frmChangePage.selPage.disabled=true;
	frmChangePage.btnKoushin.disabled=true;
}

//-->
</script>
</head>

<body>
<form action="meisai.asp" method="post" name="frmChangePage" target="fraMeisai">
	<table width="100%">
	<tr>
		<td>
			<b><font COLOR="navy">【累計期間】</font></b>
		</td>
		<td>&nbsp;</td>
	</tr>
	<tr>
		<td>
			&nbsp;<B><FONT COLOR="navy">
			当週累計 ： <%=right(agstrBaseDay,5)%>～<%=right(Format(dateadd("d",6,agstrBaseDay),"yyyy/mm/dd"),5)%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			前週累計 ： <%=right(Format(dateadd("d",-7,agstrBaseDay),"yyyy/mm/dd"),5)%>～<%=right(Format(dateadd("d",-1,agstrBaseDay),"yyyy/mm/dd"),5)%>
			</FONT></B>
		</td>
		<td align="right">
			<input type="button" name="btnKoushin" value="更　新" style="WIDTH:100px; HEIGHT:25px; font-size=14; background-color:yellow;color:navy"
				   onclick="if(parent.fraMeisai.ChkKoushin()){parent.fraCommand.KoushinKaishi();}">
		</td>
	</tr>
	</table>
	<table WIDTH="750px" ALIGN="left" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td nowrap align="center" valign="top">
			<input type="hidden" name="hidPageHoukou">
			<table align="center" border="0" cellPadding="0" cellSpacing="1" width="100%">
			<tr>
				<td width="100px" align="right">
					<%=xstrBackBtn%>
				</td>
				<td nowrap align="center" width="300px">
					<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
					<tr>
						<td nowrap bgcolor="<% = ORDER_TABLE_TITLE %>" height="21px" align="center">
							<font color="white">件数：</font>
							<font color="white"><strong><% = aglngRecCnt %></strong></font>
							<font color="white">件（</font>
							<select name="selPage" style="WIDTH: 45px" onchange="afMovePage();">
								<%For xIdx=1 To (CLng(aglngRecCnt)+CLng(agintHyojiKensu)-1)\CLng(agintHyojiKensu)%>
								<option value="<%=xIdx%>" <%If xIdx=CLng(aglngRecNum)/CLng(agintHyojiKensu)+1 Then Response.Write("selected") End If%>><%=xIdx%></option>
								<%next%>
							</select>
							<font color="white"> / <%= (CLng(aglngRecCnt)+CLng(agintHyojiKensu)-1)\CLng(agintHyojiKensu) %>ページ）
							</font>
						</td>
					</tr>
					</table>
				</td>	
				<td align="left" width="120px">
					<%=xstrNextBtn%>
				</td>
				<td align="left" width="100px">
					<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
					<tr height="22px">
						<td width="100%" bgcolor="<% = ORDER_TABLE_TITLE %>" align="center">
							<font color="white">当週発注金額</font>
						</td>
					</tr>
					</table>
				</td>
				<td align="left">
					&nbsp;&nbsp;&nbsp;<b><span style="font-size:18"><%=FormatNumber(agcurTotalKingaku,0,-1,0,-1)%></span></b>&nbsp;円
				</td>
			</tr>	
			</table>
		</td>
	</tr>
	<tr>
		<td nowrap align="center" valign="top">
			<table width="950px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="20px" >
				<%If Request("hidTekiyoDispKbn")="1" Then%>
				<td nowrap align="center" width="2%"  bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white">摘<br>要</font></td>	
				<td nowrap width="23%" align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white">食材名&nbsp;【規格】</font></td>
				<%Else%>
				<td nowrap width="25%" align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white">食材名&nbsp;【規格】</font></td>
				<%End If%>
				<td nowrap width="5%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white">入数</font></td>
				<td nowrap width="5%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white">発注<br>単位</font></td>
				<td nowrap width="5%"  align="center" bgcolor="#00994C"                > <font color="white"><%= right(Format(dateadd("d",-1,agstrBaseDay),"yyyy/mm/dd"),5)%><br>(<%=WeekDayName(WeekDay(dateadd("d",-1,agstrBaseDay)),true)%>)</font></td>		
				<td nowrap width="5%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white"><%= right(agstrBaseDay,5)%><br>(<%=WeekDayName(WeekDay(agstrBaseDay),true)%>)</font></td>
				<td nowrap width="5%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white"><%= right(Format(dateadd("d",1,agstrBaseDay),"yyyy/mm/dd"),5)%><br>(<%=WeekDayName(WeekDay(dateadd("d",1,agstrBaseDay)),true)%>)</font></td>
				<td nowrap width="5%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white"><%= right(Format(dateadd("d",2,agstrBaseDay),"yyyy/mm/dd"),5)%><br>(<%=WeekDayName(WeekDay(dateadd("d",2,agstrBaseDay)),true)%>)</font></td>
				<td nowrap width="5%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white"><%= right(Format(dateadd("d",3,agstrBaseDay),"yyyy/mm/dd"),5)%><br>(<%=WeekDayName(WeekDay(dateadd("d",3,agstrBaseDay)),true)%>)</font></td>
				<td nowrap width="5%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white"><%= right(Format(dateadd("d",4,agstrBaseDay),"yyyy/mm/dd"),5)%><br>(<%=WeekDayName(WeekDay(dateadd("d",4,agstrBaseDay)),true)%>)</font></td>
				<td nowrap width="5%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white"><%= right(Format(dateadd("d",5,agstrBaseDay),"yyyy/mm/dd"),5)%><br>(<%=WeekDayName(WeekDay(dateadd("d",5,agstrBaseDay)),true)%>)</font></td>
				<td nowrap width="5%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white"><%= right(Format(dateadd("d",6,agstrBaseDay),"yyyy/mm/dd"),5)%><br>(<%=WeekDayName(WeekDay(dateadd("d",6,agstrBaseDay)),true)%>)</font></td>
				<td nowrap width="5%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white">当週<br>累計</font></td>
				<td nowrap width="5%"  align="center" bgcolor="#00994C"                > <font color="white">前週<br>累計</font></td>
				<td nowrap width="6%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white">単価</font></td>
				<td nowrap width="9%"  align="center" bgcolor="<%= ORDER_TABLE_TITLE%>"> <font color="white">金額</font></td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
</form>
</body>
<%
End Sub
%>

