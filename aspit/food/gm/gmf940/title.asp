<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: タイトル画面表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/08/07 Ver 001 版数を001とする  by 柴田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//デフォルト表示件数の取得
function asSetKensu()
{
	var apintKensu = csGetCookie("DefaultKensu");
	if (apintKensu==""){
		apintKensu=15;
		}
		
	frmList.selHyoujiKensuList.value=apintKensu;
	frmCommand.selHyoujiKensuList.value=apintKensu;
	
	frmList.submit();
	frmCommand.submit();

}

-->
</script>

<% 
	call csGetCookie
	
	'複写処理共通画面
	call asOpenMenuCopySubWin()

	'変数宣言
	Dim aglngKigyoCd    '企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agstrTenpoKbn	'店舗区分
	
	aglngKigyoCd = Session("wk_ComCD")    '企業CDの取得
    aglngTenpoCd = Session("wk_BrcCD")    '店舗CDの取得

     '店舗区分の取得
	Call cfConnectDatabase
    xStr="select 店舗区分 from M_店舗 where 企業CD= "& aglngKigyoCd &" and 店舗CD= "& aglngTenpoCd
    objRS.Open xStr,objConn
    agstrTenpoKbn=objRS("店舗区分")
       
%>
<body onload="asSetKensu();">
  <table border="0" cellspacing="0" cellpadding="0" align="left" HEIGHT="40">
     <tr>
	   <td nowrap width="175px" valign="top">
	    <!--タイトル画像-->
	    <img src="images/gmf940.gif" HEIGHT="40"></td>
     </tr>

   <table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
   bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" >
   	<tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		 <font color="white">USER</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" width="100px" NOWRAP>
		 <% = Session("LogonID") %></td></tr>
	 <tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		 <font color="white">企業名</font></td>
		<td colspan="3" bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
	     <% = Session("wk_ComName") %></td>
	</tr>
	<tr>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		 <font color="white">店舗名</font></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="12px" nowrap>
	     <% = Session("wk_BrcName") %></td>
	</tr>

		<form name="frmList" target="fraList" action="list.asp" method="post">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="selHyoujiKensuList">
			<input type="hidden" name="hidTenpoKbn" value="<%=agstrTenpoKbn%>">
		</form>		
		<form name="frmCommand" target="fraCommand" action="command.asp" method="post">
			<input type="hidden" name="selHyoujiKensuList">
		</form>		
	</table>
</body>
</html>

<% sub asOpenMenuCopySubWin()
'************************************************************************
'*  関数名　　: sub asOpenMenuSubWin()
'*  版数　　　: 001
'*  機能概要　: メニュー検索SUB WINDOW を OPEN する。
'*  JAVA引数　: apstrKaishibi	IN 仕入先開始日
'*  戻り値　　: 無し
'*  備考　　　:
'************************************************************************
%>
<script language="JavaScript">
<!--

var subWin

function asOpenMenuCopySubWin(apstrKigyoCd){

	var url	
	var option
	
	url = '../../subwin/menu_copy/default.asp?cgstrKigyoCd=' + apstrKigyoCd

	option = 'width=700,height=500,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWin = window.open(url,'subWindow',option)
}

//ウインドウを閉じる
function asMenuCopyWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}	

-->
</script>
<%
end sub 
%>