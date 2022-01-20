<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　　: title.asp
'*  機能概要　　　: タイトルを表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/15 Ver 001 版数を001とする  by 田代
'*                : 2010/06/01 Rev 10.6.1 単価設定機能追加対応 by宮本
'*                : Rev 22.1.19 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 井上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

	var SubWin
    //単価設定へのｳｲﾝﾄﾞｳの制御
    function asOpenWin(apstrKaishibi,apstrTenpoCd,apstrBumonCd,apstrSyokuzaiCd,apnumHuriKbn,apnumRowCnt)
    {
    	var apProcID;

    	url = '../subwin/tanka/entry.asp?cgstrKaishibi=' + apstrKaishibi
		url = url + '&cgstrTenpoCd=' + apstrTenpoCd + '&cgstrBumonCd=' + apstrBumonCd 	
		url = url + '&cgstrSyokuzaiCd=' + apstrSyokuzaiCd + '&cgstrHuriKbn=' + apnumHuriKbn
	 	url = url + '&cgstrRowCnt=' + apnumRowCnt;
       SubWin = window.open(url, 
    		"SubWin3", 
    		"toolbar=no,width=520,height=150,location=no,directories=no,status=yes,menubar=no,scrollbars=no,resizable=no");
    }

	//ウインドウを閉じる
	function asWindowChk()
	{
		if (SubWin==null){
			return true;
		}
		if (SubWin.closed){
			return true;
		}else{
			SubWin.close();
		}
	}	

-->
</script>
</head>

<body onUnload="asWindowChk();">
<table border="0" cellspacing="0" cellpadding="0" height="45px">
<tr>
	<td nowrap width="175px" valign="top">
	<!--タイトル画像-->
	<img src="images/ggf030.gif" WIDTH="170" HEIGHT="40">
	</td>
</tr>
</table>

<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">USER</font>
		</td>
		<td colspan="3" bgcolor="<% = GG_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("LogonID") %>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
			<font color="white">企業名</font>
		</td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" nowrap>
			<% = Session("wk_ComName") %>
		</td>
	</tr>
	<tr>

		<td bgcolor="<% = GG_TABLE_TITLE %>" width="45px" height="12px" NOWRAP>
			<font color="white">店舗名</font></td>
		<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" NOWRAP>
			<% = Session("wk_BrcName") %></td>
	</tr>
    <form name="frmList" target="fraList" action="list.asp" method="post">
    	<input type="hidden" name="selKensu">
    </form>		
</table>
</body>
</html>