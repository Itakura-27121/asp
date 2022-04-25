<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 002
'*  機能概要　　　: タイトル画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*                : 2010/06/04 Rev 10.6.4 単価設定機能追加対応 by宮本
'*				  : Rev 22.4.18   No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

	var SubWin
    //単価設定へのｳｲﾝﾄﾞｳの制御
    function asOpenWin(apstrKaishibi,apstrTenpoCd,apstrBumonCd,apstrSyokuzaiCd,apnumHuriKbn,apnumRowCnt,apnumTanka,apTankaSeigyoFlg,apHaisouTenpoCd)
	{

        if(apTankaSeigyoFlg == 0){
            url = '../subwin/tanka/entry_SeigyoFlag_Off.asp?cgstrKaishibi=' + apstrKaishibi
        }
        else{
            url = '../subwin/tanka/entry_SeigyoFlag_On.asp?cgstrKaishibi=' + apstrKaishibi
            url = url + '&cgstrHaisouTenpoCd=' + apHaisouTenpoCd
        }
		url = url + '&cgstrTenpoCd=' + apstrTenpoCd + '&cgstrBumonCd=' + apstrBumonCd 	
		url = url + '&cgstrSyokuzaiCd=' + apstrSyokuzaiCd + '&cgstrHuriKbn=' + apnumHuriKbn
	 	url = url + '&cgstrRowCnt=' + apnumRowCnt + '&cgstrTanka=' + apnumTanka;
       SubWin = window.open(url, 
    		"SubWin3", 
    		"toolbar=no,width=250,height=150,location=no,directories=no,status=yes,menubar=no,scrollbars=no,resizable=no");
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
<body>
 
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" HEIGHT="45px">
<tr>
	<td NOWRAP valign="top">
	<!--タイトル画像-->
	<img SRC="images/tgf310.gif" HEIGHT="40">
	</td>
</tr>
</table>

<!--ログイン情報-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" nowrap>
		<font color="white">USER</font>
	</td>
	<td colspan="3" NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" height="12px">
		<% = Session("LogonID") %>
	</td>
</tr>

<tr>
	<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">企業名</font>
	</td>
	<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_ComName") %>
	</td>

</tr>

<tr>
	<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" height="12px" NOWRAP>
		<font color="white">店舗名</font>
	</td>
	<td bgcolor="<% = GG_TABLE_FIELD %>" height="12px" NOWRAP>
		<% = Session("wk_BrcName") %>
	</td>

</tr>
</table>

</body>
</html>