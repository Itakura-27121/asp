<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<!--#INCLUDE FILE="../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : contents_p.asp
'*  版数　　　　　: 004
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　: PocketFoods様専用メニュー画面
'*  更新履歴　　  : 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'*  更新履歴　　  : 2009/09/09 Rev 9.9.9 ポータル再作成  by 大庭
'************************************************************************
%>
<html>
<head>
<title>無題ドキュメント</title>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<base target="main">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
<style type="text/css">
<!--
body { 
overflow-x: hidden;
}
-->
</style>
</head>

<script language="JavaScript" fptype="dynamicanimation">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
 
//ﾒﾆｭｰボタン押下時
function asMenuBtnClk(xMenuNm,xMenuId){
	frmMenu.hidMenuId.value = xMenuId
	frmMenu.hidMenuNm.value = xMenuNm
	frmMenu.submit();	
}
//-->
</script>
<script language="JavaScript1.2" fptype="dynamicanimation" src="../common/animate.js">
</script>
<%

	Dim agstrTitle()		'画面表示ﾃﾞｰﾀ取得用
	Dim agMenuId
	
	call Main()
	
sub Main()

Dim xIdx
Dim agstrFraMenu 'menu ﾌﾚｰﾑのasp名

agstrFraMenu = request("hidFraMenu")

%>
<body bgcolor=PaleGoldenrod leftmargin=11px 
 onload="<%if Session("sesMenuCd") <> "" then%>this['btnMenu'+ <%=Session("sesMenuCd")%>].click();<%end if%>" 
 onunload="asjSubWinClose()">
	<table width="132px" height="95%" align="center" bgcolor=PaleGoldenrod >
	<tr height="90%" valign="top">
		<td>
<%
	if (afGetMenuTitle()) then
		%><table width="100%"><%
	'メニューリスト作成
		For xIdx=0 to ubound(agstrTitle,2)
		%><tr>
			<td width="100%" valign="top" align="center" height="27px"><%		
			Call asMakeMenu(agstrTitle(1,xIdx), agstrTitle(0,xIdx)) 
		%></td></tr><%
		next
		%></table><%	
	end if
%>
		</td>
	</tr>
	<tr height="5px" valign="bottom"><td></td></tr>
	<tr height="10px" valign="bottom">
		<td valign="bottom">
		<table width="100%">
<!--		<tr>
			<td width="100%" valign="top" align="center" height="27px">
				<input type="button" value="ポータル" onclick="asjSubWinOpen()"  style="width:100%;height:24px;" id=ポータル name=ポータル>
			</td></tr>		
		<tr>
			<td width="100%" valign="top" align="center" height="27px">
<%		
'		Call asMakeMenu("パスワード変更","パスワード変更")
%>
			</td></tr>
-->			
		<tr>
			<td width="100%" valign="top" align="center" height="27px">
<%		
		Call asMakeMenu("トップメニュー","トップメニュー")
%>
			</td></tr>
		</table></td></tr>
		
		
			<tr><td>
	
	
	</td>
	</tr>
	</table>
	<form action="<%=agstrFraMenu%>" method="POST" name="frmMenu" onsubmit="return false" target="main">
		<input type="hidden" name="hidMenuId">
		<input type="hidden" name="hidMenuNm">
	</form>
	

	<form action="../../portal/logincheck.asp?job=3" method="POST" name="frmLogout" onsubmit="return false" target="_top">
	</form>
	<form action="<%=Application("Portal") %>" method="POST" name="frmTop" onsubmit="return false" target="_top">
	</form>
	
<script language="JavaScript" fptype="dynamicanimation">
<!--

//ﾒﾆｭｰボタン押下時
function asMenuBtnClk(xMenuNm,xMenuId){
	frmMenu.hidMenuId.value = xMenuId
	frmMenu.hidMenuNm.value = xMenuNm
	frmMenu.submit();	
}

var subWinPortal
function asjSubWinOpen()
{
	asjSubWinClose();
	
	var url
	var option

	url = '../../portal/default2.asp' 
	option = 'width=1000,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbars=no,'
	option = option + 'status=yes,location=no,resizable=yes'

	subWinPortal = window.open(url,'subWinPortal',option);
}
function asjSubWinClose()
{
	if (subWinPortal!=null){
		subWinPortal.close();
	}
}
//--
//-->
</script>
<%	
end sub
%>
<% 
function afGetMenuTitle()
'************************************************************************
'*  関数名　　: afGetMenuTitle() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ定義ﾃﾞｰﾀの取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xTempAry()	'Temp

	afGetMenuTitle = false	'戻値初期化
	
	xSql = "select M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号, "
	xSql = xSql & " M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名, "
	xSql = xSql & " isnull(M_ﾒﾆｭｰ表示順.表示順,99999) as Col_Order "
	xSql = xSql & " from M_ﾒﾆｭｰ管理 "
	xSql = xSql & " left join M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
	xSql = xSql & " on M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 "
	xSql = xSql & " left join M_ﾒﾆｭｰ表示順 "
	xSql = xSql & " on M_ﾒﾆｭｰ管理.企業CD = M_ﾒﾆｭｰ表示順.企業CD "
	xSql = xSql & " and  M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ表示順.ﾒﾆｭｰ番号 "
	xSql = xSql & " where M_ﾒﾆｭｰ管理.企業CD = " & Session("ComCd") 
 	xSql = xSql & " and M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	xSql = xSql & " order by Col_Order, "
	xSql = xSql & " M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順, "
	xSql = xSql & " M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
	
	xResult = cfMkArraySearchData(xSql,xTemp,agstrTitle,true)
	select case xResult
	case SQL_NG		  '異常終了
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afGetMenuTitle(contents_p.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		exit function	
	case SQL_DATA_NONE 'データ無し
		call asDisplayMsg(0)
		exit function	
	case SQL_SUCCESS  '成功
	end select
	
	afGetMenuTitle = True	'戻値設定
	
end function
%>

<%
Sub asMakeMenu(ByVal apstrTitle,ByVal apstrMenuCd)
'************************************************************************
'*  関数名　　: afGetMenuTitle() 
'*  版数　　　: 001
'*  機能概要　: ﾒﾆｭｰ項目を表示 or ログイン画面へ遷移
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'*  更新履歴　: 2009/09/09 Rev 9.9.9 ポータル再作成  by 大庭
'************************************************************************
	Dim xOnClk
	dim xButton
	
	select case apstrMenuCd 
	case "トップメニュー" 
		'if trim(SESSION("Admin_ComType")) = "1" then '管理者のﾕｰｻﾞｰﾛｸﾞｲﾝ時
		'	xOnClk = "frmLogout.submit();"
		'else
			xOnClk = "frmTop.submit();"
		'end if
	case "パスワード変更"
		xOnClk = "parent.hed.asjSubWinOpen(2);"
	case else
		xOnClk = "asMenuBtnClk('" & apstrTitle & "'," & apstrMenuCd & ");"
		xButton="btnMenu" & apstrMenuCd
	end select
%>
	<a onMouseOver="window.status='<%=apstrTitle%>';return true">
		<input type="button" style="width:100%;height:24px;" 
			onclick=<%=xOnClk%> value="<%=apstrTitle%>" id="<%=xButton%>">
	</a>

<%
End Sub
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "表示できるメニューが<br>ありません<br>(管理者に<br>問い合わせて<br>ください)"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に<br>問い合わせて<br>ください)"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<body bgcolor=PaleGoldenrod >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center></td></tr>
	</table>
</body>
	
</html>
<% 

End sub
%>