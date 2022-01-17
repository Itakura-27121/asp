<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : contents.asp
'*  機能概要    : FDB用のメニュー画面の中央左ペインを表示
'*  備考        : FDB専用メニュー画面
'*  更新履歴    : 2008/11/04 Rev 8.11.04 新規作成  by 土井
'*              : Rev 17.11.27 No.17_034 PHPログオン対応・ログアウト先を修正 by 吉村
'*              : Rev 22.1.17  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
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

var subWinPw
var subWinKg
//ﾊﾟｽﾜｰﾄﾞ変更
function asjSubWinOpenPw(xMsgFlg)
{
	var url
	var option

	url = 'subwin_pw.asp?hidMsgFlg=' + xMsgFlg 
	option = 'width=520,height=220,top=240,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWinPw = window.open(url,'subWindow',option);
}
function asjSubWinClosePw()
{
	if (subWinPw!=null){
		subWinPw.close();
	}
}
//企業選択
function asjSubWinOpenKg(xMsgFlg)
{
	var url
	var option

	url = 'subwin_kigyo.asp?hidMsgFlg=' + xMsgFlg 
	option = 'width=520,height=400,top=150,left=320,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWinKg = window.open(url,'subWindow',option);
}
function asjSubWinCloseKg()
{
	if (subWinKg!=null){
		subWinKg.close();
	}
}

//ﾒﾆｭｰボタン押下時
function asMenuBtnClk(xMenuNm,xMenuId){
	frmMenu.hidMenuId.value = xMenuId
	frmMenu.hidMenuNm.value = xMenuNm
	frmMenu.submit();	
}
//-->
</script>
<script language="JavaScript1.2" fptype="dynamicanimation" src="../../food/common/animate.js">
</script>
<%

	Dim agstrTitle()		'画面表示ﾃﾞｰﾀ取得用
	Dim agMenuId
	
	call Main()
	
sub Main()

Dim xIdx

%>
<body bgcolor="white">
<br>
	<table width="150px" height="95%" align="center" >
	<tr height="90%" valign="top">
		<td>
<%
	if (afGetMenuTitle()) then
		%><table width="150px" align=center><%
		'メニューリスト作成
		For xIdx=0 to ubound(agstrTitle,2)
		%><tr>
			<td width="150px" valign="top" align="center" height="35px"><%		
			Call asMakeMenu(agstrTitle(1,xIdx), agstrTitle(0,xIdx)) 
		%></td></tr><%
		next
		%></table><%	
	end if
%>
		</td>
	</tr>
	<tr height="5px" valign="bottom"><td></td></tr>
	<tr height="48px" valign="bottom">
		<td valign="bottom">
		<table width="150px" align=center>
<%
		if cint(Session("ComType")) = 1 then
%>
		<tr>
			<td width="150px" valign="top" align="center" height="35px">
<%
		Call asMakeMenu("企業選択","企業選択")
%>
			</td></tr>
		<tr>
			<td width="150px" valign="top" align="center" height="35px">
<%		
		Call asMakeMenu("会員登録","会員登録")
%>
			</td></tr>
<%
		end if
%>
		<tr>
			<td width="150px" valign="top" align="center" height="35px">
<%		
		Call asMakeMenu("パスワード変更","パスワード変更")
%>
			</td></tr>
		<tr>
			<td width="150px" valign="top" align="center" height="35px">
<%		
		Call asMakeMenu("ログアウト","ログアウト")
%>
			</td></tr>
	</table>
	<!--メニュー-->
	<form action="menu.asp" method="POST" name="frmMenu" onsubmit="return false" target="main">
		<input type="hidden" name="hidMenuId">
		<input type="hidden" name="hidMenuNm">
	</form>
	<!--会員登録-->
	<form action="../fm/fmf040/default.asp" method="POST" name="frmUser" onsubmit="return false" target="_top">
	</form>
	<form action="<%= LOAD_MAPPATH_2 %>/api/auth/logoff" method="POST" name="frmTop" onsubmit="return false" target="_top">
	</form>


<script language="JavaScript" fptype="dynamicanimation">
<!--

//ﾒﾆｭｰボタン押下時
function asMenuBtnClk(xMenuNm,xMenuId){
	frmMenu.hidMenuId.value = xMenuId
	frmMenu.hidMenuNm.value = xMenuNm
	frmMenu.submit();	
}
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
'*  更新履歴　: 2008/11/04 Rev 8.11.04 新規作成  by 土井
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xTempAry()	'Temp

	afGetMenuTitle = false	'戻値初期化
	
	xSql = "SELECT M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号, "
	xSql = xSql & " M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名, "
	xSql = xSql & " IsNull(M_ﾒﾆｭｰ表示順.表示順,99999) as Col_Order "
	xSql = xSql & " FROM M_ﾒﾆｭｰ管理 "
	xSql = xSql & " LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
	xSql = xSql & " ON M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 "
	xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ表示順 "
	xSql = xSql & " ON M_ﾒﾆｭｰ管理.企業CD = M_ﾒﾆｭｰ表示順.企業CD "
	xSql = xSql & " AND  M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ表示順.ﾒﾆｭｰ番号 "
	xSql = xSql & " WHERE M_ﾒﾆｭｰ管理.企業CD = " & Session("ComCd") 
 	xSql = xSql & " AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
 	xSql = xSql & " AND M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.FDBﾒﾆｭｰﾌﾗｸﾞ = 1"
	xSql = xSql & " ORDER BY Col_Order, "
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
'*  更新履歴　: 2008/11/04 Rev 8.11.04 新規作成  by 土井
'************************************************************************
	Dim xOnClk
	dim xButton
	
	select case apstrMenuCd 
	case "ログアウト" 
		xOnClk = "frmTop.submit();"
	case "パスワード変更"
		xOnClk = "asjSubWinOpenPw(2);"
	case "会員登録"
		xOnClk = "frmUser.submit();"
	case "企業選択"
		xOnClk = "asjSubWinOpenKg(1);"
	case else
		xOnClk = "asMenuBtnClk('" & apstrTitle & "'," & apstrMenuCd & ");"
		xButton="btnMenu" & apstrMenuCd
	end select
%>
	<a onMouseOver="window.status='<%=apstrTitle%>';return true">
		<input type="button" style="width:150px;height:30px;background-color:tomato;color:white;font-size:10pt;font-weight:bold;" 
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
'*  更新履歴　: 2008/11/04 Rev 8.11.04 新規作成  by 土井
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
<body bgcolor="white" >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="150px">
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
