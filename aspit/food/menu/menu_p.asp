<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<!--#INCLUDE FILE="javascript.asp"-->
<!--#INCLUDE FILE="../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : menu_p.asp
'*  版数　　　　　: 002
'*  機能概要　　　: コマンド画面を表示
'*  備考　　　　　: PocketFoods様専用メニュー画面
'*  更新履歴　　  : 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
%>

<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
<base target="_top">
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var subWin;
//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
//-->
</script>
<script language="JavaScript1.2" fptype="dynamicanimation" src="../common/animate.js">
</script>
<%
	Dim agstrMenuTitle()
	Dim agstrTitle()
	Dim agMenuId
	Dim agMenuNm
	
	call Main
%>

<%
Sub Main()

	agMenuId=Request("hidMenuId")
	agMenuNm=Request("hidMenuNm")
	Session("sesMenuCd")=Request("hidMenuId")
		 
	if Not(afGetMenuTitle()) then
		exit sub
	end if
	
	call asArraySet
	call asEditHTML
	
end Sub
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

	afGetMenuTitle = false		'戻値初期化
	
	xSql = "SELECT M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾒﾆｭｰ定義.表示順位,M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.LinkURL,M_ﾒﾆｭｰ定義.ｺﾒﾝﾄ,M_ﾒﾆｭｰ定義.GPID"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.ｻﾌﾞｸﾞﾙｰﾌﾟ名称,M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	'FROM
	xSql = xSql & " FROM M_ﾒﾆｭｰ定義" 
	'JOIN
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_未使用PGﾒﾆｭｰ" 
	xSql = xSql & "            WHERE 企業CD=" & Session("ComCd") 
	xSql = xSql & "            AND ﾕｰｻﾞID='" & Session("LogonID") & "') WK_未使用ﾒﾆｭｰ"
	xSql = xSql & " ON M_ﾒﾆｭｰ定義.GPID=WK_未使用ﾒﾆｭｰ.GPID" 
	xSql = xSql & " AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=WK_未使用ﾒﾆｭｰ.ﾒﾆｭｰID" 
	xSql = xSql & " AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID=WK_未使用ﾒﾆｭｰ.ｻﾌﾞﾒﾆｭｰID" 
	xSql = xSql & " AND M_ﾒﾆｭｰ定義.LinkURL=WK_未使用ﾒﾆｭｰ.LinkURL"
	'WHERE
	xSql = xSql & " WHERE M_ﾒﾆｭｰ定義.GPID = " & Session("WK_ComType")
	xSql = xSql & " AND WK_未使用ﾒﾆｭｰ.ﾒﾆｭｰID Is Null " 
	xSql = xSql & " AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID = " & agMenuId
	'ORDER BY
	xSql = xSql & " ORDER BY M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾒﾆｭｰ定義.表示順位" 
	
	xResult = cfMkArraySearchData(xSql,xTemp,agstrTitle,true)
	
	select case xResult 
	case SQL_DATA_NONE
		call asDisplayMsg(0)
		exit function
	case SQL_NG
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afGetMenuTitle(menu_p.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		exit function
	end select
	
	afGetMenuTitle = True		'戻値設定
	
end function
%>
<%
sub asArraySet()
'************************************************************************
'*  関数名　　: asArraySet() 
'*  版数　　　: 001
'*  機能概要　: メニュー作成用テーブル作成
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
Dim xIdx			'ｶｳﾝﾀ
Dim xIdx2			'ｶｳﾝﾀ
Dim xMenuIdx		'ｶｳﾝﾀ
Dim apMenuID		'控ﾒﾆｭｰID
Dim apSubMenuID		'控subﾒﾆｭｰID
Dim apID			'控ID

	'変数初期化
	apMenuID=0
	apSubMenuID=0
	xIdx2=0
	
	'メニュー作成用テーブル作成
	for xIdx=0 to ubound(agstrTitle,2)
		redim preserve agstrMenuTitle(5,xIdx2)
		'ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰIDでｷｰﾌﾞﾚｲｸ
		if ccur(apSubMenuID)<>ccur(agstrTitle(0,xIdx)) or ccur(apMenuID)<>ccur(agstrTitle(7,xIdx)) then
			'列が3列以下の場合は列を追加(4列)
			Do until (xIdx2) Mod 4 = 0 or xIdx = 0
				agstrMenuTitle(0,xIdx2)=apID
				xIdx2=xIdx2+1
				redim preserve agstrMenuTitle(5,xIdx2)
			Loop
			'ｻﾌﾞﾒﾆｭｰ単位の表示順初期化
			xMenuIdx=1
		end if
		'表示順のチェック
		Do until int(ccur(xMenuIdx-1)/4)=int((ccur(agstrTitle(1,xIdx))-1)/4)
			'表示順が一致しない場合は空白テーブル追加
			agstrMenuTitle(0,xIdx2)=apID
			xIdx2=xIdx2+1
			xMenuIdx=xMenuIdx+1
			redim preserve agstrMenuTitle(5,xIdx2)
		Loop
		'表示順が一致した場合はﾃｰﾌﾞﾙにデータｾｯﾄ
		agstrMenuTitle(0,xIdx2)=right("00" & agstrTitle(7,xIdx),3) & right("0" & agstrTitle(0,xIdx),2)	'位置ID
		agstrMenuTitle(1,xIdx2)=agstrTitle(2,xIdx)		'ﾀｲﾄﾙ
		agstrMenuTitle(2,xIdx2)=agstrTitle(3,xIdx)		'ＵＲＬ
		agstrMenuTitle(3,xIdx2)=agstrTitle(4,xIdx)		'ｺﾒﾝﾄ
		agstrMenuTitle(4,xIdx2)=agstrTitle(6,xIdx)		'ｻﾌﾞﾒﾆｭｰ名称
		agstrMenuTitle(5,xIdx2)=agstrTitle(5,xIdx)		'ASPIT･仕入先･店舗･本部区分
		
		apID=agstrMenuTitle(0,xIdx2)
		apSubMenuID = agstrTitle(0,xIdx)
		apMenuID = agstrTitle(7,xIdx)
		xMenuIdx=xMenuIdx+1
		xIdx2=xIdx2+1
	next
	
	'最終行処理
	Do until (xIdx2) Mod 4 = 0 or xIdx = 0
		redim preserve agstrMenuTitle(5,xIdx2)
		agstrMenuTitle(0,xIdx2)=apID
		xIdx2=xIdx2+1
	Loop
	
end sub
%>
<% 
sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭 
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xIdx2		'ｶｳﾝﾀ
Dim xMenuIdx	'ｶｳﾝﾀ
Dim apMenuID	'控ﾒﾆｭｰID

%>
<body onunload="asWindowClose();" bgcolor=PaleGoldenrod >

<!--ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称-->
	<table width="100%" height="8" bgcolor=PaleGoldenrod>
		<tr bgcolor=red nowrap>
		    <td width="100%" colspan=5>
				<b><font color=white>&nbsp;<%=agMenuNm%></font></b>
			</td>
		</tr>
	</table>
	
<%
	apMenuID=0
	For xIdx=0 to ubound(agstrMenuTitle,2)
		if ccur(apMenuID)<>ccur(agstrMenuTitle(0,xIdx)) then
			if xIdx<>0 then
			%></tr><%
			end if
%>
<!--ｻﾌﾞｸﾞﾙｰﾌﾟ名称-->
	<table width="100%" height="8" bgcolor=PaleGoldenrod border="0">
	<tr bgcolor=Green nowrap>
	    <td width="100%" colspan=5>
			<a name=<%=agstrMenuTitle(0,xIdx)%>></a>
			<b><font color=white>&nbsp;&nbsp;&nbsp;&nbsp;<%=agstrMenuTitle(4,xIdx)%></font></b>
		</td>
	</tr>
	
<!--ﾒﾆｭｰ-->
	<tr bgcolor="" nowrap>
<%
			apMenuID = agstrMenuTitle(0,xIdx)
			xIdx2=1
		end if
		if xIdx2=1 and xIdx <> 0 then
%>	
	</tr>
	<tr nowrap><%
		end if
		if xIdx2=1 then
%>		<td width="4%"></td><%
		end if
%>
		<td width="22%" height="30px" >
		<table width="100%" bgcolor=PaleGoldenrod >
		<tr><td>
		<% if agstrMenuTitle(2,xIdx) <> "" then %>
			<a onMouseOver="window.status='<%=agstrMenuTitle(3,xIdx)%>';return true">
			<input type="button" style="width:100%;height:24px;" bgcolor=Silver 
				onclick=asjGotoPrg("<%=agstrMenuTitle(2,xIdx)%>")
				value="<%=agstrMenuTitle(1,xIdx)%>">
			</a>
		<%end if%>
		</td></tr>
		</table>
		</td>
<%
		xIdx2=xIdx2+1
		if xIdx2>4 then	xIdx2=1
	next
%>
	</tr></table>
	<form name="frmMenu" action="" method="post" target="_parent">
	<form name="frmMaster" action="" method="post" target="_parent"></form>
	
</body>
</html>

<script language="JavaScript">
<!--
//ﾒﾆｭｰボタン押下時
	function asjGotoPrg(xAction){
		frmMenu.action = xAction
		frmMenu.submit();
	}
-->
</script>
<%
end sub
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
		apstrMsg = "表示できるメニューがありません(管理者に問い合わせてください)"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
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





