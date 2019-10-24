<%@ Language=VBScript %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2008/05/09 Rev 001 新規作成  by tamura 
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
%>
<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>メニュー</title>
<%
	if Trim(Session("KaizoudoFlg"))="0" then
%>
	<link rel="StyleSheet" type="text/css" href="<%=PDA_MENU_S_STYLESHEET%>">
<%
	else
%>
	<link rel="StyleSheet" type="text/css" href="<%=PDA_MENU_B_STYLESHEET%>">
<%
	end if
%>
<base target="_top">
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%	
	Dim agstrMenuTitle()
	Dim agstrTitle()

	Application("Food_To_Portal") = "../" & Application("Portal")

	call Main

Sub Main()

	'セッションの値設定
	call cfSessionSetM
	
	'セッションチェック
	if (Session("ComType")="") then
		Response.Redirect ("../common/errorselect.asp?errorCd=1")
		exit sub
	end if	
		
    '-----------------------------------------------
    ' セッションのワーク値セット
    '-----------------------------------------------
    Dim xBackup_WK_ComType
    Dim xBackup_WK_ComCD
    Dim xBackup_WK_ComName
    Dim xBackup_WK_BrcCD
    Dim xBackup_WK_BrcName
    xBackup_WK_ComType  = Trim(cfTryCStr(Session("WK_ComType")))
    xBackup_WK_ComCD    = Trim(cfTryCStr(Session("WK_ComCD")))
    xBackup_WK_ComName  = Trim(cfTryCStr(Session("WK_ComName")))
    xBackup_WK_BrcCD    = Trim(cfTryCStr(Session("WK_BrcCD")))
    xBackup_WK_BrcName  = Trim(cfTryCStr(Session("WK_BrcName")))
    Session("WK_ComType") = Session("ComType")
    Session("WK_ComCD")   = Session("ComCD")
    Session("WK_ComName") = Session("ComName")
    Session("WK_BrcCD")   = Session("BrcCD")
    Session("WK_BrcName") = Session("BrcName")
    'ログオン情報テーブルのセッション値を更新
    If xBackup_WK_ComType  <> Trim(cfTryCStr(Session("WK_ComType"))) Or _
        xBackup_WK_ComCD   <> Trim(cfTryCStr(Session("WK_ComCD"))) Or _
        xBackup_WK_ComName <> Trim(cfTryCStr(Session("WK_ComName"))) Or _
        xBackup_WK_BrcCD   <> Trim(cfTryCStr(Session("WK_BrcCD"))) Or _
        xBackup_WK_BrcName <> Trim(cfTryCStr(Session("WK_BrcName"))) Then
        If Not cfUpdateSessionValues(Nothing) Then
            Response.Redirect (LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=0")
            Exit Sub
        End If
    End If
    
	'ﾒﾆｭｰ定義ﾃﾞｰﾀの取得
	if Not(afGetMenuTitle()) then
		exit sub
	end if
	
	'メニュー作成用テーブル作成
	call asArraySet
	
	'HTML作成
	call asEditHtml
	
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
'*  更新履歴　: 2008/05/09 Rev 8.5.9 新規作成  by tamura
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp

	afGetMenuTitle = false		'戻値初期化
	
	xSql = "select M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾒﾆｭｰ定義.表示順位,M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.LinkURL,M_ﾒﾆｭｰ定義.ｺﾒﾝﾄ,M_ﾒﾆｭｰ定義.GPID"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.ｻﾌﾞｸﾞﾙｰﾌﾟ名称,M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	xSql = xSql & ",isnull(M_ﾒﾆｭｰ表示順.ﾒﾆｭｰ番号,99999)as 表示順_ﾒﾆｭｰ番号 "
	'FROM
	xSql = xSql & " from M_PDAﾒﾆｭｰ管理" 
	'JOIN
	xSql = xSql & " left join M_ﾒﾆｭｰ定義 "
	xSql = xSql & " on M_PDAﾒﾆｭｰ管理.ﾒﾆｭｰ番号= M_ﾒﾆｭｰ定義.ﾒﾆｭｰID " 
	xSql = xSql & " left join M_ﾒﾆｭｰ表示順 " 
	xSql = xSql & " on M_PDAﾒﾆｭｰ管理.企業CD = M_ﾒﾆｭｰ表示順.企業CD "
	xSql = xSql & " and M_PDAﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ表示順.ﾒﾆｭｰ番号 "
	'WHERE
	xSql = xSql & " WHERE M_ﾒﾆｭｰ定義.GPID = " & Session("WK_ComType")
	xSql = xSql & " AND M_PDAﾒﾆｭｰ管理.企業CD = " & Session("WK_ComCD") 
	xSql = xSql & " AND M_PDAﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
	'ORDER BY
	xSql = xSql & " ORDER BY 表示順_ﾒﾆｭｰ番号,M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾒﾆｭｰ定義.表示順位" 
	
	xResult = cfMkArraySearchData(xSql,xTemp,agstrTitle,true)
	
	select case xResult 
	case SQL_DATA_NONE
		call asDisplayMsg(0)
		exit function
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetMenuTitle(menu_p.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		call asDisplayMsg(99)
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
'*  更新履歴　: 2008/05/09 Rev 8.5.9 新規作成  by tamura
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
			'列が1列の場合は列を追加(2列)
			Do until (xIdx2) Mod 2 = 0 or xIdx = 0
				agstrMenuTitle(0,xIdx2)=apID
				xIdx2=xIdx2+1
				redim preserve agstrMenuTitle(5,xIdx2)
			Loop
			'ｻﾌﾞﾒﾆｭｰ単位の表示順初期化
			xMenuIdx=1
		end if
		'ﾎﾞﾀﾝ内のﾀｲﾄﾙで8文字以上の場合改行コードを挿入
		agstrMenuTitle(0,xIdx2)=right("00" & agstrTitle(7,xIdx),3) & right("0" & agstrTitle(0,xIdx),2)	'位置ID
		if len(agstrTitle(2,xIdx))>7 then
			agstrTitle(2,xIdx)=left(agstrTitle(2,xIdx),7) & "&#13;" & mid(agstrTitle(2,xIdx),8)
		end if
		'表示順が一致した場合はﾃｰﾌﾞﾙにデータｾｯﾄ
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
	Do until (xIdx2) Mod 2 = 0 or xIdx = 0
		redim preserve agstrMenuTitle(5,xIdx2)
		agstrMenuTitle(0,xIdx2)=apID
		xIdx2=xIdx2+1
	Loop
	
end sub
%>
	
<%	
sub asEditHtml
'************************************************************************
'*  関数名　	  : asEditHtml
'*  版数　　　　　: 001
'*  機能概要　　　: HTML作成
'*  備考　　　　　: 
'************************************************************************

'ヘッダー表示
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" valign="top" width="100%">
		<tr>
			<td width="100%">
				<font color="blue"><strong>ようこそ</strong></font>&nbsp;
				<font color="red"><strong><%=Session("ComName")%></strong></font>&nbsp;
				<font color="red"><strong><%=Session("BrcName")%></strong></font>&nbsp;
				<font color="blue"><strong>さん</strong></font>
			</td>
		</tr>
	</table>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" width="100%">
		<tr>	
			<td align="right" valign="top">
				<input type="button" name="btnLogoff" value="ログオフ" class="Logoff_Btn" onclick="frmtop.submit();">
			</td>
			<form name="frmtop" action="<%=Application("portal")%>" target="_top">
			</form>			
		</tr>
		<tr height="5px"><td></td></tr>
	</table>
<%

'ﾒﾆｭｰ表示
	apMenuID=0
	For xIdx=0 to ubound(agstrMenuTitle,2)
		if ccur(apMenuID)<>ccur(agstrMenuTitle(0,xIdx)) then
			if xIdx<>0 then
			%></tr><%
			end if
%>
<!--ｻﾌﾞｸﾞﾙｰﾌﾟ名称-->
	<table width="100%" height="8"  BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr valign="middle" bgcolor=blue nowrap>
	    <td class="MenuTitle" width="100%" colspan=5>
			<a name=<%=agstrMenuTitle(0,xIdx)%>></a>
			&nbsp;<%=agstrMenuTitle(4,xIdx)%>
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
%>		<td width="3%"></td><%
		end if
%>
		<td width="*" height="35px" >
		<table width="100%">
		<tr><td>
		<% if agstrMenuTitle(2,xIdx) <> "" then %>			
			<a onMouseOver="window.status='<%=agstrMenuTitle(3,xIdx)%>';return true">
				<input type="button" Class="Btn" onclick="asjGotoPrg('<%=agstrMenuTitle(2,xIdx)%>')"
				value="<%=agstrMenuTitle(1,xIdx)%>" id=button1 name=button1>
			</a>
		<% else	%>
			<div style="width:100px;"></div>
		<%end if%>
		</td></tr>
		</table>
		</td>
<%
		xIdx2=xIdx2+1
		if xIdx2>2 then	xIdx2=1
	next
%>
	</tr></table>
	<form name="frmMenu" action="" method="post" target="_parent"></form>
	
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
	
	
	
</body>
</html>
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
'*  更新履歴　: 2008/05/09 Rev 8.5.9 新規作成  by oba
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "表示できるメニューがありません<br>(管理者に問い合わせてください)"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<body bgcolor=Gainsboro >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center></td></tr>
	<tr align="center">		
		<td>
			<input type="button" name="btnLogoff" value="topに戻る" class="Logoff_Btn" onclick="frmtop.submit();">
		</td></tr>
		<form name="frmtop" action="<%=Application("portal")%>" target="_top">
		</form>	
	</table>
</body>
	
</html>
<% 

End sub
%>
