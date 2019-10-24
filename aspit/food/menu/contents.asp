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
'*  ファイル名  : contents.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/29 Ver 001 初期登録  by sidou 
'*              : 2001/04/17 Ver 003 METAﾀｸﾞ追加　by 林田
'*              : 2001/09/11 Ver 004 全面改訂  by 山村
'*              : 2009/04/06 Rev 9.4.6 メーカー対応  by 土井
'*              : 2009/09/09 Rev 9.9.9 ポータル再作成  by 大庭
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
%>
<html>
<head>
<title>無題ドキュメント</title>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<base target="main">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>

<script language="JavaScript" fptype="dynamicanimation">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<script language="JavaScript1.2" fptype="dynamicanimation" src="../common/animate.js">
</script>


<%

Dim agstrTitle()		'画面表示ﾃﾞｰﾀ取得用
Dim agMenuId
Dim agPortalUseKbn		'ADD Rev 9.4.6 ﾎﾟｰﾀﾙ使用区分
Dim xSql

	if Request("MenuId")="" and Session("MenuId")<>"" then
		if Session("MenuId")="0" then
			agMenuId=""
		else
			agMenuId=Session("MenuId")
		end if
	else
		if Request("MenuId")="0" then
			agMenuId=""
		else
			agMenuId=Request("MenuId")
		end if
		Session("MenuId")=Request("MenuId")
		Call csUpdateSessionMenuId()
	end if

	agPortalUseKbn = 0
	xSql = "SELECT ﾎﾟｰﾀﾙ使用ﾌﾗｸﾞ FROM M_利用者区分 "
	xSql = xSql & "WHERE 利用者区分 = " & Session("ComType")
	call cfGetSearchData(xSql, agPortalUseKbn, true)
	
	call Main()
	
sub Main()
Dim xIdx

%>
<body background="../images/honbu_wall.gif">
	<table width="100%" height="100%" background="../images/honbu_wall.gif">
	<tr height="90%" valign="top">
		<td>
<%
	if (afGetMenuTitle()) then
		%><table width="100%"><%
		For xIdx=0 to ubound(agstrTitle,2)
		%><tr>
			<td width="100%" valign="top" align="center"><%		
			Call asMakeMenu(agstrTitle(2,xIdx),"menu.asp?hidDispType=" & Request("hidDispType") & "&MenuId=" & agMenuId & "#" & right("00" & agstrTitle(1,xIdx),3) & right("0" & agstrTitle(0,xIdx),2)) 
		%></td></tr><%
		next
		%></table><%	
	end if
%>
	</td></tr>
	<tr height="10%" valign="bottom">
		<td valign="bottom">
		<table width="100%">
		<tr>
			<td width="100%" valign="bottom" align="center">
<%
		if cstr(Session("ComType")) = CON_ASPIT and cstr(Session("WK_ComType")) <> CON_ASPIT Then
			Session("hidType")=Session("WK_ComType")
%>		
		<tr>
			<td width="100%" valign="top" align="center">
<%
		if Request.QueryString("hidDisptype")="9" then
			Call asMakeMenu("ﾒﾆｭｰ絞込表示","default.asp?hidMenuType=" & Session("WK_ComType") & " target=_top")
		else
			Call asMakeMenu("全ﾒﾆｭｰ表示","default.asp?hidMenuType=" & Session("WK_ComType") & "&hidDispType=9 target=_top")
		end if
%> 
		</td></tr>
		<tr>
			<td width="100%" valign="top" align="center">
<%
			Call asMakeMenu("ＡＳＰＩＴ","default.asp?hidMenuType=" & CON_ASPIT & " target=_top")
		end if
%> 
		</td></tr>
		<tr>
			<td width="100%" valign="top" align="center">
<%		
		'利用者区分=ﾒｰｶｰ かつ ﾎﾟｰﾀﾙ使用ﾌﾗｸﾞ=0 の場合、ログオフボタンを表示
		if cint(agPortalUseKbn)=0 and cint(Session("ComType"))=cint(CON_MAKERKBN) then
			Call asMakeMenu("ログオフ","../../portal/login.asp target=_top")		
		else
			Call asMakeMenu("トップメニュー",Application("Portal") & " target=_top")
		end if
%>
			</td></tr>
		</table></td></tr>
	</table>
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
'*  更新履歴　: 2001/09/11 Ver 001 版数を001とする  by yamamura 
'*          　: 2009/01/29 Rev 9.1.16 FDB対応  by M.Iiduka
'*  　　　　　: 2009/09/09 Rev 9.9.9 ポータル再作成  by 大庭
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xTempAry()	'Temp
Dim xFlg

	afGetMenuTitle = false	'戻値初期化

	if agMenuId <> "MyMenu" then
	
		xFlg=1
		if cstr(Session("ComType"))=cstr(CON_ASPIT) then
			xSql = " SELECT * FROM M_ユーザ WHERE 企業CD=" & Session("WK_ComCd") & " AND 店舗CD=" & Session("WK_BrcCd") 
			xResult = cfMkArraySearchData(xSql,xTemp,xTempAry,true)
			if xResult<>SQL_SUCCESS then
				xFlg=0
			end if
		end if
	
		xSql = " SELECT M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,Min(ｻﾌﾞｸﾞﾙｰﾌﾟ名称),M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順 " 
		xSql = xSql & " FROM M_ﾒﾆｭｰ定義 " 
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_未使用PGﾒﾆｭｰ" 
		xSql = xSql & "            WHERE 企業CD=" & Session("ComCd") 
		xSql = xSql & "            AND ﾕｰｻﾞID='" & Session("LogonID") & "') WK_未使用ﾒﾆｭｰ"
		xSql = xSql & " ON M_ﾒﾆｭｰ定義.GPID=WK_未使用ﾒﾆｭｰ.GPID" 
		xSql = xSql & " AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=WK_未使用ﾒﾆｭｰ.ﾒﾆｭｰID" 
		xSql = xSql & " AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID=WK_未使用ﾒﾆｭｰ.ｻﾌﾞﾒﾆｭｰID" 
		xSql = xSql & " AND M_ﾒﾆｭｰ定義.LinkURL=WK_未使用ﾒﾆｭｰ.LinkURL" 
		xSql = xSql & " LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ "
		xSql = xSql & " ON M_ﾒﾆｭｰ定義.ﾒﾆｭｰID = M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 "
		xSql = xSql & " WHERE M_ﾒﾆｭｰ定義.GPID = " & Session("WK_ComType")
		xSql = xSql & " AND WK_未使用ﾒﾆｭｰ.ﾒﾆｭｰID Is Null " 
		if agMenuId <> "" then
			xSql = xSql & " AND  M_ﾒﾆｭｰ定義.ﾒﾆｭｰID = " & agMenuId
		end if
		if cstr(Session("WK_ComType"))<>cstr(CON_ASPIT) AND Request("hidDispType")<>"9" AND xFlg=1 then
			xSql = xSql & " AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID IN (SELECT ﾒﾆｭｰ番号 FROM M_ユーザ" 
			xSql = xSql & "				INNER JOIN M_ﾒﾆｭｰ管理" 
			xSql = xSql & "				ON M_ユーザ.企業CD=M_ﾒﾆｭｰ管理.企業CD" 
			xSql = xSql & "				AND M_ユーザ.ﾕｰｻﾞID=M_ﾒﾆｭｰ管理.ﾕｰｻﾞID" 
			xSql = xSql & "            WHERE M_ユーザ.企業CD=" & Session("WK_ComCd") 
			xSql = xSql & "            AND M_ユーザ.店舗CD=" & Session("WK_BrcCd") & ")"
		end if
		xSql = xSql & " AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.FDBﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"
		xSql = xSql & " GROUP BY M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順" 
		xSql = xSql & " ORDER BY M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順,M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID" 
	

		
	else
	
		xSql = " select distinct ｶﾃｺﾞﾘID,0,ｶﾃｺﾞﾘ名称,ｶﾃｺﾞﾘ表示順 "
		xSql = xSql & " from M_マイメニュー設定"
		xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ定義"
		xSql = xSql & "   ON  M_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID=M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ｻﾌﾞﾒﾆｭｰID=M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.LinkURL=M_ﾒﾆｭｰ定義.LinkURL"
		xSql = xSql & " LEFT JOIN ("
		xSql = xSql & " select * from M_未使用PGﾒﾆｭｰ where 企業CD=" & Session("ComCd") & " and ユーザID='" & Session("LogonID") & "') TMP"
		xSql = xSql & "   ON  M_ﾏｲﾒﾆｭｰ設定.企業CD=TMP.企業CD"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID=TMP.ﾕｰｻﾞID"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID=TMP.ﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ｻﾌﾞﾒﾆｭｰID=TMP.ｻﾌﾞﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.LinkURL=TMP.LinkURL"
		xSql = xSql & " where M_ﾏｲﾒﾆｭｰ設定.企業CD=" & Session("ComCd") 
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.GPID=" & Session("ComType")
		xSql = xSql & "   AND TMP.ﾒﾆｭｰID IS Null"
		if trim(session("ComType")) <> CON_ASPIT THEN
			xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID IN ("
			xSql = xSql & " 		select ﾒﾆｭｰ番号 from M_ユーザ  "
			xSql = xSql & " 		inner  join  M_ﾒﾆｭｰ管理"
			xSql = xSql & " 		  on  M_ユーザ.企業CD=M_ﾒﾆｭｰ管理.企業CD"
			xSql = xSql & " 		  AND M_ユーザ.ﾕｰｻﾞID=M_ﾒﾆｭｰ管理.ﾕｰｻﾞID"
			xSql = xSql & " 		where M_ユーザ.企業CD=" & Session("ComCd") & " AND M_ユーザ.店舗CD=" & Session("BrcCd") & ")"
		END IF
		xSql = xSql & " order by ｶﾃｺﾞﾘ表示順,ｶﾃｺﾞﾘID"
	
	
	end if
			
	xResult = cfMkArraySearchData(xSql,xTemp,agstrTitle,true)
	select case xResult
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetMenuTitle(contents.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		exit function
		
	case SQL_DATA_NONE
		exit function
	
	case SQL_SUCCESS 
	end select
	
	afGetMenuTitle = True	'戻値設定
	
end function
%>


<%
Sub asMakeDHTML()
%>
      <p dynamicanimation="fpAnimformatRolloverFP1" 
      fprolloverstyle="background-color: yellow; background-attachment: fixed; background-repeat: repeat; text-decoration: NONE" 
      onmouseover="rollIn(this)" onmouseout="rollOut(this)" language="Javascript1.2">
<%
End Sub
%>

<%
Sub asMakeMenu(ByVal apstrTitle,ByVal apstrLink)
%>
	<table width="100%" height="8" bgcolor=white BORDER="3" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=MediumBlue bordercolorlight=LightGreen>
	<tr> 
		<td bgcolor=white>
			<a href=<%=apstrLink%> onMouseOver="window.status='<%=apstrTitle%>';return true">
			<%Call asMakeDHTML %>
				<b><font color=DarkBlue>&nbsp;<%=apstrTitle%></font></b>
			</p></a></td></tr>
	</table>
<%
End Sub
%>