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
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 発注分類マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*  　　　　　　　: Rev 11.7.20 Session("wk_ComType")型違いによるバグ修正 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<script language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
<%
	
	Dim agstrButtonNM			'フォームボタン名(value)
	
	Dim aglngKigyoCd			'企業CD
	Dim agintTenpoKbn			'店舗区分	2001/04/27 Otani Add
	'*** 2001/11/14 Add start takamatsu ***
	Dim agintJyokenKbn			'検索条件	
	Dim aghidKigyoCd            '企業CD
	Dim agintComType            '利用者区分
	'*** 2001/11/14 Add end takamatsu ***
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'企業CD
	aglngKigyoCd = Session("wk_ComCD")

	'店舗区分
	agintTenpoKbn = Request("hidTenpoKbn")		
	
	'*** 2001/11/14 Add start takamatsu ***
	'検索条件
	agintJyokenKbn = Request("hidJyokenKbn")
	
	'企業CD
	aghidKigyoCd = Request("hidKigyoCd")	
	
	'自店舗CD
	agintComType = Cstr(Session("wk_ComType"))
	'*** 2001/11/14 Add end takamatsu ***	
	
	Select case Request("hidPhase")
	case 7
	'削除
		'データチェック
		if not afDelChk then exit sub
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color=red>以下の内容を削除しますか？</font></center>
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn%>">	
		<%
		agstrButtonNM = "削除"
		call asEditHTML
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color=red>以下の内容を登録しますか？</font></center>
		<input type="hidden" name="hidPhase" value="3">
		<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn%>">	
		<%
		agstrButtonNM = "登録"
		call asEditHTML
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
		<p><center><font color=red>以下の内容で更新しますか？</font></center>
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="hidJyokenKbn" value="<%=agintJyokenKbn%>">	
		<%
		agstrButtonNM = "更新"
		call asEditHTML
	End select
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 002
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	
	'HTML作成
	%>
	<table width="300px" align="center" border="1" cellspacing="0" cellpadding="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<%if Cstr(agintComType) = CON_SIIRE then '【仕入先】%>
	  <tr>
		<td width="100px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>企業コード</font></td>
		<td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidKigyoCd") %></label>  
			<input type="hidden" name="hidKigyoCd" value="<% = Request("hidKigyoCd") %>">
		</td>
	  </tr>
	  <tr>
		<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>企業名称</font></td>    
	    <td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidKigyoNm") %></label>  
			<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>"></td></tr>
	<%end if%>
	<%if (agintTenpoKbn = "1") or (agintJyokenKbn = "1") then  '【本部・業態】 %>
	  <tr>
		<%if agintJyokenKbn = 1 then '【業態】 %>
			<td width="100px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>業態コード</font></td>
		<%else '【店舗】 %>
			<td width="100px" bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>店舗コード</font></td>
		<%end if%>
		<td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidTenpoCd") %></label>  
			<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
			<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		</td>
	  </tr>
	  <tr>
		<%if agintJyokenKbn = 1 then '【業態】 %>
			<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>業態名称</font></td>    
		<%else '【店舗】 %>
			<td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>店舗名称</font></td>    
		<%end if%>
	    <td nowrap height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("hidTenpoNm") %></label>  
			<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>"></td></tr>
	<%else '【店舗】 %>
			<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
			<input type="hidden" name="hidTenpoNm" value="<% = Request("hidTenpoNm") %>">
			<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">

	<%end if %>

	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>発注分類コード</font></td>
	    <td nowrap width="200px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtHattyuBunruiCd") %></label>
			<input type="hidden" name=hidHattyuBunruiCd value="<% = Request("txtHattyuBunruiCd") %>"></td></tr>
	  <tr>
	    <td bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>発注分類名称</font></td>
	    <td nowrap width="200px" height="27px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<label><% = Request("txtHattyuBunruiNm") %></label>
			<input type="hidden" name=hidHattyuBunruiNm value="<% = Request("txtHattyuBunruiNm") %>"></td></tr>
	</table>       
	<p>
	<table align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	  <td align=center>
		<input type="button" value="<% = agstrButtonNM %>" style="HEIGHT: 25px; WIDTH: 110px"
			onclick= "frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
	  <td align=center>
		<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td>
	</table>
	</form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 002
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	
	afTourokuChk = true
	
	call cfConnectDatabase
	
	'*** 2001/11/14 update start takamatsu ***
	if Cstr(agintComType) = CON_SIIRE then '【仕入先】
		aglngKigyoCd = aghidKigyoCd
	end if
	
	if agintJyokenKbn = 1 then '【業態】 
		'データ重複チェック
		xStr ="Select 発注分類CD from M_業態発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & Request("hidTenpoCd") & " and 発注分類CD = " & Request("txtHattyuBunruiCd")
	else '【店舗】 
		'データ重複チェック
		xStr ="Select 発注分類CD from M_発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & Request("hidTenpoCd") & " and 発注分類CD = " & Request("txtHattyuBunruiCd")
	end if
	'*** 2001/11/14 update end takamatsu ***
	
	objRS.Open xStr,objConn
	
	if objRS.EOF = false then
		afTourokuChk = false
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<center><font color=red><strong>発注分類コード「<% = Request("txtHattyuBunruiCd") %>」はすでに登録済みです</strong></font>
		<p>
		<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmJuhuku">
			<input type="hidden" name="hidPhase" value="3">
			<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
			<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
			<input type="hidden" name="hidJyokenKbn" value="<% = agintJyokenKbn %>">
			<input type="hidden" name="hidKigyoCd" value="<% = Request("hidKigyoCd") %>">
			<input type="hidden" name="hidHattyuBunruiCd" value="<% = Request("txtHattyuBunruiCd") %>">
			<input type="hidden" name="hidHattyuBunruiNm" value="<% = Request("txtHattyuBunruiNm") %>">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="subBack">
		</form>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
	
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 002
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************

	afKoushinChk = true
	
	call cfConnectDatabase
	
	'*** 2001/11/14 update start takamatsu ***
	if Cstr(agintComType) = CON_SIIRE then '【仕入先】
		aglngKigyoCd = aghidKigyoCd
	end if
	
	if agintJyokenKbn = 1 then '【業態】 
		'データ削除チェック
		xStr ="Select 発注分類CD from M_業態発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & Request("hidTenpoCd") & " and 発注分類CD = " & Request("txtHattyuBunruiCd")
	else '【店舗】 
		'データ削除チェック
		xStr ="Select 発注分類CD from M_発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & Request("hidTenpoCd") & " and 発注分類CD = " & Request("txtHattyuBunruiCd")
	end if
	'*** 2001/11/14 update end takamatsu ***

	objRS.Open xStr,objConn
	
	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<center><font color=red><strong>発注分類コード「<% = Request("txtHattyuBunruiCd") %>」は、ユーザにより<br>
		すでにデータが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
	
end function
%>

<%
function afDelChk()
'************************************************************************
'*  関数名　　: Sub afDelChk() 
'*  版数　　　: 002
'*  機能概要　: データ削除時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************

	afDelChk = true
	
	call cfConnectDatabase
	
	'*** 2001/11/14 update start takamatsu ***
	if Cstr(agintComType) = CON_SIIRE then '【仕入先】
		aglngKigyoCd = aghidKigyoCd
	end if
	
	if agintJyokenKbn = 1 then '【業態】 
		'データ削除チェック
		xStr ="Select 発注分類CD from M_業態発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 業態CD = " & Request("hidTenpoCd") & " and 発注分類CD = " & Request("txtHattyuBunruiCd")
	else '【店舗】 
		'データ削除チェック
		xStr ="Select 発注分類CD from M_発注分類"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & Request("hidTenpoCd") & " and 発注分類CD = " & Request("txtHattyuBunruiCd")
	end if
	'*** 2001/11/14 update end takamatsu ***
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		afDelChk = false
		%>
		<body>
		<table border=0 cellspacing=0 cellpadding=0 align=center height=100% width=100%>
		<tr align=center><td nowrap align=center>
		<center><font color=red><strong>発注分類コード「<% = Request("txtHattyuBunruiCd") %>」は、ユーザにより<br>
		すでにデータが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
	
end function
%>
