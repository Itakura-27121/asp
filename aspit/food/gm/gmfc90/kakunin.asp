<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾒﾆｭｰ分類マスタのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　	 : 2006/06/27 Ver 001 版数を001とする  by T.Tanaka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngMenuBunruiKubn	 'ﾒﾆｭｰ分類区分
	Dim aglngMenuBunruiCd    'ﾒﾆｭｰ分類CD
	Dim aglngMenuBunruiNm    'ﾒﾆｭｰ分類名称

	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngMenuBunruiKubn = Request("hidMenuBunruiKubn")		'ﾒﾆｭｰ分類区分
	aglngMenuBunruiCd = Request("hidMenuBunruiCd")			'ﾒﾆｭｰ分類CD
	aglngMenuBunruiNm = Request("hidMenuBunruiNm")			'ﾒﾆｭｰ分類名称
	
	Select case Request("hidPhase")
	case 7
	'削除		
		'データチェック
		if not afDeleteChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を削除しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "削除"
		call asEdithtml
	case 8
	'登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容を登録しますか？</font></center>
					<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonname = "登録"
		call asEdithtml
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red">以下の内容で更新しますか？</font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonname = "更新"
		call asEdithtml
	End select
End sub
%>

<%
function afDeleteChk()
'************************************************************************
'*  関数名　　: Sub afDeleteChk() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: True, False
'*  備考　　　:
'*  更新履歴　: 2006/06/29 Ver 001 版数を001とする  by T.Tanaka
'************************************************************************


	'データベース接続
	call cfConnectDatabase
	
	afDeleteChk = false
	
	'データ削除チェック
	xStr =" SELECT 企業CD, ﾒﾆｭｰ分類区分, ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類選択" 
	xStr = xStr & " WHERE 企業CD = " & Session("WK_ComCD")
	xStr = xStr & " AND ﾒﾆｭｰ分類区分 = " & aglngMenuBunruiKubn
	xStr = xStr & " AND ﾒﾆｭｰ分類CD = " & aglngMenuBunruiCd
	
	objRS.Open xStr,objConn
	
	if not(objRS.EOF) then
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>メニュー分類区分<% = aglngMenuBunruiKubn  %>、メニュー分類CD「<% = aglngMenuBunruiCd  %>」は、<br>
				M_ﾒﾆｭｰ分類選択に登録されています。</strong></font>	</center></td></tr>
			</table>
			</body>
		</html>
		<%
	'データベース接続解除
	call cfCloseDatabase
	exit function
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
	afDeleteChk = true	
end function
%>


<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

	'HTML作成
	%>
	<table WIDTH="360px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">

	<tr>
	    <td width="115px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分類区分</font></td>
	    <td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label>メニュー分類<% = aglngMenuBunruiKubn  %></label>
			<input type="hidden" name="hidMenuBunruiKubn" value="<% = aglngMenuBunruiKubn  %>"></td></tr>
	<tr>
	    <td width="115px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メニュー分類CD</font></td>
	    <td noWrap height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngMenuBunruiCd  %></label>
			<input type="hidden" name="hidMenuBunruiCd" value="<% = aglngMenuBunruiCd  %>"></td></tr>
	<tr>
	    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メニュー分類名称</font></td>
	    <td noWrap width="245px" height="27px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngMenuBunruiNm  %></label>
			<input type="hidden" name="hidMenuBunruiNm" value="<% = aglngMenuBunruiNm  %>"></td></tr>
	</table>
	<p>
	<table align="center" border="0" cellPadding="1" cellSpacing="1" width="340px">
	<tr>
		<td align="center">
			<input type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="button1"></td>
		<td align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="button2"></td>
	</table></form></td></tr>
	</table>
	</body>
	</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰ分類CD FROM M_ﾒﾆｭｰ分類" 
	xStr = xStr & " WHERE 企業CD = " & Session("WK_ComCD")
	xStr = xStr & " AND ﾒﾆｭｰ分類CD = " & aglngMenuBunruiCd
	xStr = xStr & " AND ﾒﾆｭｰ分類区分 = " & aglngMenuBunruiKubn

	objRS.Open xStr,objConn
	if objRS.EOF=false then
		afTourokuChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
			<center><font color="red"><strong>メニュー分類<% = aglngMenuBunruiKubn %>、メニュー分類CD「<% = aglngMenuBunruiCd %>」はすでに登録済みです</strong></font>
			<p>
			<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidMenuBunruiCd" value="<% = aglngMenuBunruiCd %>">
				<input type="hidden" name="hidMenuBunruiNm" value="<% = aglngMenuBunruiNm %>">
				<input type="hidden" name="hidMenuBunruiKubn" value="<% = aglngMenuBunruiKubn %>">				
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
		</body>
		</html>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

	afKoushinChk = true

	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select ﾒﾆｭｰ分類CD from M_ﾒﾆｭｰ分類" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and ﾒﾆｭｰ分類CD = " & aglngMenuBunruiCd
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>メニュー分類<% = aglngMenuBunruiKubn  %>、メニュー分類CD「<% = aglngMenuBunruiCd  %>」は、<br>
				ユーザにより既にデータが削除されています</strong></font>	</center></td></tr>
			</table>
			</body>
		</html>
		<%
	end if
	
	'データベース接続解除
	call cfCloseDatabase
end function
%>

