<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 管理区分マスタの明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngKanriKubunCd    '管理区分CD
	Dim agstrKanriKubunNm    '管理区分名称
	
	Dim agintPhase		'ﾌｪｰｽﾞ
	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngKanriKubunCd = Request("hidKanriKubunCd")    '管理区分CD
	agstrKanriKubunNm = Request("hidKanriKubunNm")    '管理区分名称

	'フェイズ設定
	agintPhase = Request("hidPhase")
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2
	'新規登録
		call asShinkiHTML
	Case 3
	'登録キャンセル時時表示
		call asShinkiHTML	
	Case 4
	'複写登録
		call asShinkiHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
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
//更新データチェック
function afChkKakunin()
{
	//管理区分名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidKanriKubunNm","管理区分名称" %>
	//管理区分名称文字数チェック
	<% csChkLength "document.frmKakunin.hidKanriKubunNm","50" %>
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//管理区分CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidKanriKubunCd","管理区分CD" %>
	//管理区分CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.hidKanriKubunCd" %>
	//管理区分CD数値チェック
	<% csIsCode "document.frmKakunin.hidKanriKubunCd" %>
	//管理区分名称ブランクチェック,管理区分名称文字数チェック
	if (afChkKakunin()==false){return false};
	return true;
}
//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="select 管理区分CD,管理区分名称 from M_管理区分" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 管理区分CD = " & aglngKanriKubunCd
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'データがすでに削除されている時の処理
	%>
		<html>
		<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
		</head>
	
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>管理区分CD「<% = aglngKanriKubunCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
	<%
	else
		agstrKanriKubunNm = objRS("管理区分名称")	'管理区分名称
		call asMeisaiHTML
	end if
	
	call cfCloseDatabase
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

Dim apstrEnable
	
	'HTML作成
	call asHTML_HEADDER
'2006/05/19 Ver 6.5.10 by T.Yoshimura----BEGIN
'	if cstr(Session("ComType"))=CON_ASPIT then
'		apstrEnable=""
'	else
'		apstrEnable="disabled"
'	end if
	apstrEnable=""
'2006/05/19 Ver 6.5.10 by T.Yoshimura----END
%>
	<body OnLoad="frmKakunin.hidKanriKubunNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="345px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">管理区分CD</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngKanriKubunCd %>
						<input type="hidden" name="hidKanriKubunCd" value="<% = aglngKanriKubunCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">管理区分名称</font></td>
					<td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKanriKubunNm" value="<% = agstrKanriKubunNm %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2" <%=apstrEnable%>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidKanriKubunCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="345px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">管理区分CD</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input maxlength="2" type="text" name="hidKanriKubunCd" style="HEIGHT: 22px; WIDTH: 50px;text-align:right" value="<% = aglngKanriKubunCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">管理区分名称</font></td>
					<td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidKanriKubunNm" value="<% = agstrKanriKubunNm %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkShinki()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
End sub
%>
<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
dim xTemp
	Dim apintRecCont	'更新レコード件数
on error resume next

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & Session("WK_ComCD") 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	xStr ="select 管理区分CD,管理区分名称,更新日付,ﾕｰｻﾞID from M_管理区分" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 管理区分CD = " & aglngKanriKubunCd
	objRS.Open xStr,objConn,3,3
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>管理区分CD「<% = aglngKanriKubunCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
'		objRS("管理区分名称") = agstrKanriKubunNm
'		objRS("更新日付") = cfSetdatetime()
'		objRS("ﾕｰｻﾞID") = Session("LogonID")
'		objRS.Update 
		xStr = "UPDATE M_管理区分 SET "
		xStr = xStr & "管理区分名称 = '" & agstrKanriKubunNm & "',"
		xStr = xStr & "ユーザID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 管理区分CD = " & aglngKanriKubunCd

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
	
	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
dim xTemp
dim xChkResult
	Dim apintRecCont	'更新レコード件数

on error resume next
	
	'従業員マスタ内データ存在チェック
	xStr ="select COUNT(管理区分) from M_社員 where 企業CD = " & Session("WK_ComCD") & " and 管理区分 = " & aglngKanriKubunCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	if xTemp > 0 then
		' 使用中の管理区分CD
		%>
			<html>
			<head>
			<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
			<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
			<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
			</head>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>管理区分CD「<% = aglngKanriKubunCd %>」は、従業員マスタにて<br>
			使用中です</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE from M_管理区分" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 管理区分CD = " & aglngKanriKubunCd
	
	objConn.execute xStr,apintRecCont

	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(5)
	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
dim xTemp
Dim apintRecCont	'更新レコード件数
on error resume next

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & Session("WK_ComCD") 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="select 管理区分CD from M_管理区分" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 管理区分CD = " & aglngKanriKubunCd
	objRS.Open xStr,objConn
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	
	if objRS.EOF=false then
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>管理区分CD「<% = aglngKanriKubunCd %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidKanriKubunCd" value="<% = aglngKanriKubunCd %>">
				<input type="hidden" name="hidKanriKubunNm" value="<% = agstrKanriKubunNm %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
		</body>
		</html>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close
'	xStr ="select 企業CD,管理区分CD,管理区分名称,更新日付,ﾕｰｻﾞID from M_管理区分"
'	objRS.Open xStr,objConn,3,3
	
	'データ登録
'	objRS.AddNew 
'	objRS("企業CD") = Session("WK_ComCD")
'	objRS("管理区分CD") = aglngKanriKubunCd
'	objRS("管理区分名称") = agstrKanriKubunNm
'	objRS("更新日付") = cfSetdatetime() 
'	objRS("ﾕｰｻﾞID") = Session("LogonID")
'	objRS.Update

	xStr = "INSERT INTO M_管理区分 ("
	xStr = xStr & "企業CD,管理区分CD,管理区分名称,ﾕｰｻﾞID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & Session("WK_ComCD") & "," 
	xStr = xStr & aglngKanriKubunCd & ","
	xStr = xStr & "'" & agstrKanriKubunNm & "',"
	xStr = xStr & "'" & Session("LogonID") & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

	objConn.EXECUTE xStr,apintRecCont

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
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
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>






