<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->


<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/01/23 Ver 001 版数を001とする  by 東嶋
'*				 : 2001/03/09 Ver 002 デフォルト表示の変更　by 山村
'*               : Rev 13.10.04 客層コード桁数対応(2桁→8桁) by 峰永
'************************************************************************

	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngkyakusouCd		'客層コード
	Dim agstrkyakusouNm		'客層名称
	
	Dim agintPhase		'ﾌｪｰｽﾞ

	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngkyakusouCd = Request("hidkyakusouCd")	'客層コード
	agstrkyakusouNm = Request("hidkyakusouNm")	'客層名称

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
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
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
	//客層名称ブランクチェック
	<% csIsBlank "document.frmKakunin.hidkyakusouNm","客層名称" %>
	//客層名称文字数チェック
	<% csChkLength "document.frmKakunin.hidkyakusouNm","50" %>
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//客層CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidkyakusouCd","客層CD" %>
	//客層CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.hidkyakusouCd" %>
	//客層CD数値チェック
	<% csIsCode "document.frmKakunin.hidkyakusouCd" %>
	//客層名称ブランクチェック,客層名称文字数チェック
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
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="select 客層CD,客層名称 from M_客層" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 客層CD = " & aglngkyakusouCd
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
					<font color="red" size="4"><strong>客層コード「<% = aglngkyakusouCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
	<%
	else
		agstrkyakusouNm = objRS("客層名称")	'客層名称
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************

Dim apstrEnable
	
	'HTML作成
	call asHTML_HEADDER
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
%>
	<body OnLoad="frmKakunin.hidkyakusouNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="325px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">客層コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngkyakusouCd %>
						<input type="hidden" name="hidkyakusouCd" value="<% = aglngkyakusouCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">客層名称</font></td>
					<td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidkyakusouNm" value="<% = agstrkyakusouNm %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="50">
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidkyakusouCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="325px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">客層コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
<%'##maxlengthを２→８, widthを50→100pxに変更　客層CD８桁対応 by minenaga 2013/10/04 %>
						<input maxlength="8" type="text" name="hidkyakusouCd" style="HEIGHT: 22px; WIDTH: 100px;text-align:right" value="<% = aglngkyakusouCd %>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">客層名称</font></td>
					<td noWrap width="245px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidkyakusouNm" value="<% = agstrkyakusouNm %>" style="HEIGHT: 22px; WIDTH: 200px" maxlength="50">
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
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
	
	xStr ="select 客層CD,客層名称,更新日付,ﾕｰｻﾞID from M_客層" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 客層CD = " & aglngkyakusouCd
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
				<center><font color="red" size="4"><strong>客層コード「<% = aglngkyakusouCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
'		objRS("客層名称") = agstrkyakusouNm
'		objRS("更新日付") = cfSetdatetime()
'		objRS("ﾕｰｻﾞID") = Session("LogonID")
'		objRS.Update 

		xStr = "UPDATE M_客層 SET "
		xStr = xStr & "客層名称 = '" & agstrkyakusouNm & "',"
		xStr = xStr & "ユーザID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 客層CD = " & aglngkyakusouCd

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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next
	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE from M_客層" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 客層CD = " & aglngkyakusouCd
	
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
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
	xStr ="select 客層CD from M_客層" 
	xStr = xStr & " where 企業CD = " & Session("WK_ComCD") & " and 客層CD = " & aglngkyakusouCd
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
				<center><font color="red" size="4"><strong>客層コード「<% = aglngkyakusouCd %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidkyakusouCd" value="<% = aglngkyakusouCd %>">
				<input type="hidden" name="hidkyakusouNm" value="<% = agstrkyakusouNm %>">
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
'	xStr ="select 企業CD,客層CD,客層名称,更新日付,ﾕｰｻﾞID from M_客層"
'	objRS.Open xStr,objConn,3,3
	
	'データ登録
'	objRS.AddNew 
'	objRS("企業CD") = Session("WK_ComCD")
'	objRS("客層CD") = aglngkyakusouCd
'	objRS("客層名称") = agstrkyakusouNm
'	objRS("更新日付") = cfSetdatetime() 
'	objRS("ﾕｰｻﾞID") = Session("LogonID")
'	objRS.Update
	xStr = "INSERT INTO M_客層 ("
	xStr = xStr & "企業CD,客層CD,客層名称,ﾕｰｻﾞID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & Session("WK_ComCD") & "," 
	xStr = xStr & aglngkyakusouCd & ","
	xStr = xStr & "'" & agstrkyakusouNm & "',"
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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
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




