<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
const ID_MAXLENGTH=10		'プログラムID文字数
const NAME_MAXLENGTH=50		'プログラム名文字数
const BUNRUI_MAXLENGTH=50	'メニュー名文字数
const BIKO_MAXLENGTH=100	'備考文字数
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*	ファイル名	: meisai.asp
'*  版数			: 001
'*  機能概要		: プログラムマスタの明細表示
'*  備考			:
'*  更新履歴		: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>

<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim agstrProgramKbn		'プログラム区分
	Dim agstrProgramId		'プログラムID
	Dim agstrProgramNm		'プログラム名
	Dim agstrMenuNm			'メニュー名
	Dim agstrBiko			'備考

	Dim agintPhase			'ﾌｪｰｽﾞ

	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	agstrProgramKbn = Request("hidProgramKbn")		'プログラム区分
	agstrProgramId = Request("hidProgramId")		'プログラムID
	agstrProgramNm = Request("hidProgramNm")		'プログラム名
	agstrMenuNm = Request("hidMenuNm")				'メニュー名
	agstrBiko = Request("hidBiko")					'備考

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
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<%
call csFuncChkProgramId()
%>
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//更新データチェック
function afChkKakunin()
{
	//プログラム名ブランクチェック
	<% csIsBlank "document.frmKakunin.hidProgramNm","プログラム名" %>
	//プログラム名文字数チェック
	<% csChkLength "document.frmKakunin.hidProgramNm",NAME_MAXLENGTH %>
	//プログラム名SQL文チェック
	<% csChkSQL "document.frmKakunin.hidProgramNm" %>
	//メニュー名文字数チェック
	<% csChkLength "document.frmKakunin.hidMenuNm",BUNRUI_MAXLENGTH %>
	//メニュー名SQL文チェック
	<% csChkSQL "document.frmKakunin.hidMenuNm" %>
	//備考文字数チェック
	<% csChkLength "document.frmKakunin.hidBiko",BIKO_MAXLENGTH %>
	//備考SQL文チェック
	<% csChkSQL "document.frmKakunin.hidBiko" %>
	return true;
}
//新規登録＆複写登録データチェック
function afChkShinki()
{
	//プログラムID英数字・必須・SQL文チェック
	if (csFuncChkProgramId(document.frmKakunin.hidProgramId,'プログラムID',true)==false){return false};
	//プログラムID文字数チェック
	<% csChkLength "document.frmKakunin.hidProgramId",ID_MAXLENGTH %>
	//各項目ブランク・文字数・SQL文チェック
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
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr = "SELECT ﾌﾟﾛｸﾞﾗﾑ区分,ﾌﾟﾛｸﾞﾗﾑID,ﾌﾟﾛｸﾞﾗﾑ名,ﾒﾆｭｰ名,備考 FROM MANAGE_ﾌﾟﾛｸﾞﾗﾑ "
	xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "' "
	xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "'"

	objRS.Open xStr,objConn
	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<html>
		<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
		</head>
	
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red" size="4">
					<strong>プログラム「<% = agstrProgramId %>：<% = agstrProgramNm %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'排他を考慮し、念の為に読み直し
		agstrProgramKbn = objRS("ﾌﾟﾛｸﾞﾗﾑ区分")	'プログラム区分
		agstrProgramId = objRS("ﾌﾟﾛｸﾞﾗﾑID")		'プログラムID
		agstrProgramNm = objRS("ﾌﾟﾛｸﾞﾗﾑ名")		'プログラム名

		agstrMenuNm = objRS("ﾒﾆｭｰ名")			'メニュー名
		agstrBiko = objRS("備考")				'備考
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
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
	
	'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidProgramNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="500px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">プログラム区分</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrProgramKbn %></label>
						<input type="hidden" name="hidProgramKbn" value="<% =agstrProgramKbn %>"></td></tr>
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">プログラムID</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrProgramId %></label>
						<input type="hidden" name="hidProgramId" value="<% =agstrProgramId %>"></td></tr>
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">プログラム名</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidProgramNm" value="<% = agstrProgramNm %>" style="HEIGHT: 22px; WIDTH: 380px" maxlength="50">
						<img src="../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						</td></tr>
				<tr>
				    <td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メニュー名</font></td>
				    <td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidMenuNm" value="<% = agstrMenuNm %>" style="HEIGHT: 22px; WIDTH: 380px" maxlength="50">
						</td></tr>
				<tr>
				    <td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">備考</font></td>
				    <td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBiko" value="<% = agstrBiko %>" style="HEIGHT: 22px; WIDTH: 380px" maxlength="100">
						</td></tr>    				
				</table>
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="btnUpd" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2" <% = apstrEnable %>></td>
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
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
'HTML作成
	
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidProgramKbn.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td nowrap align="center">
				<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table width="500px" height="26px" ALIGN="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">プログラム区分</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="ProgramKbnList" name="hidProgramKbn" style="HEIGHT: 22px; WIDTH: 175px">
						<% if agstrProgramKbn = "A" then %>
							<option value="A" selected>[A]sp：ASP</option>
						<% else %>
							<option value="A">[A]sp：ASP</option>
						<% end if %>
						<% if agstrProgramKbn = "VS" then %>
							<option value="VS" selected>[VS]ever：VB(ｻｰﾊﾞｰ)</option>
						<% else %>
							<option value="VS">[VS]ever：VB(ｻｰﾊﾞｰ)</option>
						<% end if %>
						<% if agstrProgramKbn = "VL" then %>
							<option value="VL" selected>[VL]ocal：VB(ﾛｰｶﾙ)</option>
						<% else %>
							<option value="VL">[VL]ocal：VB(ﾛｰｶﾙ)</option>
						<% end if %>
						<% if agstrProgramKbn = "D" then %>
							<option value="D" selected>[D]ll：DLL</option>
						<% else %>
							<option value="D">[D]ll：DLL</option>
						<% end if %>
						</select>
						</td></tr>
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">プログラムID</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidProgramId" value="<%=agstrProgramId%>" style="HEIGHT: 22px; WIDTH: 76px" maxlength="10">
						<img src="../common/images/necessary.gif" WIDTH="41" HEIGHT="17">
						<FONT color=red><B>※半角小文字アルファベット・数字のみ</B></FONT></td></tr>
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">プログラム名</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidProgramNm" value="<%=agstrProgramNm%>" style="HEIGHT: 22px; WIDTH: 380px" maxlength="50">
						<img src="../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メニュー名</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidMenuNm" value="<%=agstrMenuNm%>" style="HEIGHT: 22px; WIDTH: 380px" maxlength="50">
						</td></tr> 
				<tr>
					<td width="120px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">備考</font></td>
					<td nowrap width="380px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBiko" value="<%=agstrBiko%>" style="HEIGHT: 22px; WIDTH: 380px" maxlength="100">
						</td></tr>                                         
				</table>
				<p>
				<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
				  <td nowrap align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
							 if (afChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
				  <td nowrap align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
				</table></form></td></tr>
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
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	xStr = "SELECT ﾌﾟﾛｸﾞﾗﾑ区分,ﾌﾟﾛｸﾞﾗﾑID FROM MANAGE_ﾌﾟﾛｸﾞﾗﾑ "
	xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "' "
	xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "'"
	objRS.Open xStr,objConn,3,3
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
	</head>
<%	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
				<font color="red" size="4">
					<strong>プログラム「<%=agstrProgramId %>：<%=agstrProgramNm%>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
		xStr = "UPDATE MANAGE_ﾌﾟﾛｸﾞﾗﾑ SET "
		xStr = xStr & "ﾌﾟﾛｸﾞﾗﾑ名 = '" & agstrProgramNm & "',"
		xStr = xStr & "ﾒﾆｭｰ名 = '" & agstrMenuNm  & "',"
		xStr = xStr & "備考 = '" & agstrBiko  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "' "
		xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "'"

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
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next	'データベース接続
	call cfConnectDatabase
	
	xStr ="DELETE FROM MANAGE_ﾌﾟﾛｸﾞﾗﾑ "
	xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "' "
	xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "'"
	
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
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrTemp		'検索結果格納変数
	Dim apintRecCont	'更新レコード件数

on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="SELECT ﾌﾟﾛｸﾞﾗﾑ名 FROM MANAGE_ﾌﾟﾛｸﾞﾗﾑ "
	xStr = xStr & "WHERE ﾌﾟﾛｸﾞﾗﾑ区分 = '" & agstrProgramKbn & "' "
	xStr = xStr & "AND ﾌﾟﾛｸﾞﾗﾑID = '" & agstrProgramId & "'"
	objRS.Open xStr,objConn
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
	</head>
<%	
	
	if objRS.EOF=false then
		%>
		<body>
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red" size="4">
					<strong>プログラム「<% = agstrProgramId %>：<% = agstrProgramNm %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidProgramKbn" value="<% = agstrProgramKbn %>">
				<input type="hidden" name="hidProgramId" value="<% = agstrProgramId %>">
				<input type="hidden" name="hidProgramNm" value="<% = agstrProgramNm %>">
				<input type="hidden" name="hidMenuNm" value="<% = agstrMenuNm %>">
				<input type="hidden" name="hidBiko" value="<% = agstrBiko %>">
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
	
	'データ登録
	xStr = "INSERT INTO MANAGE_ﾌﾟﾛｸﾞﾗﾑ ("
	xStr = xStr & "ﾌﾟﾛｸﾞﾗﾑ区分,ﾌﾟﾛｸﾞﾗﾑID,ﾌﾟﾛｸﾞﾗﾑ名,ﾒﾆｭｰ名,備考,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & "'" & agstrProgramKbn & "',"
	xStr = xStr & "'" & agstrProgramId & "',"
	xStr = xStr & "'" & agstrProgramNm & "',"
	xStr = xStr & "'" & agstrMenuNm & "',"
	xStr = xStr & "'" & agstrBiko & "',"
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
'*  更新履歴　: 2003/03/06 Ver 001 版数を001とする  by toho大森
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
	<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">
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
