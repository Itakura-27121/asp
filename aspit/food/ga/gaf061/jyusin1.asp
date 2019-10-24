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
'*  ファイル名　  : jyusin1.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾏｽﾀDL表示
'*  備考　　　　　: gaf090より移植
'*  更新履歴　　　: 2006/04/13 Rev 6.4.13 新規作成(移植) by 山村
'************************************************************************
Dim agstrCreateDate
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<script Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
	function ChgButton_M(){
		<% 'DLファイルの世代管理をしない %>
		if (<%=Session("ComType")%> != 1){
			document.frmJyusin.btnMaster1.disabled = false;
			document.frmJyusin.btnMaster0.disabled = true;
		}
		if (document.frmJyusin.btnAspit0.disabled == true && document.frmJyusin.btnMaster0.disabled == true){
			document.imgalert.src=""}
		document.frmJyusin.submit();
	}
	function ChgButton_A(){
		<% 'DLファイルの世代管理をしない %>
		if (<%=Session("ComType")%> != 1){
			document.frmJyusin.btnAspit1.disabled = false;
			document.frmJyusin.btnAspit0.disabled = true;
		}
		if (document.frmJyusin.btnAspit0.disabled == true && document.frmJyusin.btnMaster0.disabled == true){
			document.imgalert.src=""}
		document.frmJyusin.submit();
	}
//-->
</script>
<%	

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call Main()
			'DB切断
			call cfCloseDatabase
		end if
	end if

Sub MAIN()
'************************************************************************
'*  関数名　　: Sub MAIN() 
'*  版数　　　: 001
'*  機能概要　: データ送信のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　　　: 2001/08/10 Ver 1.0.0 版数を001とする  by 志藤
'************************************************************************
Dim apstrPath
Dim FSO				'FileSystemObject
Dim File			'ファイルオブジェクト
Dim apblnMaster0
Dim apblnAspit0
Dim apblnMaster1
Dim apblnAspit1
Dim apstrTemp
Dim WshNetwork		'ネットワークドライブオブジェクト
Dim xTimeFlg		'ネットワークドライブ作成成功フラグ
Dim xTime			'時間カウント変数
Dim xCnt			'トライ回数カウント変数
Dim xSec			'ネットワークドライブ接続トライ間隔(秒)
Dim xTryCnt			'ネットワークドライブ接続トライ回数
Dim agstrDriveName
Dim xSql
	
on error resume next

	xStr = "SELECT 配信FILE保存先PATH FROM Z_店舗管理CONTROLM WHERE RECKEY = 1"
	select case cfGetSearchData(xStr,apstrPath,false)
	case SQL_SUCCESS
		if trim(apstrPath) = "" then
			call asErrorHTML(2)
			exit Sub
		end if
	case SQL_DATA_NONE
	'なし
		call asErrorHTML(1)
		exit Sub
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit Sub
	end select
	
	if right(apstrPath,1) <> "\" then
		apstrPath = apstrPath & "\"
	end if
	apstrPath = apstrPath & Session("wk_ComCD") & "\" & Session("wk_BrcCD") & "\"
	apstrPath = PlusYen(apstrPath)
	
	'ネットワークドライブの作成
	xTimeFlg = false
	xCnt = 0
	xTime = Now	
	xSec = 10
	xTryCnt = 3
	do
		err.clear
		if cdate(xTime) =< cdate(now) then
			xTime = dateadd("s",xSec,Now)			'xSec秒おきにトライ
			If GetUnusedDrive(LOAD_DRIVE, agstrDriveName) = True Then
				'共有ドライブ作成
				Set WshNetwork = CreateObject("WScript.Network")
				WshNetwork.MapNetworkDrive agstrDriveName,LOAD_NETWORKPATH,,LOAD_USER,LOAD_PASSWORD
				if err=0 then
				'作成成功
					xTimeFlg = true
				end if
			else
				if cint(xCnt) = cint(xTryCnt) then		'計xTryCnt回しても駄目な時はエラー
					call asErrorHTML(3)
					exit Sub
				end if
				xCnt = xCnt + 1
			end if
		end if
	loop while xTimeFlg = false
	
	agstrCreateDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	xSql = "INSERT INTO WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 ("
	xSql = xSql & " SESSIONID,作成日時,ﾄﾞﾗｲﾌﾞ,ｻｰﾊﾞｰ名,接続日時,ﾕｰｻﾞID,ProgramID) VALUES ("
	xSql = xSql & "'" & Session.SessionID & "','" & agstrCreateDate & "'"
	xSql = xSql & ",'" & left(agstrDriveName,1) & "','" & WshNetwork.ComputerName & "','" & agstrCreateDate & "'"
	xSql = xSql & ",'" & Session("LogonID") & "','gaf090_1')"
	objConn.execute xSql

	Set FSO = CreateObject("Scripting.FileSystemObject")
	'ファイル存在チェック
	apblnMaster0 = true
	if not FSO.FileExists(apstrPath & "Master.cab") then
		apblnMaster0 = false
		Err.Clear 
	end if
	apblnAspit0 = true
	if not FSO.FileExists(apstrPath & "Aspit.cab") then
		apblnAspit0 = false
		Err.Clear 
	end if
	apblnMaster1 = true
	if not FSO.FileExists(apstrPath & "Master_bak.cab") then
		apblnMaster1 = false
		Err.Clear 
	end if
	apblnAspit1 = true
	if not FSO.FileExists(apstrPath & "Aspit_bak.cab") then
		apblnAspit1 = false
		Err.Clear 
	end if

	Err.Clear 
	'共有ドライブを削除
	WshNetwork.RemoveNetworkDrive agstrDriveName
	Set WshNetwork = Nothing
	if err=0 then
		xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
		xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
		objConn.execute xSql
	end if
%>
<body>

	<!--タイトル画像-->
	<table border="0" cellspacing="0" cellpadding="0" align="center" width="100%" height="100%">
	<tr height="40px">
		<td nowrap width="100%" valign="top" align="left">
		<img SRC="images/gaf060_d.gif" WIDTH="200" HEIGHT="40"></td></tr>
	<tr height="40px">
		<td nowrap width="100%" valign="top" align="center">
		<form action="jyusin2.asp" method="post" name="frmJyusin" target="_self" onsubmit="return false">
<% 
	if apblnMaster0 or apblnAspit0 then
%>
		<img SRC="images/alert.gif" WIDTH="450" HEIGHT="20" name="imgalert">
<%
	end if
%>
		<input type="hidden" name="hidFileNo">
		<table bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>"
			   border="1" cellspacing="1" cellpadding="1">
		<tr height="25px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" width="130px" nowrap>
				<font color="white">最新マスタ</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width="105px" height="25px" align="center">
<%
	apstrTemp = "disabled"
	if apblnMaster0 then apstrTemp = ""
%>
				<input type="button" value="ダウンロード" style="HEIGHT: 21px; WIDTH: 100px" name="btnMaster0" 
				       onclick="frmJyusin.hidFileNo.value=0;ChgButton_M();" <%=apstrTemp%>></td>
			<td bgcolor="<% = SELL_TABLE_TITLE %>" width="130px" nowrap>
				<font color="white">最新EXE</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width="105px" align="center">
<%
	apstrTemp = "disabled"
	if apblnAspit0 then apstrTemp = ""
%>
				<input type="button" value="ダウンロード" style="HEIGHT: 21px; WIDTH: 100px" name="btnAspit0" 
					   onclick="frmJyusin.hidFileNo.value=1;ChgButton_A();" <%=apstrTemp%>></td></tr>
		<tr height="25px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">前回マスタ</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" align="center">
<%
	apstrTemp = "disabled"
	if apblnMaster1 then apstrTemp = ""
%>
				<input type="button" value="ダウンロード" style="HEIGHT: 21px; WIDTH: 100px" name="btnMaster1" 
					   onclick="frmJyusin.hidFileNo.value=2;frmJyusin.submit();" <%=apstrTemp%>></td>
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
					<font color="white">前回EXE</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" align="center">
<%
	apstrTemp = "disabled"
	if apblnAspit1 then apstrTemp = ""
%>
				<input type="button" value="ダウンロード" style="HEIGHT: 21px; WIDTH: 100px" name="btnAspit1"
					   onclick="frmJyusin.hidFileNo.value=3;frmJyusin.submit();" <%=apstrTemp%>></td></tr>
		<tr height="25px">
			<td bgcolor="<% = SELL_TABLE_TITLE %>" nowrap>
				<font color="white">保存先パス</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="3">
				<% = LOCALPATH_GAF090 %></td></tr>
		</table>
		<br>
		<font color="red"><strong>注意：ダウンロード実行時は必ず上記の保存先パスを指定してください</strong></font>
		<input type="hidden" name="TargetDir" value="<%= apstrPath %>">
		</form>
		</td></tr>
	</table>

</body></html>
	<%
End sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 志藤
'*  更新履歴　: 2006/04/13 Ver 001 全面改版  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
		
	'エラー分別
	select case apintError
	case 1,2
		xMsg = "設定が正しくありません。アスピットに問い合わせてください。"
	case 3
		xMsg = "サーバーが混雑しています。<br>時間をおいて再度実行してください"
	case else
		xMsg = "処理中にエラーが発生しました(管理者に問い合わせてください)"
	end select
	
	'HTML作成
%>
<body>

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center" height="100%">
		<td nowrap align="center" width="100%">
			<font color="red" ><strong><% = xMsg%><strong></font></td></tr>
	</table>

</body>
</html>

<%
End Sub
%>

<%
function PlusYen(xPath)
'************************************************************************
'*  関数名　　: function PlusYen(xPath)
'*  版数　　　: 001
'*  機能概要　: \を\\に変える
'*  引数　　　: xPath:パス
'*  戻り値　　: 変換後パス
'*  備考　　　:
'*  更新履歴　: 2001/09/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i
Dim xTemp

	PlusYen = ""
	if right(xPath,1) <> "\" then
		xPath = xPath & "\"
	end if
	xTemp = ""
	for i=1 to len(xPath)
		if mid(xPath,i,1) = "\" then
			xTemp = xTemp & mid(xPath,i,1) & "\"
		else
			xTemp = xTemp & mid(xPath,i,1)
		end if
	next
	PlusYen = xTemp
end function
%>

<%
Function GetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名　　: Function GetUnusedDrive() 
'*  版数　　　: 001
'*  機能概要　: 空きドライブを取得
'*  引数　　　: xChoseDrive 初回検索時指定ドライブ("X:")
'*  　　　　　: xResultDrive 検索結果ドライブ("X:")
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: xChoseDriveは空文字でも可
'*  更新履歴　:
'************************************************************************
Dim FS               'FileSystemObject
Dim i
Dim xDrive(20)

on error resume next

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = CreateObject("Scripting.FileSystemObject")
    
    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    '指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            Exit Function
        End If
    End If
    
    xDrive(0) = "Z:"
    xDrive(1) = "Y:"
    xDrive(2) = "X:"
    xDrive(3) = "W:"
    xDrive(4) = "V:"
    xDrive(5) = "U:"
    xDrive(6) = "T:"
    xDrive(7) = "S:"
    xDrive(8) = "R:"
    xDrive(9) = "Q:"
    xDrive(10) = "P:"
    xDrive(11) = "O:"
    xDrive(12) = "N:"
    xDrive(13) = "M:"
    xDrive(14) = "L:"
    xDrive(15) = "K:"
    xDrive(16) = "J:"
    xDrive(17) = "I:"
    xDrive(18) = "H:"
    xDrive(19) = "G:"
    xDrive(20) = "F:"

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            err.clear
            Exit Function
        End If
    Next
    Set FS = Nothing
End Function
%>