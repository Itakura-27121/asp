<% 
Option Explicit
'************************************************************************
'*  ファイル名　  : sousin1.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 送信（Ｗｅｂサーバ）画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/08/10 Ver 1.0.0 版数を001とする  by 志藤
'*  　　　　　　　: 2004/12/02 Ver 4.12.2 システム管理者はDL世代管理しない  by toho大森
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************	

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
	function ChgButton_M(){
		<% 'DLファイルの世代管理をしない %>
		if (<%=Session("ComType")%> != 1){
			document.frmJyusin.btnMaster1.disabled = false;
			document.frmJyusin.btnMaster0.disabled = true;
		}
		document.frmJyusin.submit();
	}
	function ChgButton_A(){
		<% 'DLファイルの世代管理をしない %>
		if (<%=Session("ComType")%> != 1){
			document.frmJyusin.btnAspit1.disabled = false;
			document.frmJyusin.btnAspit0.disabled = true;
		}
		document.frmJyusin.submit();
	}
-->
</SCRIPT>
<%	

Dim agstrCreateDate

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
'response.write apstrPath
apstrPath=replace(apstrPath,"m:",agstrDriveName)
'response.write apstrPath
'apstrPath="w:\senddata\master\28622801\3421\"
'response.write "1:" & err.description

	if not FSO.FileExists(apstrPath & "Master.cab") then
'response.write "1.5:" & err.description

		apblnMaster0 = false
		Err.Clear 
	end if
'response.write "2:" & err.description

	apblnAspit0 = true
	if not FSO.FileExists(apstrPath & "Aspit.cab") then
'response.write "2.5:" & err.description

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

	'共有ドライブを削除
	WshNetwork.RemoveNetworkDrive agstrDriveName,True,True
	Set WshNetwork = Nothing
	xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
	xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
	objConn.execute xSql
%>
	<BODY>
	<form action="jyusin2.asp" method="post" name="frmJyusin" target="fraMeisai" onsubmit="return false">
	<br><br><br><br><br><br>
	<input type="hidden" name="hidFileNo">
	<center>
	<table border="1" cellspacing="1" cellpadding="1"
		bordercolor=<% = SELL_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SELL_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SELL_TABLE_BORDERCOLORLIGHT %>>
	<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width=130px height=25px nowrap>
	<font color="white">最新マスタ</font></td>
	<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width=105px height=25px align=center>
<%
	if apblnMaster0 = true then
		apstrTemp = ""
	else
		apstrTemp = "disabled"
	end if
%>
		<input type="button" value="ダウンロード" style="HEIGHT: 21px; WIDTH: 100px"
		  name="btnMaster0" onclick="frmJyusin.hidFileNo.value=0;ChgButton_M();"
		<%=apstrTemp%>>
	</td>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width=130px width=130px height=25px nowrap>
	<font color="white">最新EXE</font></td>
	<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" width=105px height=25px align=center>
<%
	if apblnAspit0 = true then
		apstrTemp = ""
	else
		apstrTemp = "disabled"
	end if
%>
	<input type="button" value="ダウンロード" style="HEIGHT: 21px; WIDTH: 100px"
	  name="btnAspit0" onclick="frmJyusin.hidFileNo.value=1;ChgButton_A();"
	<%=apstrTemp%>></td></tr>
	<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" height=25px nowrap>
	<font color="white">前回マスタ</font></td>
	<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" height=25px align=center>
<%
	if apblnMaster1 = true then
		apstrTemp = ""
	else
		apstrTemp = "disabled"
	end if
%>
	<input type="button" value="ダウンロード" style="HEIGHT: 21px; WIDTH: 100px"
	  name="btnMaster1" onclick="frmJyusin.hidFileNo.value=2;frmJyusin.submit();" <%=apstrTemp%>>
	</td>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" width=130px height=25px nowrap>
	<font color="white">前回EXE</font></td>
	<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" height=25px align=center>
<%
	if apblnAspit1 = true then
		apstrTemp = ""
	else
		apstrTemp = "disabled"
	end if
%>
	<input type="button" value="ダウンロード" style="HEIGHT: 21px; WIDTH: 100px"
	 name="btnAspit1" onclick="frmJyusin.hidFileNo.value=3;frmJyusin.submit();" <%=apstrTemp%>></td></tr>
	<tr>
	<td bgcolor="<% = SELL_TABLE_TITLE %>" height=25px nowrap>
	<font color="white">保存先パス</font></td>
	<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" height=25px colspan=3>
	<% = LOCALPATH_GAF090 %></td></tr>
	</table>
	<br><center>
	<font color="red"><strong>注意：ダウンロード実行時は必ず上記の保存先パスを指定してください</strong></font>
	</center>
	<input type="hidden" name="TargetDir" value="<%= apstrPath %>"><br>
	</form></BODY></html>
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
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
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
    
    xDrive(0) = "O:"
    xDrive(1) = "P:"
    xDrive(2) = "Q:"
    xDrive(3) = "R:"
    xDrive(4) = "S:"
    xDrive(5) = "T:"
    xDrive(6) = "U:"
    xDrive(7) = "V:"
    xDrive(8) = "W:"
    xDrive(9) = "X:"
    xDrive(10) = "Y:"
    xDrive(11) = "Z:"
    xDrive(12) = "F:"
    xDrive(13) = "G:"
    xDrive(14) = "H:"
    xDrive(15) = "I:"
    xDrive(16) = "J:"
    xDrive(17) = "K:"
    xDrive(18) = "L:"
    xDrive(19) = "M:"
    xDrive(20) = "N:"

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