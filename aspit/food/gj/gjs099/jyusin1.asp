<% 
Option Explicit

'************************************************************************
' INCLUDE 
'************************************************************************	


%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : sousin1.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 送信（Ｗｅｂサーバ）画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/26 Ver 001 版数を001とする  by 白石
'*                : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*                : Rev.23.12.4  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 松本
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<body>
<br>
<%	
	call main
%>
</body>
</html>

<%
Dim   FIle0Sts
Dim   FIle1Sts
Dim   FIle2Sts
Dim   FIle3Sts
Dim   FIle4Sts
Dim   agstrCreateDate
Dim   apServerPathDrive 'サーバーパスのドライブ

Sub MAIN()
'************************************************************************
'*  関数名　　: Sub MAIN() 
'*  版数　　　: 001
'*  機能概要　: データ送信のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/01 Ver 001 版数を001とする  by 白石
'*			  : 2001/04/05 Ver 002 営業所がない場合の修正 by　山村
'*            : Rev 16.10.13 No.16_044 SFTPでのデータ連携 by 力久
'*            : Rev.23.12.4  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 松本
'************************************************************************
	
	Dim  svPass			'受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ
	Dim  xDrivePass	    'ﾄﾞﾗｲﾌﾞﾊﾟｽ
    Dim  xFileFormat    'ファイル形式

	'データベース接続
	call cfConnectDatabase
	
	'Ver 002 修正　-------s
	'SQL文作成
	if Session("wk_BrcCD")="0" then
		xStr ="SELECT 仕入先CD,受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ,ﾄﾞﾗｲﾌﾞﾊﾟｽ,受注ﾌｧｲﾙ区分 " 
		xStr = xStr & " FROM M_仕入先 WITH(NOLOCK) "
		xStr = xStr & " LEFT JOIN MNT_ﾌｧｲﾙ出力先管理 WITH(NOLOCK) "
		xStr = xStr & " ON M_仕入先.ﾌｧｲﾙ出力先区分 = MNT_ﾌｧｲﾙ出力先管理.ﾌｧｲﾙ出力先区分 "
		xStr = xStr & " AND  利用区分 = 1 "
		xStr = xStr & " WHERE 仕入先CD = " & Session("wk_ComCD")
	else
		xStr ="SELECT M_仕入先営業所.仕入先CD,M_仕入先営業所.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ,ﾄﾞﾗｲﾌﾞﾊﾟｽ " 
        xStr = xStr & ",CASE WHEN M_仕入先.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ = M_仕入先営業所.受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ "
        xStr = xStr & " THEN M_仕入先.受注ﾌｧｲﾙ区分 "
        xStr = xStr & " ELSE M_仕入先営業所.受注ﾌｧｲﾙ区分 "
        xStr = xStr & " END AS 受注ﾌｧｲﾙ区分 "
		xStr = xStr & " FROM M_仕入先営業所 WITH(NOLOCK) "
		xStr = xStr & " LEFT JOIN MNT_ﾌｧｲﾙ出力先管理 WITH(NOLOCK) "
		xStr = xStr & " ON M_仕入先営業所.ﾌｧｲﾙ出力先区分 = MNT_ﾌｧｲﾙ出力先管理.ﾌｧｲﾙ出力先区分 "
		xStr = xStr & " AND  利用区分 = 2 "
        xStr = xStr & " INNER JOIN M_仕入先 WITH(NOLOCK) "
        xStr = xStr & " ON M_仕入先営業所.仕入先CD = M_仕入先.仕入先CD "
		xStr = xStr & " WHERE 営業所CD = " & Session("wk_BrcCD") & " AND M_仕入先営業所.仕入先CD = " & Session("wk_ComCD")
	end if
	'Ver 002 修正  ------e
	
	objRS.Open xStr,objConn
	if objRS.EOF then
		'データがすでに削除されている時の処理
	
	'Ver 002 修正　-------s
		if Session("wk_BrcCD")<>"0" then
			'追加分
	%>
			<body>
			<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center">
			<td nowrap align="center">
			<center>
			<font color="red" size="4"><strong>営業所「<% = Session("wk_BrcCD") %>」は、他のユーザにより<br>
			データが削除されています</strong></font>
			</center>
			</td></tr></table>
			</body>
			</html>
	<%
		else
	%>
			<body>
			<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center">
			<td nowrap align="center">
			<center>
			<font color="red" size="4"><strong>仕入先CD「<% = Session("wk_ComCD") %>」は、他のユーザにより<br>
			データが削除されています</strong></font>
			</center>
			</td></tr></table>
			</body>
			</html>
	<%
		end if
	'Ver 002 修正  ------e

	else
	    svPass	= objRS("受注ﾃﾞｰﾀｻｰﾊﾞｰﾊﾟｽ")
	    xDrivePass	= objRS("ﾄﾞﾗｲﾌﾞﾊﾟｽ")
        if objRS("受注ﾌｧｲﾙ区分") = "2" then
            xFileFormat = "csv"
        else
            xFileFormat = "dat"
        end if

        'ドライブ取得
        apServerPathDrive = Left(Trim(svPass), 2)

		if trim(svPass) = "" or isnull(trim(svPass)) = true then
		'サーバ格納先フォルダ登録無し処理
			call asNullHTML_SvDir(0)			
		else
		'正常処理
			'HTML作成
			if FileChk(svPass,xDrivePass,xFileFormat)=false then exit sub
%>
			<BODY>
			<form action="jyusin2.asp" method="post" name="frmJyusin" target="fraMeisai" onsubmit="return false">
			<br><br><br><br><br><br>
			<input type="hidden" name="hidFileNo">
			<center>
			<table border="1" cellspacing="1" cellpadding="2" 
				bordercolor=<% = REFER_TABLE_BORDERCOLOR %> 
				bordercolordark=<% = REFER_TABLE_BORDERCOLORDARK %> 
				bordercolorlight=<% = REFER_TABLE_BORDERCOLORLIGHT %>>
			<tr>
				<td bgcolor="<% = REFER_TABLE_TITLE %>" width=200px height=25px nowrap>
					<font color="white">最新　　受注データ</font>
				</td>
				<td colspan="3" nowrap bgcolor="<% = REFER_TABLE_FIELD %>"  height=25px>
<%
			if File0Sts = 0 then
%>
				<input type="button" value="ダウンロード" style="HEIGHT: 20px; WIDTH: 80px"
				 id=button0 name=button0 onclick="JavaScript:button_chg();" >
<%
			else
%>	 
				<input type="button" value="ダウンロード" style="HEIGHT: 20px; WIDTH: 80px" 
				 id=button0 name=button0  onclick="JavaScript:button_chg();" disabled>
<%			end if%>

				</td>
			</tr>
			<tr>
				<td bgcolor="<% = REFER_TABLE_TITLE %>" width=200px height=25px nowrap>
					<font color="white">前回　　受注データ</font>
				</td>
				<td colspan="3" nowrap bgcolor="<% = REFER_TABLE_FIELD %>"  height=25px>
<%
			if File1Sts = 0 then
%>
				<input type="button" value="ダウンロード" style="HEIGHT: 20px; WIDTH: 80px"
				 id=button1 name=button1 onclick="frmJyusin.hidFileNo.value=1;frmJyusin.submit();" >
<%
			else
%>	 
				<input type="button" value="ダウンロード" style="HEIGHT: 20px; WIDTH: 80px" 
				 id=button1 name=button1 onclick="frmJyusin.hidFileNo.value=1;frmJyusin.submit();" disabled>
<%			end if%>
				</td>
			</tr>
			<tr>
				<td bgcolor="<% = REFER_TABLE_TITLE %>" width=200px height=25px nowrap>
					<font color="white">２回前　受注データ</font>
				</td>
				<td colspan="3" nowrap bgcolor="<% = REFER_TABLE_FIELD %>"  height=25px>
<%
			if File2Sts = 0 then
%>
				<input type="button" value="ダウンロード" style="HEIGHT: 20px; WIDTH: 80px"
				 id=button2 name=button2 onclick="frmJyusin.hidFileNo.value=2;frmJyusin.submit();" >
<%
			else
%>	 
				<input type="button" value="ダウンロード" style="HEIGHT: 20px; WIDTH: 80px" 
				 id=button2 name=button2 onclick="frmJyusin.hidFileNo.value=2;frmJyusin.submit();" disabled>
<%			end if%>
				</td>
			</tr>
			<tr>
				<td bgcolor="<% = REFER_TABLE_TITLE %>" width=200px height=25px nowrap>
					<font color="white">３回前　受注データ</font>
				</td>
				<td colspan="3" nowrap bgcolor="<% = REFER_TABLE_FIELD %>"  height=25px>
<%
			if File3Sts = 0 then
%>
				<input type="button" value="ダウンロード" style="HEIGHT: 20px; WIDTH: 80px"
				 id=button3 name=button3 onclick="frmJyusin.hidFileNo.value=3;frmJyusin.submit();" >
<%
			else
%>	 
				<input type="button" value="ダウンロード" style="HEIGHT: 20px; WIDTH: 80px" 
				 id=button3 name=button3 onclick="frmJyusin.hidFileNo.value=3;frmJyusin.submit();" disabled>
<%			end if%>
				</td>
			</tr>
			<tr>
				<td bgcolor="<% = REFER_TABLE_TITLE %>" width=160px height=25px nowrap>
					<font color="white">４回前　受注データ</font>
				</td>
				<td colspan="3" nowrap bgcolor="<% = REFER_TABLE_FIELD %>"  height=25px>
<%
			if File4Sts = 0 then
%>
				<input type="button" value="ダウンロード" style="HEIGHT: 20px; WIDTH: 80px" 
				 id=button4 name=button4 onclick="frmJyusin.hidFileNo.value=4;frmJyusin.submit();" >
<%
			else
%>	 
				<input type="button" value="ダウンロード" style="HEIGHT: 20px; WIDTH: 80px" 
				 id=button4 name=button4 onclick="frmJyusin.hidFileNo.value=4;frmJyusin.submit();" disabled>				 
<%			end if%>
				</td>
			</tr>
			</table>
			<br><br>
			<input type="hidden" name="TargetDir" value="<%= svPass %>">
            <input type="hidden" name="DrivePass" value="<%= xDrivePass %>">
            <input type="hidden" name="fileFormat" value="<%= xFileFormat %>">
            <br>
			</form>
			</BODY>
			<script language="JavaScript">
			function button_chg()
			{
				document.frmJyusin.button0.disabled = true;
				document.frmJyusin.button4.disabled = document.frmJyusin.button3.disabled;
				document.frmJyusin.button3.disabled = document.frmJyusin.button2.disabled;
				document.frmJyusin.button2.disabled = document.frmJyusin.button1.disabled;
				document.frmJyusin.button1.disabled = false;
				document.frmJyusin.hidFileNo.value=0;
				document.frmJyusin.submit();
			    return("");
			}
			</script>
			<SCRIPT Language="JavaScript">
			<!--
				history.forward();		//ブラウザの戻るボタンを無効化
			-->
			</SCRIPT>
			</html>
	<%
		end if
	end if
	call cfCloseDatabase
	'ログ出力	2001/3/23 白石
	call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,True)
End sub

function FileChk (TargetDir,vDrivePass,vFileFormat)
	Dim FSO				'FileSystemObject
	Dim ReadDirectory	'読み込みファイル格納ディレクトリ
	Dim ReadFileNm		'読み込みファイル名
	Dim RowCount		'読み込みファイル行数
	Dim DatCount		'読み込みファイルデータ件数
	Dim TextStream		'読み込みファイル情報
	Dim TextData		'読み込みファイル取得情報
	Dim WshNetwork		'ネットワークドライブオブジェクト
	Dim xTimeFlg		'ネットワークドライブ作成成功フラグ
	Dim xTime			'時間カウント変数
	Dim xCnt			'トライ回数カウント変数
	Dim xSec			'ネットワークドライブ接続トライ間隔(秒)
	Dim xTryCnt			'ネットワークドライブ接続トライ回数
	Dim agstrDriveName
	Dim xSql
	
	FileChk = false
	
	On Error Resume Next

	'ネットワークドライブの作成
	Set FSO = CreateObject("Scripting.FileSystemObject")
	xTimeFlg = false
	xCnt = 0
	xTime = Now	
	xSec = 10
	xTryCnt = 3
	do
		err.clear
		if cdate(xTime) =< cdate(now) then
			xTime = dateadd("s",xSec,Now)			'xSec秒おきにトライ
			If GetUnusedDrive(apServerPathDrive, agstrDriveName) = True Then
				'共有ドライブ作成
				Set WshNetwork = CreateObject("WScript.Network")
				WshNetwork.MapNetworkDrive agstrDriveName,vDrivePass,,LOAD_USER,LOAD_PASSWORD
				if err=0 then
				'作成成功
					xTimeFlg = true
				end if
			else
				if cint(xCnt) = cint(xTryCnt) then		'計xTryCnt回しても駄目な時はエラー
					Set FSO = Nothing
					call asNullHTML_SvDir(1)	
					exit function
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
	xSql = xSql & ",'" & Session("LogonID") & "','gjs090_1')"
	objConn.execute xSql
'	Response.write err.Description
	File0Sts = 0
	File1Sts = 0
	File2Sts = 0
	File3Sts = 0
	File4Sts = 0

	'読み込みファイルがあるディレクトリの指定
	ReadDirectory = PlusYen(TargetDir)
	ReadDirectory=replace(ReadDirectory,apServerPathDrive,agstrDriveName)
'response.write ReadDirectory
	'読み込みファイルの情報取得
	if not FSO.FileExists(ReadDirectory & "jyutyu." & vFileFormat) then
		File0Sts = 1
		ERR.NUMBER = 0
		ERR.DESCRIPTION = ""
	end if
	
	'読み込みファイルの情報取得
	if not FSO.FileExists(ReadDirectory & "jyutyu1." & vFileFormat) then
		File1Sts = 1
		ERR.NUMBER = 0
		ERR.DESCRIPTION = ""
	end if
	
	'読み込みファイルの情報取得
	if not FSO.FileExists(ReadDirectory & "jyutyu2." & vFileFormat) then
		File2Sts = 1
		ERR.NUMBER = 0
		ERR.DESCRIPTION = ""
	end if
	
	'読み込みファイルの情報取得
	if not FSO.FileExists(ReadDirectory & "jyutyu3." & vFileFormat) then
		File3Sts = 1
		ERR.NUMBER = 0
		ERR.DESCRIPTION = ""
	end if
	
	'読み込みファイルの情報取得
	if not FSO.FileExists(ReadDirectory & "jyutyu4." & vFileFormat) then
		File4Sts = 1
		ERR.NUMBER = 0
		ERR.DESCRIPTION = ""
	end if
	
	set FSO = Nothing
	'共有ドライブを削除
	WshNetwork.RemoveNetworkDrive agstrDriveName,True,True
	Set WshNetwork = Nothing
	xSql = "UPDATE WN_ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞ管理 SET"
	xSql = xSql & " 切断日時='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrCreateDate & "'"
	objConn.execute xSql
	
	FileChk = true
End function

Sub asNullHTML_SvDir(apstrMsg)
'************************************************************************
'*  関数名　　: asNullHTML_SvDir
'*  版数　　　: 001
'*  機能概要　: サーバ格納先フォルダ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/01 Ver 001 版数を001とする  by 白石
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function SvDir_NONE_HTML()
	{
		parent.location.href="errdisp.asp?apstrMsg=<%=apstrMsg%>"
	}
	-->
	</script>
	<body onload="SvDir_NONE_HTML();">
	</body>
	</html>
	<%
end sub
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