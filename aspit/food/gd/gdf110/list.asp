<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	: list.asp
'*  版数			: 001
'*  機能概要		: 処理対象一覧表示
'*  備考			:
'*  更新履歴　      : 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajCommandOk(){
	parent.fraCommand.location.href="command.asp?hidCommandPhase=2";
	//parent.fraSearch.location.href="search.asp?hidPhase=0";	

}
function ajCommandOk2(){
	parent.fraList.frmSeikyu2.submit();

}

function ajCommandNo(){
	parent.fraCommand.imgDounload.disabled=true;
	parent.fraCommand.imgDounload.src="../images/download_disable.gif"
	
	
	
}

function csExecute(xFlg,wTime)
{
	switch (xFlg)
	{
		case 100:
			document.frmSyuturyoku.hidPhase.value="2";
			document.frmSyuturyoku.hidWkTime.value=wTime;
			break;
		case 998:	//データなし
			document.frmSyuturyoku.hidPhase.value="998";
			break;
		case 999:	//データベースエラー
		    document.frmSyuturyoku.hidPhase.value="999";
	    default:
	        document.frmSyuturyoku.hidPhase.value="3";

	}
		document.frmSyuturyoku.submit();
}

//-->
</script>
</head>

<%
	'■変数宣言
	Dim apResult
	Dim apPartnerDataCnt
	Dim apPartnerData()
	Dim apMeisaiDataCnt
	Dim apMeisaiData()	
	Dim apDispKensu
	Dim apRcdNum
	Dim apMonth
	Dim apWkTime
	Dim apSyoriFlg
	Dim apCdFrom
	Dim apCdTo
	Dim apLikeName
	Dim apShimeKbn
	Dim apShimeYM
	Dim agstrFileName	
	dim apTantouCD
	
	CONST CONP_KAKUTEIFLG=0
	CONST CONP_SHIHARAINO=1
	CONST CONP_PARTNERCD=2
	CONST CONP_PARTNERNM=3
	CONST CONP_SHIHARAIKINGAKU=4
	CONST CONP_SYORIFLG=5
	CONST CONP_CHECKED=6	
	
	CONST CONM_PARTNERCD=0
	CONST CONM_GYONO=1
	CONST CONM_KIGYOKBN=2
	CONST CONM_KIGYOCD=3
	CONST CONM_KIGYONM=4
	CONST CONM_TENPOCD=5
	CONST CONM_TENPONM=6
	CONST CONM_KANRENNM=8
	CONST CONM_KOUMOKUNM=9
	CONST CONM_SEIKYUKINGAKU=10
	CONST CONM_SEIKYUNO=11
	CONST CONM_RYORITSU=12
	CONST CONM_KOTEIKINGAKU=13

	'ﾒｲﾝ
	Call Main
	
	Call cfCloseDataBase
	
Sub Main()
'************************************************************************
'*  関数名		: Main
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  備考		:
'*  更新履歴　  : 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	If Not cfSessionChk Then Exit Sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(999)
		Exit Sub
	End If
	
	'変数に値を設定
	
	
	apDispKensu = Request("selHyoujiKensuList")
	apRcdNum    = Request("hidRecNum")
	apMonth     = Request("selYear") & "/" & Request("selMonth")
	apTantouCD  = Request("selEigyoTanto")
	apSyoriFlg  = trim(Request("rdoSyori"))
	apCdFrom    = trim(Request("txtCdF"))
	apCdTo      = trim(Request("txtCdT"))
	apLikeName  = trim(Request("txtLikeName"))
	apShimeKbn  = trim(Request("rdoShimeKbn"))
	


%>
<body >
<form action="list.asp" method="POST" name="frmSyuturyoku" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase" >
	<input type="hidden" name="hidWkTime">


	<input type="hidden" name="hidCommandPhase" value="1">
</form>
</body>

<%		
	apWkTime    = Request("hidWkTime")
	If apWkTime = "" Then
		apWkTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	End If	

    		Call csOutputLogTxt(err.number, "afInsWork(list.asp):" & Request("hidPhase") , "Error","gdf090")
   
   '処理分岐
	Select Case Request("hidPhase")
		Case "0"	'▼初回表示▼
			
			
		case "1"

			If Not(afInsWork) Then
				Exit Sub
			End If
			'CSV処理EXEを起動
			If Not(afKickExe) Then
				Exit Sub
			End If
			
			Call afGetSyoriData
			
			Exit Sub
			
		case "2"						'**Cab存在チェック
			'ﾌｧｲﾙ存在ﾁｪｯｸ
			agstrFileName = "tantousya"
			
			if not afExtFile() then
				call asDisplayMsg(2)
				exit sub
			else
				call asBreakHTML
			end if
			
			exit sub
			
		case "3"
			Call afGetSyoriData
		case "4"
		
			agstrFileName = "tantousya"
			call afCSVDL()
			exit sub			
		case "998"
			call asDisplayMsg(1)
			exit sub
		case "999"
			call asDisplayMsg(999)
			exit sub
			
	End Select


End Sub
%>


<%
Function afInsWork()
'************************************************************************
'*  関数名　　: afInsWork() 
'*  版数　　　: 001
'*  機能概要　: ワークにデータ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	Dim xIdx
	Dim xTmpCnt
	Dim xFromDay
	Dim xToDay
	
	Dim xSeikyuNo()
	Dim xSeikyuNoCnt
	Dim xIdxS
	
	Dim xKingaku()
	Dim xKingakuCnt
	Dim xIdxK
	
	Dim xKingakuKei	

	On Error Resume Next
	
	afInsWork = False
	
	
	'念のため、同KEYのワーク削除
    xSql = "DELETE FROM WD_担当者別売上 "
    xSql = xSql & "where SESSIONID='" & Session.SessionID & "'"
    xSql = xSql & "  AND 作成日時='" & apWkTime & "'"
        
	objConn.execute xSql,xCnt

	if err <> 0 then
		Call csOutputLogTxt(err.number, "afInsWork(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	end if


	
	
	xFromDay = apMonth & "/01"
	xToDay = dateadd("d",-1,dateadd("m",1,xFromDay))


	

	
	afInsWork = True

end function
%>
<%
function afGetSyoriData()
'************************************************************************
'*  関数名　　: afGetSyoriData() 
'*  版数　　　: 001
'*  機能概要　: 処理中ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
	Dim xSql
	Dim xResult
	Dim xTemp()
	Dim xCnt
	Dim xRate

	afGetSyoriData=SQL_DATA_NONE
	
	On Error Resume Next
	
	xSql = "SELECT 処理率 FROM W_処理状況 "
	xSql = xSql & " WHERE SESSIONID = '"  & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & apWkTime & "'"
		
	xResult = cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
		xRate= 0
	
	Case SQL_NG
		'エラー
		afGetSyoriData=xResult
		Call csOutputLogTxt(err.number, "afGetSyoriData(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf110")
		Call asDisplayMsg(99)
		Exit Function
	case SQL_SUCCESS
		'処理進行率(%)
		xRate=xTemp(0,0) 		
	End Select
	
	xRate=xTemp(0,0)
%>
<body>

<script language="JavaScript">
<!--
    //
    console.log("表示" + "<%=CInt(xRate)%>" + "%");
    document.frmSyuturyoku.hidPhase.value="3";

    ajCommandNo();


-->
</script>

	<meta HTTP-EQUIV="Refresh" CONTENT="5;URL=list.asp?hidPhase=3&hidWkTime=<%=apWkTime%>">
	<table WIDTH="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="100%" valign="middle">
		<td WIDTH="100%" align="center">
			<form name="frmSeikyu" action="search.asp" target="_self" method="post">
				<font color="red"><b>5秒毎に画面は更新されます(終了まで画面は閉じないでください)</b></font>
				<table WIDTH="500px" height="60px" BORDER="1" CELLSPACING="1" CELLPADDING="1">
				<tr height="50%" bgcolor="<% = GD_TABLE_FIELD %>">
					<td WIDTH="100%" colspan="2">
						<marquee><b>担当者別売上処理中</b></marquee></td>
				</tr>
				<tr height="50%">
				<%If CInt(xRate)=0 Then%>
					<td WIDTH="*"></td>
				<%Else%>
					<td WIDTH="<%=xRate%>%" bgcolor="<% = GD_TABLE_TITLE %>" align="center">
						<font color="white"><%=xRate%>%</font></td>
					<td WIDTH="*"></td>
				<%End If%>
				</tr>
				</table>
			</form></td>
	</tr>
	</table>

<% if CInt(xRate) < 100 then %>
<script language="JavaScript">
<!--
    //
    document.frmSyuturyoku.hidPhase.value="3";

    -->
</script>
<% else%>
<script language="JavaScript">
<!--
    //
    document.frmSyuturyoku.hidPhase.value="2";

    -->
</script>
<% end if%>





</body>
<%	
	afGetSyoriData=SQL_SUCCESS
		
End Function
%>

<%
sub asBreakHTML()
'************************************************************************
'*  関数名　　: asBreakHTML 
'*  版数　　　: 001
'*  機能概要　: CABファイル作成処理終了時HTML
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
    'ﾀﾞｳﾝﾛｰﾄﾞ
%>	
	<body>
	<meta HTTP-EQUIV="Refresh" CONTENT="0.5;URL=list.asp?hidPhase=4&hidWkTime=<%=apWkTime %>">
	<form  action="list.asp"  method="post" name="frmSeikyu2" target="_self" onsubmit="return false">
	
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="40%" width="30%">
		<tr align="center">
		<td NOWRAP align="center">
		</td>
		</tr>
		</table>
	
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="20%" width="30%">
		<tr align="center">
		<td NOWRAP align="center">
		</td>
		</tr>
		<tr align="center">
			<center>
			<font color="red"><strong>ダウンロードファイルの作成が正常に終了しました</strong></font>
			</center>
		<td width="50%">
		<td width="50%">
		</td></tr>	
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidSessionID" value="<%=Session.SessionID%>">
			<input type="hidden" name="hidDateTime" value="">
			<input type="hidden" name="hidCommandPhase" value="">             
	</form>

	</body>
<%
end sub
%>
<%
function afCSVDL()
'************************************************************************
'*  関数名　　: afCSVDL 
'*  版数　　　: 001
'*  機能概要　: CABファイルのダウンロード
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
Dim apstrKoushin
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
DIM FileNm			'ダウンロード対象ファイル名
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject
Dim aglngTotalData


	apstrKoushin = left(apWkTime,4) & mid(apWkTime,6,2) & mid(apWkTime,9,2) & mid(apWkTime,12,2) & mid(apWkTime,15,2) & mid(apWkTime,18,2) 
	ReadDirectory = "c:\tempcab\" & ccur(Session.SessionID) & apstrKoushin & "\"
	FileNm = agstrFileName & ".cab"

	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & FileNm) then
		afCSVDL = false
		exit function
	end if
	
	Set objBASP = Server.CreateObject("BASP21")
	Buffer = objBASP.BinaryRead(ReadDirectory & FileNm)
	
	Response.Buffer = TRUE
	Response.Clear
	
	If InStr(Request.ServerVariables("HTTP_USER_AGENT"), " MSIE 5.5;") > 0 Then
	'IE 5.5 の場合の回避策
		Response.ContentType = "application/octet-stream-dummy"
	Else
	'その他のブラウザ
		Response.ContentType = "application/octet-stream"
	End If
	Response.AddHeader "content-disposition", "inline;filename="& FileNm
	Response.BinaryWrite Buffer
	FSO.deleteFile ReadDirectory & FileNm
	FSO.deletefolder left(ReadDirectory,len(ReadDirectory)-1)
	set objBASP=nothing
	Response.Flush 
	
	set FSO = nothing
	Response.Clear 
	Response.Buffer = false
	
	afCSVDL = true

end function
%>

<%
function afExtFile()
'************************************************************************
'*  関数名　　: afChkFile 
'*  版数　　　: 001
'*  機能概要　: CABファイルの存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
Dim apstrKoushin
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FSO				'FileSystemObject

	afExtFile = false 
	apstrKoushin = left(apWkTime,4) & mid(apWkTime,6,2) & mid(apWkTime,9,2) & mid(apWkTime,12,2) & mid(apWkTime,15,2) & mid(apWkTime,18,2) 
	ReadDirectory = "c:\tempcab\" & ccur(Session.SessionID) & apstrKoushin & "\"
	
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & agstrFileName & ".cab") then
		exit function
	end if
	
	afExtFile = true
	
end function 
%>

<%
function afKickExe()
'************************************************************************
'*  関数名　　: afKickExe() 
'*  版数　　　: 001
'*  機能概要　: 担当者別ＣＳＶ出力EXE起動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 東嶋
'************************************************************************
Dim wshShell
Dim xSql
Dim xPrm

	afKickExe = false 	
	
	On Error Resume Next

	'引数セット
	xPrm =  Session.SessionID & "," & apWkTime & "," & Session("LogonID") & "," & apMonth & "," & ASPIT_TYPE & "," & apTantouCD
	
	'担当者別ＣＳＶ出力EXEを起動
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gdp110.exe " & xPrm
	Set wshShell=Nothing
	
	
	If Err<>0 Then
		Call csOutputLogTxt(err.number, "afKickExe(list.asp):gdp110.exe起動失敗" & err.Description , "Error","gdf110")
		Call asDisplayMsg(99)
		Exit function
	End If
	
	afKickExe = true


end function
%>


<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/09/14 Rev 11.9.14 新規作成 by 東嶋
'************************************************************************
	Dim xMsg

	Select Case pErr
	Case 1
		xMsg = "該当データがありません"
	Case 2
		xMsg = "データが削除されています。再度、検索からやり直してください"
	Case 3
		xMsg = "請求コントロールマスタが登録されていません"		
	Case 7
		xMsg = "長時間終了しない場合は管理者にご連絡ください"
	Case 8
		xMsg = "集計対象データが存在しません"
	Case 10
		xMsg = "削除が完了しました"
	Case 11
		xMsg = "削除対象データが選択されていません"			
	Case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください" 

	Case 999
		xMsg = "データベースの接続に失敗しました。管理者にご連絡ください"
	case else
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
	
	

%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center><font color="red"><strong><%=xMsg%></strong></font>
			</center></td>
	</tr>
	</table>
</body>
</html>

<%
End Sub
%>
