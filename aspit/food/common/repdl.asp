<%@ Language=VBScript %>
<% Option Explicit %>
<% Response.Buffer = True 


'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include.asp"-->
<!-- Revision 3.10.21 repdl -->
<%
'************************************************************************
'*  ファイル名  : repdl.asp
'*  機能概要    : RDFファイルのダウンロード
'*  備考        : ★メモ★
'*              : このファイルはActiveReport関連のため、現在は使用されていない
'*              : 各種修正の横展開での検索HIT時には対象外でよい
'*  更新履歴    : 2003/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apDLFileNm
Dim apRepNm
Dim apSession
Dim apPhase
Dim apSysDate
Dim apCnt

	call Main()
%>

<%
Sub Main()

	apRepNm = Request("fname")
	apDLFileNm = Request("fdlname")
	apSession = Session.SessionID
	apPhase = Request("hidPhase")
	apSysDate = Request("repSysDate")
	apCnt = Request("hidCnt") 
	if apCnt = "" then apCnt = 0
	
	'セッションチェック
	if apSession="" then
		exit sub
	end if
	
	if apCnt>0 then
		exit sub
	end if
	
	select case cstr(apPhase)
	case "1"	'CAB作成完了通知
		call asDefHTML()
	case "3"	'CAB作成待ち
		if not(afChkCab()) then
		else
			apPhase = 1
		end if
		call asWaitHTML()
	case "99"	'入力待ち
		call asDefHTML()
	case else	'初期
		call afCabDL()
	end select
	
	
end sub
%>

<%

sub asCreateCab()
'************************************************************************
'*  関数名　　: asCreateCab 
'*  版数　　　: 001
'*  機能概要　: CABファイルの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xDir
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm			'ダウンロード対象ファイル名
Dim FSO				'FileSystemObject
Dim xHikisu
Dim wshShell		'オブジェクト
Dim xDummy

' 
	if apDLFileNm = "" then 
		xDummy = LEFT(apRepNm,len(apRepNm)-4)
	else
		xDummy = apDLFileNm		
	end if

	xDir = apSysDate & apSession
	ReadDirectory = RDF_DIR & xDir & "\"
	FileNm = xDummy & ".cab"

	Set FSO = CreateObject("Scripting.FileSystemObject")

	If NOT FSO.FolderExists(RDF_DIR & xDir) Then
		FSO.CreateFolder(RDF_DIR & xDir)	'ディレクトリの作成
	End If	
	
	FSO.CopyFile RDF_DIR & apRepNm ,ReadDirectory & xDummy & ".RDF"

	set FSO = nothing

	xHikisu = ReadDirectory
	
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "creCab.exe " & xHikisu
	Set wshShell=Nothing
		
end sub
%>


<%

function afChkCab()
'************************************************************************
'*  関数名　　: afChkCab 
'*  版数　　　: 001
'*  機能概要　: CABファイルのチェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xDir
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm			'ダウンロード対象ファイル名
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject
Dim xDummy

On error resume next

	afChkCab = true

	if apDLFileNm = "" then 
		xDummy = LEFT(apRepNm,len(apRepNm)-4)
	else
		xDummy = apDLFileNm		
	end if
 
	xDir = apSysDate & apSession
	ReadDirectory = RDF_DIR & xDir & "\"
	FileNm = xDummy & ".cab"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & FileNm) then
		afChkCab = false
	end if

	set FSO = nothing
		
end function
%>

<%

function afCabDL()
'************************************************************************
'*  関数名　　: afCabDL 
'*  版数　　　: 001
'*  機能概要　: CABファイルのダウンロード
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xDir
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm			'ダウンロード対象ファイル名
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject
Dim xDummy

On error resume next

	if apDLFileNm = "" then 
		xDummy = LEFT(apRepNm,len(apRepNm)-4)
	else
		xDummy = apDLFileNm		
	end if
	 
	xDir = apSysDate & apSession
	ReadDirectory = RDF_DIR & xDir & "\"
	FileNm = xDummy & ".cab"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & FileNm) then
		call asCreateCab()
		apPhase = 3
		call asWaitHTML()
		afCabDL = false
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
	Response.AddHeader "content-disposition", "inline;filename=" & FileNm
	Response.BinaryWrite Buffer
	FSO.deleteFile ReadDirectory & FileNm
	FSO.deletefolder left(ReadDirectory,len(ReadDirectory)-1)
	set objBASP=nothing
	Response.Flush 
	
	set FSO = nothing
	Response.Clear 
	Response.Buffer = false
	
	afCabDL = true
	
end function
%>

<%
sub asDefHTML()
'************************************************************************
'*  関数名　　: asDefHTML 
'*  版数　　　: 001
'*  機能概要　: CAB作成指示待ち
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xOnload

	if cstr(apPhase)="99" then	
		xOnload=""
	else
		xOnload="Onload='frmDL.submit();'"
	end if

%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_null.css">
</HEAD>
<body <%=xOnload%>>
	<table width=100% height=100% CELLSPACING="0" CELLPADDING="0"><tr><td nowrap>
	<form name="frmDL" action="repdl.asp" method="post" target="ifraDL">
	<a href="javascript:if(csFuncChkSQL()){frmDL.submit();}">帳票ダウンロード</a>&nbsp;&nbsp;保存ファイル名：
		<input type="text" value="<%=apDLFileNm%>" style="WIDTH: 150px" id="idCabNm" name="fdlname" maxlength=30>.RDF&nbsp;&nbsp;
		<input type=hidden value="<%=apRepNm%>" name="fname">
		<input type=hidden value="<%=apSysDate%>" name="repSysDate">
		<input type=hidden value="2" name="hidPhase">
	</form></td></tr></table>
	<script Language="JavaScript">
	<!--
	function csFuncChkSQL()
	{
		var xValue=frmDL.fdlname.value;
		var xChk="\\";
		var i;
		while(xValue.search("[ 　]")!=-1){
			xValue=xValue.replace(" ", "").replace("　", "");
		}
		frmDL.fdlname.value=xValue;
		for (i=0; i<xValue.length; i++){
			if (xValue.substr(i,1)==xChk){
				alert("ファイル名には次の文字は使用できません。\n \ / : , ; * ? \" ' < > |");
				return false;}
		}
		while(xValue.search("[']")!=-1 || xValue.search('["]')!=-1 || xValue.search("[/]")!=-1 
			  || xValue.search("[.]")!=-1 || xValue.search("[<]")!=-1 || xValue.search("[>]")!=-1
			  || xValue.search("[!]")!=-1 || xValue.search("[,]")!=-1 || xValue.search("[|]")!=-1 
			  || xValue.search("[?]")!=-1 || xValue.search("[*]")!=-1 
			  || xValue.search("[:]")!=-1 || xValue.search("[;]")!=-1){
			alert("ファイル名には次の文字は使用できません。\n \ / : , ; * ? \" ' < > |");
			return false;
		}
		return true;
	}
	//-->
	</script>
<%
end sub
%>

<%
sub asWaitHTML()
'************************************************************************
'*  関数名　　: asWaitHTML 
'*  版数　　　: 001
'*  機能概要　: 待ちウィンドウのHTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/21 Ver 001 版数を001とする  by 山村
'************************************************************************
	
%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<META HTTP-EQUIV="Refresh" CONTENT="9;URL=repdl.asp?hidPhase=<%=apPhase%>&repSysDate=<%=apSysDate%>&fdlname=<%=apDLFileNm%>&fname=<%=apRepNm%>;">
<link rel="StyleSheet" type="text/css" href="ss_null.css">
</HEAD>

<body bgcolor=transparent>
	<form action="repdl.asp" method="POST" name="frmDownLoad" target="_self" onsubmit="return false">
		<table valign="top"width=100% ><tr><td>
		<table WIDTH=100% ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td nowrap bgcolor=black>
				<font color=yellow><b><marquee>＜只今、対象データの圧縮ファイルを作成中です＞</marquee></b></font>
			</td></tr>
		</table>
		</td></tr></table>
	</form>
<%
end sub
%>


</BODY>
</HTML>
