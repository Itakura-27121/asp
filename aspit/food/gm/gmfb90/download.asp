<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : download.asp
'*  機能概要    : ダウンロード処理用
'*  備考        :
'*  更新履歴    : 2005/03/16 Rev 5.3.16 新規作成　By 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_StyleSheet %>">
<title>ダウンロードデータ作成中</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
function ajDisable()
{
	parent.opener.frmDL.btnDL.disabled=false;
}
//-->
</script>
</head>

<%
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apintPhase					'ﾌｪｰｽﾞ
Dim apstrSession				'SESSIONID
Dim apstrWkTime					'作成日時
Dim apstrFileNm					'ﾌｧｲﾙ名称

	if cfSessionChk then 
		'データベース接続
		if cfConnectDatabase then
			call asMain()
			call cfCloseDatabase
		else
			call asErrorHTML(99)
		end if
	end if
	
Sub asMain()

	apstrFileNm=Request("txtFileNm")
	if Trim(apstrFileNm)="" then
		apstrFileNm="DLMDB"
	end if

	aplngKigyoCd=Session("WK_ComCD")
	apstrSession=Session.SessionID
	apintPhase=Request("hidPhase")
	apstrWkTime=Request("hidWkTime")

	select case cint(apintPhase)
	case 2
		if Not(afChkFile()) then exit sub
	case 3
		if Not(afCabDL()) then exit sub
	case else
		if Not(asMakeWk()) then exit sub
		if Not(afExeKick()) then exit sub
		call asLoopHTML(0)
	end select
	
end sub


function asMakeWk
'************************************************************************
'*  関数名　　: asMakeWk
'*  版数　　　: 001
'*  機能概要　: WK作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xResultFlg
Dim xCnt
Dim xField()
Dim xSql
Dim xWHERE
Dim xIdx
Dim xSelTenpo
Dim xSelYear
Dim xSelMonth
Dim xSelDay

	on error resume next
	
	asMakeWk=false
	
	apstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
	xSelTenpo=Request("selTenpo")
	
	xSelYear=Split(Request("selYear"),",")
	xSelMonth=Split(Request("selMonth"),",")
	xSelDay=Split(Request("selDay"),",")
	
	'ﾌｨｰﾙﾄﾞ名取得
	xSql = "SELECT M_MDBﾀﾞｳﾝﾛｰﾄﾞ.ﾃｰﾌﾞﾙID,M_MDBﾀﾞｳﾝﾛｰﾄﾞ.ﾃｰﾌﾞﾙ名"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ.日付項目名1"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ.日付項目名2"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ.店舗項目名1"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ.店舗項目名2"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ.部門項目名1"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ.部門項目名2"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ.名称絞込項目名"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務ﾘﾝｸ.検索条件1"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務.配送区分"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ.ﾃｰﾌﾞﾙ区分"
	xSql = xSql & ",M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務ﾘﾝｸ.検索条件2"
	xSql = xSql & " FROM M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務ﾘﾝｸ"
	xSql = xSql & " LEFT JOIN M_MDBﾀﾞｳﾝﾛｰﾄﾞ"
	xSql = xSql & "   ON M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務ﾘﾝｸ.ﾃｰﾌﾞﾙID=M_MDBﾀﾞｳﾝﾛｰﾄﾞ.ﾃｰﾌﾞﾙID"
	xSql = xSql & " LEFT JOIN M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務"
	xSql = xSql & "   ON M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務ﾘﾝｸ.業務ID=M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務.業務ID"
	xSql = xSql & " WHERE M_MDBﾀﾞｳﾝﾛｰﾄﾞ業務ﾘﾝｸ.業務ID=" & Request("hidId")

	'検索データの取得
	xResultFlg = cfMkArraySearchData(xSql,xCnt,xField,false)
	if xResultFlg <> SQL_SUCCESS then
		exit function
	end if

	for xIdx=0 to ubound(xField,2)
	
		xWHERE = "WHERE " & xField(1,xIdx) & ".企業CD=" & aplngKigyoCd
		
		if xSelTenpo<>"" then
			if left(xSelTenpo,8)<>"NOSELECT" then
				if Not IsNull(xField(4,xIdx)) then
					xWHERE = xWHERE & " AND (" & xField(1,xIdx) & "." & xField(4,xIdx) & " IN (" & Request("selTenpo") & ")"
					if Not IsNull(xField(5,xIdx)) then
						xWHERE = xWHERE & " OR " & xField(1,xIdx) & "." & xField(5,xIdx) & " IN (" & Request("selTenpo") & "))"
					else
						xWHERE = xWHERE & ")"
					end if 
				end if 
			else
				if cint(xField(10,xIdx))=1 and cint(xField(11,xIdx))=1 then
					xWHERE = xWHERE & " AND (" & xField(1,xIdx) & "." & xField(4,xIdx) & " IN (SELECT 店舗CD FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd & " AND 店舗区分=2))"
				end if
			end if
		end if
		
		if Not IsNull(xField(2,xIdx)) then
			if Request("selYear")<>"" then
				xWHERE = xWHERE & " AND " & xField(1,xIdx) & "." & xField(2,xIdx) 
				select case cint(xField(9,xIdx))
				case 0
					xWHERE = xWHERE & "="
				case 1
					xWHERE = xWHERE & ">="
				case 2
					xWHERE = xWHERE & "<="
				end select
				
				xWHERE = xWHERE & "''" & xSelYear(0) & "/" & xSelMonth(0) & "/" & xSelDay(0) & "''"
			end if
		end if

		if Not IsNull(xField(3,xIdx)) then
			xWHERE = xWHERE & " AND " & xField(1,xIdx) & "." & xField(3,xIdx) 
			select case cint(xField(12,xIdx))
			case 0
				xWHERE = xWHERE & "="
			case 1
				xWHERE = xWHERE & ">="
			case 2
				xWHERE = xWHERE & "<="
			end select
			
			xWHERE = xWHERE & "''" & Trim(xSelYear(1)) & "/" & Trim(xSelMonth(1)) & "/" & Trim(xSelDay(1)) & "''"
		end if
		
		xSql = "INSERT INTO WM_MDBﾀﾞｳﾝﾛｰﾄﾞ "
		xSql = xSql & "(SESSIONID,作成日時,処理ｽﾃｰﾀｽ,DL区分,ﾃｰﾌﾞﾙID,ﾃｰﾌﾞﾙ名,指定日付,WHERESQL,DLFile名) VALUES " 
		xSql = xSql & "('" & apstrSession & "','" & apstrWkTime & "',0,1"
		xSql = xSql & "," & xField(0,xIdx) & ",'" & xField(1,xIdx) & "'"
		if Request("selYear")<>"" then
			xSql = xSql & ",'" & xSelYear(0) & "/" & xSelMonth(0) & "/" & xSelDay(0) & "'"
		else
			xSql = xSql & ",''"
		end if
		xSql = xSql & ",'" & xWHERE & "','" & apstrFileNm & "')"
	
		objConn.execute xSql

		if err<>0 then
			call asErrorHTML(99)
			exit function
		end if
	
	next
	
	asMakeWk=true
	
end function

function afExeKick()
'************************************************************************
'*  関数名　　: afExeKick 
'*  版数　　　: 001
'*  機能概要　: Exe起動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim wshShell		'オブジェクト
Dim xCommand	

	afExeKick = false
	
	xCommand = ASPIT_TYPE & apstrWkTime	& session.SessionID

	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gmpb90.exe " & xCommand 
	Set wshShell=Nothing
	
	afExeKick = true
	
end function

function afChkFile()
'************************************************************************
'*  関数名　　: afChkFile 
'*  版数　　　: 001
'*  機能概要　: exe処理が終了したかどうか確認する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/31 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp()
Dim xCnt
Dim xSql

	afChkFile = false
	
	xSql = "SELECT 処理ｽﾃｰﾀｽ FROM WM_MDBﾀﾞｳﾝﾛｰﾄﾞ "
	xSql = xSql & " WHERE SESSIONID = '" & apstrSession & "' AND 作成日時 = '" & apstrWkTime & "'"
	xSql = xSql & " ORDER BY 処理ｽﾃｰﾀｽ "

	'検索データの取得
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call asErrorHTML(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asErrorHTML(99)
		exit function
	end select

	select case cint(xTemp(0,0))
	case 0
		call asLoopHTML(0)
	case 1
		if Not(afChkCab) then
			call asLoopHTML(1)
		else
			call asErrorHTML(1)
		end if
	case else
		call asErrorHTML(cint(xTemp(0,0)))
	end select
	
	afChkFile = true
	
end function

function afChkCab()
'************************************************************************
'*  関数名　　: afCabDL 
'*  版数　　　: 001
'*  機能概要　: CABファイルのチェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/31 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xPath
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm
Dim FSO				'FileSystemObject

	xPath=Replace(Replace(Replace(apstrWkTime,"/",""),":","")," ","") & ccur(apstrSession)
	ReadDirectory = "c:\tempcab\" & xPath & "\"
	FileNm = apstrFileNm & ".cab"

	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & FileNm) then
		afChkCab = false
	else
		afChkCab = true
	end if
	
	set FSO = nothing
	

end function

function afCabDL()
'************************************************************************
'*  関数名　　: afCabDL 
'*  版数　　　: 001
'*  機能概要　: CABファイルのダウンロード
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/31 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xPath
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject

	xPath=Replace(Replace(Replace(apstrWkTime,"/",""),":","")," ","") & ccur(apstrSession)
	ReadDirectory = "c:\tempcab\" & xPath & "\"
	FileNm = apstrFileNm & ".cab"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & FileNm) then
		call asLoopHTML(1)
		afCabDL = false
		set FSO = nothing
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
	
	afCabDL = true
	
end function

Sub asLoopHTML(pFlg)
'************************************************************************
'*  関数名      : asLoopHTML 
'*  機能概要    : ファイル作成待ち
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2004/10/06 Ver 001 版数を001とする  by 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
Dim xMsg

	select case cint(pFlg)
	case 0 
		xMsg="＜只今、対象データの取込中です。しばらくお待ち下さい。＞"
	case 1
		xMsg="＜只今、対象データの圧縮ファイルを作成中です。しばらくお待ち下さい。＞"
	end select 
	
%>
<body>
	<meta HTTP-EQUIV="Refresh" CONTENT="10;URL=download.asp?hidPhase=2&txtFileNm=<%=apstrFileNm%>&hidWkTime=<%=apstrWkTime%>">
	<table height="100%" width="100%"><tr valign="middle"><td align="center">
		<b><font color="blue">データ量により１０分以上かかる場合があります</font></b>
		<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="40px" valign="middle" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<td nowrap WIDTH="300px" ALIGN="center">
				<font color="red"><b><marquee><%=xMsg%></marquee></b></font>
			</td></tr>
		</table>
	</td></tr>
	</table>
</body>
<%
end Sub

Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(pErr) 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pErr :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/31 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
Dim xOnload
	
	xOnload=""
	'エラー分別
	select case cint(pErr)
	case 1
		xMsg = "圧縮ファイルの作成が正常に終了しました"
		xOnload="frmDL.submit();"
	case 3
		xMsg = "ダウンロードが正常に行なえません<br>アスピットにご連絡ください"
	case 9
		xMsg = "処理がタイムアウトになりました<br>対象データが多すぎる可能性があります<br>条件を絞り込んで再度実行してください"
	case else
		xMsg = "データの作成に失敗しました<br>時間をおいて再度実行してください"
	end select
	
%>
<body onload="<%=xOnload%>" onunload="ajDisable();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg %><strong></font>
		<br><br>
		<input type="button" name="btnClose" value="閉じる" onclick="window.close();">
		<form name="frmDL" action="download.asp" target="_self" method="POST" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="3">
			<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
			<input type="hidden" name="txtFileNm" value="<%=apstrFileNm%>">
		</form>
	</td></tr>
	</table>
	
	</center>

</body>
</html>
	
<%
end sub
%>
