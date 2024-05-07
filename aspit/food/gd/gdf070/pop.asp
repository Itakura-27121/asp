<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : pop.asp
'*  機能概要　　　: ﾀﾞｳﾝﾛｰﾄﾞ
'*  備考　　　　　:
'*  更新履歴　　　: 2006/06/20 Ver 001 版数を001とする  by 山村
'*                : 2017/04/06 Ver 17.4.6 DL件数チェック追加 by 樋野
'*          　    : Rev 22.6.13  V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153）by 横尾
'*          　    : Rev 24.5.7   V2A9-993 請求CSVダウンロードの楽楽明細連携用フォーマットの仕様に関して by 村山
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<title>ダウンロード中・・・</title>
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajDisable(){
	parent.opener.frmDownLoad.btnDL.disabled=false;
}
//-->
</script>
	
<%	

Dim apintTblNo			'DL対象ﾃｰﾌﾞﾙ番号
Dim apstrWhere(3,4)		'検索条件	
Dim apstrFileNm			'ﾌｧｲﾙ名称
Dim apstrWkTime			'作成日時
Dim apstrSessionID		'ｾｯｼｮﾝID
Dim apstrTblNm			'ﾃｰﾌﾞﾙ名称
Dim apinPhase			'ﾌｪｰｽﾞ
Dim apFlg				'処理ﾌﾗｸﾞ

	'メイン
	call asMain
	call cfCloseDataBase
	
sub asMain()
Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(0)
		exit sub
	end if
	
	apintTblNo = Request("hidNo")
	apstrFileNm = request("txtFile")

	for xIdx=1 to 5
		apstrWhere(0,xIdx-1)=Request("hidWhere" & xIdx)
		apstrWhere(1,xIdx-1)=Request("radJouken" & xIdx)
		apstrWhere(2,xIdx-1)=Request("txtJoukenF" & xIdx)
		apstrWhere(3,xIdx-1)=Request("txtJoukenT" & xIdx)
	next
	
	apstrSessionID = Session.SessionID
	apstrWkTime = Replace(request("hidWkTime"),"-"," ") 
	if apstrWkTime="" then
		apstrWkTime = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	end if
	
	select case Request("hidPhase")
	case "1"	
		if not(afChkFile) then exit sub
		select case apFlg
		case 0
			'Exe実行中
			call asLoopHTML
		case 1
			'Exe処理終了
			'ファイルの存在チェック
			if not(afExtFile) then
				call asDisplayMsg(10)
			else
				call asBreakHTML
			end if
		case 2
			call asDisplayMsg(9)
		case 3
			call asDisplayMsg(1)
		case 9
			call asDisplayMsg(9)
		end select
	case "9"
	'CABファイルのダウンロード
		if not(afCSVDL) then 
			call asDisplayMsg(99)
		end if
	case else
	'SQL作成,exe起動
		if not(afMakeSQL) then exit sub
		if not(afExeKick) then exit sub
		call asLoopHTML
	end select
		
end sub
%>
<%
function afMakeSQL()
'************************************************************************
'*  関数名　　: afMakeSQL 
'*  版数　　　: 001
'*  機能概要　: 選択フィールド名称を取得しSQL文を作成する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/06/21 Ver 001 版数を001とする  by 山村
'*            : 2007/03/20 Ver 7.3.20 エラーログ出力追加  by 飯塚
'*            : 2017/04/06 Ver 17.4.6 DL件数チェック追加 by 樋野
'*            : Rev 24.5.7 V2A9-993 請求CSVダウンロードの楽楽明細連携用フォーマットの仕様に関して by 村山
'************************************************************************
Dim xSql		'SQL文
Dim xSql2		'DL件数取得SQL文
Dim xWhere		'WHERE条件
Dim xGroup		'GROUP BY句
Dim xOrder		'ORDER BY句
Dim xSelKomoku	'選択項目

Dim xIdx		'ｶｳﾝﾀ
Dim xRow		'ｶｳﾝﾀ
Dim xIdx2		'ｶｳﾝﾀ
Dim xRow2		'ｶｳﾝﾀ
Dim xCnt		'件数
Dim xSelField()	'選択項目
Dim xSumField()	'集計項目
Dim xSumCnt		'件数
Dim xTemp()
Dim xTempOrder	'Temp
Dim xTempMin	'Temp
Dim xMinIdx		'Temp
Dim xTempKomoku()	'Temp

	afMakeSQL = false
	
On error resume next

	'DL対象ﾃｰﾌﾞﾙ情報取得
	xStr = "SELECT ﾃｰﾌﾞﾙ名,正式名称,ﾌｧｲﾙ名称"
	xStr = xStr & ",検索条件設定項目,集計対象項目"
	xStr = xStr & " FROM D_請求ﾀﾞｳﾝﾛｰﾄﾞ管理"
	xStr = xStr & " WHERE ﾃｰﾌﾞﾙ番号=" & apintTblNo
	'検索データの取得
	select case cfMkArraySearchData(xStr,xCnt,xTemp,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","gdf070")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(1)
		exit function
	case else
		apstrTblNm=xTemp(0,0)
		if apstrFileNm="" then
			apstrFileNm=xTemp(2,0)
		end if
		if xTemp(3,0)="" or IsNull(xTemp(3,0)) then				'ﾀﾞﾐｰ項目",0"付(無指定対策)
			xTemp(3,0)="0"
		else
			xTemp(3,0)=xTemp(3,0) & ",0"
		end if
		if xTemp(4,0)="" or IsNull(xTemp(4,0)) then				'ﾀﾞﾐｰ項目",0"付(無指定対策)
			xTemp(4,0)="0"
		else
			xTemp(4,0)=xTemp(4,0) & ",0"
		end if
	end select
	
	'WHERE文作成
	xWhere=""	'初期化
	for xIdx=0 to 4

        Dim xReplaceJouken
        'VD_請求書_楽楽明細_〇〇.請求対象月の場合はフォーマットする
        if (apstrTblNm = "VD_請求書_楽楽明細_企業" or _
            apstrTblNm = "VD_請求書_楽楽明細_仕入先" or _
            apstrTblNm = "VD_請求書_楽楽明細_メーカー") and _
            apstrWhere(0,xIdx) = "請求対象月" then
            xReplaceJouken = "REPLACE (REPLACE (" & apstrWhere(0,xIdx) & ", '年', ''), '月', '')"
        else
            xReplaceJouken = apstrWhere(0,xIdx)
        end if

		if apstrWhere(0,xIdx)<>"" and (apstrWhere(2,xIdx)<>"" or apstrWhere(3,xIdx)<>"") then
			if apstrWhere(1,xIdx)="0" then
			'範囲指定
				if apstrWhere(2,xIdx)<>"" then
					xWhere = xWhere & " AND " & xReplaceJouken & " >= '" & apstrWhere(2,xIdx) & "'"
				end if
				if apstrWhere(3,xIdx)<>"" then
					xWhere = xWhere & " AND " & xReplaceJouken & " <= '" & apstrWhere(3,xIdx) & "'"
				end if
			else
			'値指定
				if apstrWhere(2,xIdx)<>"" then
					xWhere = xWhere & " AND " & xReplaceJouken & " IN ('" & Replace(apstrWhere(2,xIdx),",","','") & "')"
				end if
			end if
		end if
	next

	if xWhere<>"" then
		xWhere = " WHERE " & Mid(xWhere,5)
	end if
	
	
	'選択ﾌｨｰﾙﾄﾞ名取得
	xStr = " SELECT dbo.syscolumns.name " 
	xStr = xStr & " FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " 
	xStr = xStr & " dbo.sysobjects.id=dbo.syscolumns.id " 
	xStr = xStr & " WHERE dbo.sysobjects.name= '" & apstrTblNm & "' " 
	xStr = xStr & " AND dbo.syscolumns.colorder in (" & Request("chkField") & ") " 
	xStr = xStr & " ORDER BY dbo.syscolumns.colorder"
		   
	'検索データの取得
	select case cfMkArraySearchData(xStr,xCnt,xSelField,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","gdf070")
		call asDisplayMsg(2)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(3)
		exit function
	end select

	xSumCnt=0
	if xTemp(4,0)<>"" then
		'集計ﾌｨｰﾙﾄﾞ名取得
		xStr = " SELECT dbo.syscolumns.name " 
		xStr = xStr & " FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " 
		xStr = xStr & " dbo.sysobjects.id=dbo.syscolumns.id " 
		xStr = xStr & " WHERE dbo.sysobjects.name= '" & apstrTblNm & "' " 
		xStr = xStr & " AND dbo.syscolumns.colorder in (" & xTemp(4,0) & ") " 
		xStr = xStr & " ORDER BY dbo.syscolumns.colorder"
			   
		'検索データの取得
		select case cfMkArraySearchData(xStr,xSumCnt,xSumField,false)
		case SQL_NG
			call csOutputLogTxt(err.number, "asGetData(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","gdf070")
			call asDisplayMsg(2)
			exit function
		end select
	end if
	
	'SQL文作成
	for xRow=0 to ubound(xSelField,2)
		if xSumCnt>0 then
		'集計項目有り
			xIdx=0
			Do 
				if xSelField(0,xRow)=xSumField(0,xIdx) then
					xSql = xSql & ",SUM(" & xSelField(0,xRow) & ")"
					exit do
				end if
				xIdx=xIdx+1
			Loop until xIdx>=xSumCnt
			if xIdx>=xSumCnt then
				xSql = xSql & "," & xSelField(0,xRow) 
				xGroup = xGroup & "," & xSelField(0,xRow) 
			end if
		else
			xSql = xSql & "," & xSelField(0,xRow) 
			xGroup = xGroup & "," & xSelField(0,xRow) 
		end if
		xSelKomoku = xSelKomoku & "," & xSelField(0,xRow) 
	next

	'ｿｰﾄ順
	xTempOrder = Split(Request("txtSort"),",")
	xOrder=""
	for xRow=0 to ubound(xTempOrder)
		xTempMin=999
		xMinIdx=-1
		for xIdx=0 to ubound(xTempOrder)
			if Trim(xTempOrder(xIdx))<>"" then
				if cint(xTempOrder(xIdx))<cint(xTempMin) then
					xMinIdx=xIdx
					xTempMin=cint(xTempOrder(xIdx))
				end if
			end if
		next
		if xMinIdx>=0 then
			xStr = " SELECT dbo.syscolumns.name " 
			xStr = xStr & " FROM dbo.sysobjects LEFT JOIN dbo.syscolumns ON " 
			xStr = xStr & " dbo.sysobjects.id=dbo.syscolumns.id " 
			xStr = xStr & " WHERE dbo.sysobjects.name= '" & apstrTblNm & "' " 
			xStr = xStr & " AND dbo.syscolumns.colorder in (" & xMinIdx+1 & ") " 
			xStr = xStr & " ORDER BY dbo.syscolumns.colorder"
			'検索データの取得
			select case cfMkArraySearchData(xStr,xCnt,xTempKomoku,false)
			case SQL_NG
				call csOutputLogTxt(err.number, "asGetData(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","gdf070")
				call asDisplayMsg(2)
				exit function
			case SQL_DATA_DEL,SQL_DATA_NONE
				call asDisplayMsg(3)
				exit function
			case else
				if xSumCnt>0 then
				'集計項目有り
					xIdx2=0
					Do 
						if xTempKomoku(0,0)=xSumField(0,xIdx2) then
							xOrder = xOrder & ",SUM(" & xTempKomoku(0,0) & ")"
							exit do
						end if
						xIdx2=xIdx2+1
					Loop until xIdx2>=xSumCnt
					if xIdx2>=xSumCnt then
						xOrder = xOrder & "," & xTempKomoku(0,0)
					end if
				else
					xOrder = xOrder & "," & xTempKomoku(0,0)
				end if
			end select
			xTempOrder(xMinIdx)=""
		end if
	next
	if xOrder<>"" then
		xOrder = " ORDER BY " & Mid(xOrder,2)
	end if
	
	xSelKomoku = Mid(xSelKomoku,2)
	if xGroup<>"" then
		xGroup = " GROUP BY " & Mid(xGroup,2)
	end if
	
	xSql = "SELECT " & Mid(xSql,2)
	xSql = xSql & " FROM " & apstrTblNm
	xSql = xSql & xWhere
	xSql = xSql & xGroup
	xSql = xSql & xOrder
		
	xSql = Replace(xSql,"'","$")

    'ダウンロード件数チェック
 	xSql2 = "SELECT COUNT(*)"
	xSql2 = xSql2 & " FROM " & apstrTblNm
	xSql2 = xSql2 & xWhere
    select case cfGetSearchData(xSql2,xCnt,false)
    case SQL_NG
        call csOutputLogTxt(err.number, "afMakeSQL(pop.asp):" & err.Description & "【SQL】" & xSql2, "Error","gdf070")
        call asDisplayMsg(99)
        exit function
    case SQL_DATA_DEL,SQL_DATA_NONE
        call asDisplayMsg(1)
        exit function
    case else
        if xCnt > CSV_LIMIT_COUNT Then
            call asDisplayMsg(4)
            exit function
        end if
    end select  
	
	if len(xSql)>2700 then
		xWhere=xSql
		xCnt = Int(len(xSql)/2700 + 1)
		for xIdx=0 to xCnt
			xSql=Mid(xWhere,xIdx*2700+1,2700)
			xStr = "INSERT INTO WM_CSVﾀﾞｳﾝﾛｰﾄﾞ" 
			xStr = xStr & " (SESSIONID" 
			xStr = xStr & ",作成日時" 
			xStr = xStr & ",SQL文" 
			xStr = xStr & ",企業CD" 
			xStr = xStr & ",処理ﾌﾗｸﾞ" 
			xStr = xStr & ",ID" 
			xStr = xStr & ",ﾃｰﾌﾞﾙ名称" 
			xStr = xStr & ",選択項目"
			xStr = xStr & ") values ("
			xStr = xStr & "'" & apstrSessionID & "'"
			xStr = xStr & ",'" & apstrWkTime & "'"
			xStr = xStr & ",'" & xSql & "'"
			xStr = xStr & "," & Session("ComCd") 
			xStr = xStr & ",0" 
			xStr = xStr & "," & xIdx
			xStr = xStr & ",'" & apstrFileNm & "'"
			xStr = xStr & ",'" & xSelKomoku & "')"
	
			objConn.execute xStr
	
			if err<>0 then
				call csOutputLogTxt(err.number, "asGetData(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","gdf070")
				call asDisplayMsg(99)
				exit function
			end if
		next
	else
		xStr = "INSERT INTO WM_CSVﾀﾞｳﾝﾛｰﾄﾞ" 
		xStr = xStr & " (SESSIONID" 
		xStr = xStr & ",作成日時" 
		xStr = xStr & ",SQL文" 
		xStr = xStr & ",企業CD" 
		xStr = xStr & ",処理ﾌﾗｸﾞ" 
		xStr = xStr & ",ﾃｰﾌﾞﾙ名称" 
		xStr = xStr & ",選択項目"
		xStr = xStr & ") values ("
		xStr = xStr & "'" & apstrSessionID & "'"
		xStr = xStr & ",'" & apstrWkTime & "'"
		xStr = xStr & ",'" & xSql & "'"
		xStr = xStr & "," & Session("ComCd") 
		xStr = xStr & ",0"
		xStr = xStr & ",'" & apstrFileNm & "'"
		xStr = xStr & ",'" & xSelKomoku & "')"
	
		objConn.execute xStr
	
		if err<>0 then
			call csOutputLogTxt(err.number, "asGetData(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","gdf070")
			call asDisplayMsg(99)
			exit function
		end if
	end if
			
	afMakeSQL = true
	
end function



function afExeKick()
'************************************************************************
'*  関数名　　: afExeKick 
'*  版数　　　: 001
'*  機能概要　: Exe起動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/06/21 Ver 001 版数を001とする  by 山村
'*            : 2007/03/20 Ver 7.3.20 エラーログ出力追加  by 飯塚
'************************************************************************
Dim wshShell		'オブジェクト
Dim xCommand	

On error Resume Next

	afExeKick = false
	
	xCommand = right("00000000000000000000" & apstrSessionID,20)	'セッションID
	xCommand = xCommand & apstrWkTime					'更新日付

	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gmf510.exe " & xCommand & ASPIT_TYPE		
	Set wshShell=Nothing

	if err<>0 then
		call csOutputLogTxt(err.number, "asGetData(pop.asp):" & err.Description & "【関数】afExeKick ", "Error","gdf070")
		call asDisplayMsg(11)
		exit function
	end if
	
	afExeKick = true
	
end function
%>

<%
sub asLoopHTML()
'************************************************************************
'*  関数名　　: afMakeSQL 
'*  版数　　　: 001
'*  機能概要　: 選択フィールド名称を取得しSQL文を作成する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/06/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg
Dim xMetaHTML
	
	
	xMetaHTML = "<META HTTP-EQUIV=Refresh CONTENT=10;URL=pop.asp?hidPhase=1&txtFile=" & apstrFileNm & "&hidWkTime=" & Replace(apstrWkTime," ","-") & ">"
	xMsg = "<b><marquee>＜只今、圧縮データ作成中です。しばらくお待ち下さい。＞</marquee></b>"
	
%>	
<body><%=xMetaHTML%>
	<form action="pop.asp" method="POST" name="frmDownLoad" target="_self" onsubmit="return false">
		<table align="center" height="90%" width="100%">
		<tr><td>
			<table WIDTH="90%" ALIGN="center" height="40px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td nowrap bgcolor="Snow">
					<font color="#ff6600"><%=xMsg%></font>
				</td>
			</tr>
			</table>
		</td></tr>
		</table>
	</form>
</body>
<%
end sub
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
'*  更新履歴　: 2006/06/21 Ver 001 版数を001とする  by 山村
'************************************************************************

%>	
<body onload="frmDownLoad.submit();" onunload="ajDisable();">
	<form action="pop.asp" method="POST" name="frmDownLoad" target="_self" onsubmit="return false">
	<table align="center" height="90%" valign="middle">
	<tr>
	<td align="center">
		<strong><font color="red">圧縮ファイルの作成が正常に終了しました。</font></strong><br><br>
		<input type="button" value="閉じる" name="btnClose" onclick="parent.window.close();"></td>
	</tr>
	</table>
		<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
		<input type="hidden" name="txtFile" value="<%=apstrFileNm%>">
		<input type="hidden" name="hidPhase" value="9">
	</form>
</body>
	
<%
end sub
%>
<%
function afChkFile()
'************************************************************************
'*  関数名　　: afChkFile 
'*  版数　　　: 001
'*  機能概要　: exe処理が終了したかどうか確認する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/06/21 Ver 001 版数を001とする  by 山村
'*            : 2007/03/20 Ver 7.3.20 エラーログ出力追加  by 飯塚
'************************************************************************
Dim xTemp()
Dim xCnt

	afChkFile = false
	
	xStr = "SELECT 処理ﾌﾗｸﾞ FROM WM_CSVﾀﾞｳﾝﾛｰﾄﾞ"
	xStr = xStr & " WHERE SESSIONID='" & apstrSessionID & "'"
	xStr = xStr & " AND 作成日時 = '" & apstrWkTime & "'"
	'検索データの取得
	select case cfMkArraySearchData(xStr,xCnt,xTemp,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetData(pop.asp):" & err.Description & "【SQL】" & xStr, "Error","gdf070")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(10)
		exit function
	end select
	if xTemp(0,0) <> "" then
		apFlg = cint(xTemp(0,0))
	else
		apFlg = 0
	end if
	
	afChkFile = true
	
end function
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
'*  更新履歴　: 2006/06/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xKoshin
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm			'ダウンロード対象ファイル名
Dim objBASP
Dim Buffer
Dim FSO				'FileSystemObject

'On error resume next

	afCSVDL=false

	xKoshin = Replace(Replace(Replace(apstrWkTime,"/",""),":","")," ","")
	ReadDirectory = "c:\tempcab\" & ccur(apstrSessionID) & xKoshin & "\"
	FileNm = apstrFileNm & ".cab"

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
'*  更新履歴　: 2006/06/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xKoshin
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FSO				'FileSystemObject

	
	afExtFile = false 
	
	xKoshin = Replace(Replace(Replace(apstrWkTime,"/",""),":","")," ","")
	ReadDirectory = "c:\tempcab\" & ccur(apstrSessionID) & xKoshin & "\"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(ReadDirectory & apstrFileNm & ".cab") then
		exit function
	end if
	
	afExtFile = true 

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
'*  更新履歴　: 2006/06/21 Ver 001 版数を001とする  by 山村
'*            : 2017/04/06 Ver 17.4.6 DL件数チェック追加 by 樋野
'************************************************************************
Dim xMsg

	select case pErr
	case 1
		xMsg = "対象データはありませんでした"
	case 2
		xMsg = "ダウンロードする項目が選択されていません"
	case 3
		xMsg = "ダウンロード対象テーブル『" & apstrTblNm & "』が存在しません<br>システム管理者へご連絡ください"
	case 4
		xMsg = "出力件数が多すぎます。絞込条件を再入力してください"
	case 9
		xMsg = "検索条件の指定が誤っている可能性があります<br>条件を再度ご確認ください"
	case 10
		xMsg = "CABファイルの作成に失敗しました"
	case 11
		xMsg = "プログラムの呼出に失敗しました"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body onunload="ajDisable();">
	<table width="100%" height="90%">
	<tr><td align="center" valign="center">
		<strong><font color="red"><%=xMsg%></font></strong><br><br>
		<input type="button" value="閉じる" name="btnClose" onclick="parent.window.close();">
	</td></tr></table>
</body>
</html>
<%
	
end sub
%>