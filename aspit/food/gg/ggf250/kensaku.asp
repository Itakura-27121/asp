<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2003/10/29 Ver 3.10.29 新規作成  by 山村
'*              : 2005/01/25 発注分類『選択なし』に伴う修正 By:Motono
'*              : 2008/09/08 Rev.8.9.8 棚卸単位機能対応/閉店店舗対応 by M.Iiduka
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}	

//-->
</script>


<%
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード

Dim agstrHacchuTbl()					'発注分類保存配列
Dim agintHacchuCnt						'発注分類保存配列・件数
Dim agstrHaccyuFlg
Dim agstrGyotaiHacchuTbl()				'業態発注分類保存配列
Dim agintGyotaiHacchuCnt				'業態発注分類保存配列・件数
Dim agstrGHaccyuFlg
Dim agstrTenpoTbl()						'店舗保存配列
Dim agintTenpoCnt						'店舗保存配列・件数
Dim agstrTenpoFlg
Dim agstrGyotaiTbl()					'業態保存配列
Dim agintGyotaiCnt						'業態保存配列・件数
Dim agstrGyotaiFlg
Dim agstrChikuTbl()						'地区保存配列
Dim agintChikuCnt						'地区保存配列・件数
Dim agstrChikuFlg
Dim agstrBumonTbl()						'部門保存配列
Dim agintBumonCnt						'部門保存配列・件数
Dim agstrBumonFlg
Dim agstrDaiTbl()						'大分類保存配列
Dim agintDaiCnt							'大分類保存配列・件数
Dim agstrDaiFlg
Dim agstrChuTbl()						'中分類保存配列
Dim agintChuCnt							'中分類保存配列・件数
Dim agstrChuFlg
Dim agintError							'エラー処理コード
Dim agintTenpoKbn						'店舗区分
Dim agintPhase							'フェーズ
Dim agstrSysDate						'日付
Dim agstrSKanshiDate				    '日付(操作監視履歴用)
Dim agintBumonFlg						'部門存在ﾌﾗｸﾞ
Dim agstrDateF							'決算日より求めた月度初日
Dim agstrDateT						    '決算日より求めた月度最終日

Dim agMsgFlg							'Waitﾒｯｾｰｼﾞﾌﾗｸﾞ

	call asMain()

	call csOpenTenpoSubWin()
	
	'DB切断
	call cfCloseDatabase()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 002
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		agintError = 99
		call asDisplayMsg
		exit sub
	end if
	
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agintPhase = Request("hidPhase")
	agstrSysDate = Request("hidSysDate")
	agstrSKanshiDate = Request("hidSKanshiDate")
	agintTenpoKbn = Request("hidTenpoKbn")
	
	select case agintPhase
	case "1"	'CAB作成待ち
		call asCreateCab()
		call asWaitHTML()
		exit sub		
	case "2"	'CAB作成待ち
		if afChkCab() then
			agintPhase = 9
		else
			if cint(agMsgFlg)<>9 then
				call asWaitHTML()
			else
				agintError = 10
				call asDisplayMsg
			end if
			exit sub
		end if
	case "9"
		call afCabDL() 
		exit sub
	end select

	'店舗マスタより店舗区分取得
	if Not (afGetTenpoKbn()) then
		call asDisplayMsg
		exit sub
	end if

	'検索条件の業態データ取得
	if Not (afGetGyotai()) then
		call asDisplayMsg
		exit sub
	end if
	
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asDisplayMsg
		exit sub
	end if

	'検索条件の地区データ取得
	if Not (afGet_Chiku()) then
		call asDisplayMsg
		exit sub
	end if

	'検索条件の大分類/中分類データ取得
	if Not (afGetBunrui()) then
		call asDisplayMsg
		exit sub
	end if

	'検索条件の部門データ取得
	if Not (afGet_Bumon()) then
		call asDisplayMsg
		exit sub
	end if

	'検索条件の発注分類データ取得
	if not (afGetHacchu()) then
		if agintError = 99 then
			call asDisplayMsg
			exit sub
		end if
	end if
	
	'検索条件の業態発注分類データ取得
	if not (afGetGyotaiHacchu()) then
		if agintError = 99 then
			call asDisplayMsg
			exit sub
		end if
	end if
	
	if agintTenpoKbn = "1" then
		cgstrSecondValueNm	= "valHacchu"									'発注分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtHacchu"									'発注分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntHacchu"									'発注分類リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrTenpoTbl,cgintFirst)							'配列セット(店舗)
		call csMoveArray(agstrHacchuTbl,cgintSecond)						'配列セット(発注分類)
		call csMakeSecondArray(agstrHaccyuFlg,agintTenpoCnt,0,0,1,2)		'Java配列セット
		call csResetSel
				
		cgstrSecondValueNm	= "valGyotaiHacchu"								'業態発注分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtGyotaiHacchu"								'業態発注分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntGyotaiHacchu"								'業態発注分類リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrGyotaiTbl,cgintFirst)							'配列セット(業態)
		call csMoveArray(agstrGyotaiHacchuTbl,cgintSecond)					'配列セット(業態発注分類)
		call csMakeSecondArray(agstrGHaccyuFlg,agintGyotaiCnt,0,0,1,2)		'Java配列セット
		call csResetSel
				
		cgstrSecondValueNm	= "valBumon"									'部門リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtBumon"									'部門リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntBumon"									'部門リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrTenpoTbl,cgintFirst)							'配列セット(部門)
		call csMoveArray(agstrBumonTbl,cgintSecond)							'配列セット(部門)
		call csMakeSecondArray(agstrBumonFlg,agintTenpoCnt,0,0,1,2)			'Java配列セット
		call csResetSel
	end if

	cgstrSecondValueNm	= "valChuBunrui"									'中分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtChuBunrui"									'中分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntChuBunrui"									'中分類リスト大分類毎カウント JAVA格納配列名
	call csMoveArray(agstrDaiTbl,cgintFirst)								'配列セット(大分類)
	call csMoveArray(agstrChuTbl,cgintSecond)								'配列セット(中分類)
	call csMakeSecondArray(agstrChuFlg,agintDaiCnt,0,0,1,2)					'Java配列セット
	call csResetSel
							
	call csChgSecondListValue()

	'JAVA文作成
	call asEditJAVA
	
	'HTML作成
	call asMakeHTML
	
End Sub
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
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xDir
Dim ReadDirectory	'読み込みファイル格納ディレクトリ
Dim FileNm			'ダウンロード対象ファイル名
Dim FSO				'FileSystemObject
Dim xHikisu
Dim wshShell		'オブジェクト
Dim xTenpo
Dim xHBunrui
Dim xBumon
Dim xChiku
Dim xDai
Dim xChu
Dim xBumonFlg

	xDir = agstrSysDate & Session.SessionID
	ReadDirectory = RDF_DIR & xDir & "\"
	FileNm = agstrSysDate & ".cab"

	Set FSO = CreateObject("Scripting.FileSystemObject")

	If NOT FSO.FolderExists(RDF_DIR & xDir) Then
		FSO.CreateFolder(RDF_DIR & xDir)	'ディレクトリの作成
	End If	
	
	set FSO = nothing

	xTenpo = right("0000" & Request("selTenpoList"),4)
	if Request("selBumon")="NOSELECT" then
		xBumon = "0000"
	else
		xBumon = right("0000" & Request("selBumon"),4)
	end if
	
	if Request("selHacchu")="NOSELECT" then
		xHBunrui = "0000"
	else
		xHBunrui = right("0000" & Request("selHacchu"),4)
	end if
	if Request("selChikuList")="NOSELECT" then
		xChiku = "0000"
	else
		xChiku = right("0000" & Request("selChikuList"),4)
	end if
	if Request("selDaiList")="NOSELECT" then
		xDai = "0000"
	else
		xDai = right("0000" & Request("selDaiList"),4)
	end if
	if Request("selChuList")="NOSELECT" then
		xChu = "0000"
	else
		xChu = right("0000" & Request("selChuList"),4)
	end if
	if Request("rdoBumon") = "" then
		xBumonFlg = 2
	else
		xBumonFlg = Request("rdoBumon")
	end if
	'引数 (条件:接続環境 1,企業CD 8,部門/店舗 1,業態/店舗 1,業態CD/店舗CD 4,部門CD 4,地区CD 4,業態発注分類CD/発注分類CD 4,大分類CD 4,中分類CD 4,店舗区分 1,CABファイル名 14,フォルダ名)
	xHikisu = ASPIT_TYPE & right("00000000" & Session("WK_ComCD"),8) & xBumonFlg & Request("rdoJyoken") & xTenpo & xBumon & xChiku & xHBunrui & xDai & xChu & agintTenpoKbn & agstrSysDate & ReadDirectory
'∞∞∞∞∞ デバック用 ∞∞∞∞∞∞∞
'Response.Write xHikisu
'Response.end
'∞∞∞∞∞ デバック用 ∞∞∞∞∞∞∞
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "ggf250.exe " & xHikisu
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

On error resume next

	afChkCab = true

	xDir = agstrSysDate & Session.SessionID
	ReadDirectory = RDF_DIR & xDir & "\"
	FileNm = agstrSysDate & ".cab"
	Set FSO = CreateObject("Scripting.FileSystemObject")
	if not FSO.FileExists(RDF_DIR & xDir & "\cab.Txt") then
		agMsgFlg = 2
	else	
		agMsgFlg = 1
	end if
	if not FSO.FileExists(ReadDirectory & FileNm) then
		afChkCab = false
	end if
	if FSO.FileExists(RDF_DIR & xDir & "\non_data.Txt") then
		agMsgFlg = 9
		FSO.deleteFile RDF_DIR & xDir & "\non_data.Txt"
		FSO.deletefolder RDF_DIR & xDir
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

On error resume next

	afCabDL=false
	
	xDir = agstrSysDate & Session.SessionID
	ReadDirectory = RDF_DIR & xDir & "\"
	FileNm = agstrSysDate & ".cab"
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	
	if not FSO.FileExists(ReadDirectory & FileNm) then
		agintPhase=1
		set FSO = nothing
		call asCreateCab()
		call asWaitHTML()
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
sub asWaitHTML()
'************************************************************************
'*  関数名      : asWaitHTML 
'*  機能概要    : 待ちウィンドウのHTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2003/10/21 Ver 001 版数を001とする  by 山村
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No7 by 吉村
'************************************************************************
Dim sMsg

	'操作監視履歴(検索開始)
	agstrSKanshiDate = cfSetDatetime()   'システム日付
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSKanshiDate)
	end if

	select case agMsgFlg
	case "1"
		sMsg = "<font color=blue>＜只今、対象データを圧縮中です＞"
	case else
		sMsg = "<font color=red>＜只今、対象データの取得中です＞"
	end select
%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<META HTTP-EQUIV="Refresh" CONTENT="10;URL=kensaku.asp?hidPhase=2&hidSysDate=<%=agstrSysDate%>&hidSKanshiDate=<%=agstrSKanshiDate%>">
<link rel="StyleSheet" type="text/css" href="ss_null.css">
</HEAD>

<body bgcolor=transparent>
	<form action="kensaku.asp" method="POST" name="frmDownLoad" target="_self" onsubmit="return false">
		<table  width="100%" height="100%"><tr><td valign="middle" align="center">
		<font color=red>注）データ量により10分以上かかる場合があります。</font>
		<table WIDTH="350px" height="25px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
				<b><marquee><%=sMsg%></font></marquee></b>
			</td></tr>
		</table>
		</td></tr></table>
	</form>
<%
end sub
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx

	if agintPhase="9" then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,agstrSKanshiDate)
		end if
%>
	<body onload="parent.fraCommand.afDisabled_Off();afChangeTenpo();csChgSecondListValue(frmKensaku.selChuList,frmKensaku.selDaiList.selectedIndex,null,true,true,valChuBunrui,txtChuBunrui,cntChuBunrui);frmKensaku.submit();" onunload="asWindowChk();">
<%	else	
		agstrSysDate = FORMAT(now,"yyyymmdd") & FORMAT(now,"hhnnss")
		agintPhase=1
%>

	<!--HTML本文開始-->
	<body onload="parent.fraCommand.afDisabled_Off();afChangeTenpo();csChgSecondListValue(frmKensaku.selChuList,frmKensaku.selDaiList.selectedIndex,null,true,true,valChuBunrui,txtChuBunrui,cntChuBunrui);" onunload="asWindowChk();">
<%
	end if
%>
	<!--検索条件ヘッダ-->
	<table  height="100%" width="100%" align=center>
	<tr><td align="center">
	<form action="kensaku.asp" method="POST" name="frmKensaku" target="_self" onsubmit="return false">
		<table WIDTH="380px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>" align=center>
	<% if agintBumonFlg="1" then	%>	
		<tr height=22>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">作成単位</font></td>
		<td NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" nowrap colspan="2">
			<input type="radio" value="1" name="rdoBumon" checked>部門
			<input type="radio" value="2" name="rdoBumon">店舗
		</td></tr>
	<%	end if	%>
		<tr height=22>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">検索条件</font></td>
		<td NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" nowrap colspan="2">
			<%if agintTenpoKbn = "1" then%>
			<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(3);if(window.subWin){window.subWin.close();}" checked>業態
			<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(4);">店舗
			<%else%>
			<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(6);" checked>業態
			<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(7);">店舗
			<%end if%>
		</td></tr>
		<!--店舗名-->
	<%if agintTenpoKbn = "1" then%>
		<tr height=24>
			<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white" id="idTenpoNm">業態</font>
			</td>
			<td NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" nowrap WIDTH="215px">
				<select name="selTenpoList" style="WIDTH:215px" onchange="afChangeTenpo();" onfocus="afChangeTenpo();">
				<%call csMakeList(agstrGyotaiTbl,0,1,null,false,agintGyotaiCnt)%>
				</select>
			</td>
			<td bgcolor="<% = GG_TABLE_FIELD %>" align="center" id="idSearchTenpo">&nbsp;</td></tr>
	<%else%>
			<input type="hidden" name="selTenpoList" value="<%=aglngTenpoCd%>" >
	<% end if %>
	<% if agintBumonFlg="1" then	%>	
		<!--部門-->
		<tr>
			<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">部門</font></td>
			<td NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" nowrap colspan="2">
			<select name="selBumon" style="WIDTH: 215px" size=1>
				<%call csMakeList(agstrBumonTbl,1,2,null,true,agintBumonCnt)%>
			</select>
		</td></tr>	
	<%	end if	%>
	<!--発注分類-->
		<tr>
			<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">発注分類</font></td>
			<td NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" nowrap colspan="2">
		<%if agintTenpoKbn <> "1" then%>
			<div id="TenpoID">
		<% end if %>
			<select name="selHacchu" style="WIDTH: 215px" size=1>
				<OPTION selected value=0>選択なし</OPTION>
				<%for xIdx = 0 to agintGyotaiHacchuCnt-1%>
					<option value=<% = agstrGyotaiHacchuTbl(1,xIdx) %>><% = agstrGyotaiHacchuTbl(2,xIdx) %></option>
				<%next%>
			</select>
		<%if agintTenpoKbn <> "1" then%>
			</div>
		<% end if %>
		</td></tr>	
	<%if agintTenpoKbn = "1" then%>
		<tr height=24>
			<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white">地区</font>
			</td>
			<td NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" nowrap WIDTH="215px" colspan="2">
				<select name="selChikuList" style="WIDTH:215px" onchange="" onfocus="">
				<%call csMakeList(agstrChikuTbl,0,1,null,true,agintChikuCnt)%>
				</select>
			</td></tr>
	<% end if %>
	<tr height=24>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white" >大分類</font></td>
		<td NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" nowrap WIDTH="215px" colspan="2">
			<select name="selDaiList" style="WIDTH:215px" onchange="csChgSecondListValue(frmKensaku.selChuList,frmKensaku.selDaiList.selectedIndex,null,true,true,valChuBunrui,txtChuBunrui,cntChuBunrui);">
			<%call csMakeList(agstrDaiTbl,0,1,null,true,agintDaiCnt)%>
			</select></td></tr>
	<tr height=24>
		<td bgcolor="<% = GG_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white" >中分類</font></td>
		<td NOWRAP bgcolor="<% = GG_TABLE_FIELD %>" nowrap WIDTH="215px" colspan="2">
			<select name="selChuList" style="WIDTH:215px" >
			</select></td></tr>
	</table><br>
	<%if agintTenpoKbn = "1" then%>
		<Input type="button" value="入力リセット" 
			onclick="reset();afChangeJyoken(3);csChgSecondListValue(frmKensaku.selChuList,frmKensaku.selDaiList.selectedIndex,null,true,true,valChuBunrui,txtChuBunrui,cntChuBunrui);if(window.subWin){window.subWin.close();}" 
			id=button1 name=button1>
	<%else%>
		<Input type="button" value="入力リセット" onclick="reset();afChangeJyoken(6);csChgSecondListValue(frmKensaku.selChuList,frmKensaku.selDaiList.selectedIndex,null,true,true,valChuBunrui,txtChuBunrui,cntChuBunrui);" id=button2 name=button2>
	<%end if%>
		<input type="hidden" name="hidPhase" value="<%=agintPhase%>">
		<input type="hidden" name="hidSysDate" value="<%=agstrSysDate%>">
		<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn%>">

	</form>
	</td></tr></table>	
</body>
</html>
<%
End Sub
%>

<%
function afGet_Bumon()
'************************************************************************
'*  関数名　　	 : function afGet_Bumon() 
'*  版数　　　	 : 001
'*  機能概要　	 : 部門取得
'*  引数　　　	 : 無し
'*  戻り値　　	 : 無し
'*  備考　　　	 :
'*  更新履歴　    : 2003/10/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 

	afGet_Bumon = false
	
	'M_部門を取得
	'SQL文	
	xSql = "SELECT DISTINCT 0,right('0000' + CONVERT(varchar,(部門CD)),4),部門名称 FROM M_部門 " _
		 & "inner JOIN  M_企業 ON  M_部門.企業CD = M_企業.企業CD " _
		 & "inner JOIN  M_店舗 ON  M_部門.企業CD = M_店舗.企業CD AND M_部門.店舗CD = M_店舗.店舗CD " _
		 & "WHERE M_部門.企業CD = " & aglngKigyoCd & " GROUP BY right('0000' + CONVERT(varchar,(部門CD)),4),部門名称 " _
	     & "UNION SELECT DISTINCT M_部門.店舗CD,right('0000' + CONVERT(varchar,(部門CD)),4),部門名称 FROM M_部門 " _
		 & "inner JOIN  M_企業 ON  M_部門.企業CD = M_企業.企業CD " _
		 & "inner JOIN  M_店舗 ON  M_部門.企業CD = M_店舗.企業CD AND M_部門.店舗CD = M_店舗.店舗CD " _
		 & "WHERE M_部門.企業CD = " & aglngKigyoCd & " ORDER BY 1,2 " 

	'検索データの取得
	agstrBumonFlg = cfMkArraySearchData(xSql,agintBumonCnt,agstrBumonTbl,false)

	select case agstrBumonFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		agintBumonFlg=0
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGet_Bumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
		agintError=99
		exit function
	case else
		agintBumonFlg=1
	end select	
		
	if (agintTenpoKbn = "1") then
	'本部
		afGet_Bumon = true
		exit function
	else
	'店舗
		xSql = "SELECT DISTINCT M_部門.店舗CD,right('0000' + CONVERT(varchar,(部門CD)),4),部門名称 FROM M_部門 " _
			 & "inner JOIN  M_企業 ON  M_部門.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_店舗 ON  M_部門.企業CD = M_店舗.企業CD AND M_部門.店舗CD = M_店舗.店舗CD " _
			 & "WHERE M_部門.企業CD = " & aglngKigyoCd & " and M_部門.店舗CD = " & aglngTenpoCd _
			 & " ORDER BY M_部門.店舗CD,right('0000' + CONVERT(varchar,(部門CD)),4)"
	end if
	
	'検索データの取得
	agstrBumonFlg = cfMkArraySearchData(xSql,agintBumonCnt,agstrBumonTbl,false)
			 
	select case agstrBumonFlg
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGet_Bumon(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
		agintError=99
		exit function
	end select	
	
	afGet_Bumon = true
	
end function
%>

<%
function afGet_Chiku()
'************************************************************************
'*  関数名　　	 : function afGet_Chiku() 
'*  版数　　　	 : 001
'*  機能概要　	 : 部門取得
'*  引数　　　	 : 無し
'*  戻り値　　	 : 無し
'*  備考　　　	 :
'*  更新履歴　    : 2003/10/31 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 

	afGet_Chiku = false
	
	'M_部門を取得
	'SQL文	
	xSql = "Select 地区CD,地区名称 from M_地区 where 企業CD=" & aglngKigyoCd 
	
	'検索データの取得
	agstrChikuFlg = cfMkArraySearchData(xSql,agintChikuCnt,agstrChikuTbl,false)
			 
	select case agstrChikuFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGet_Chiku(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
		agintError=99
		exit function
	case else
	end select	
	
	afGet_Chiku = true
	
end function
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗区分 " _
		 & "FROM M_店舗 " _
		 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
		 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(xSql,agintTenpoKbn,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
		agintError = 99
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>

<%
function afGetBunrui()
'************************************************************************
'*  関数名　　: afGetBunrui() 
'*  版数　　　: 001
'*  機能概要　: 分類マスタ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetBunrui = false
	
	'大分類マスタからデータ取得
	xSql = " SELECT 大分類CD,大分類名称 " _
		 & " FROM M_大分類 " _
		 & " WHERE M_大分類.企業CD = " & aglngKigyoCd _
		 & " ORDER BY 大分類CD " 
	
	agstrDaiFlg = cfMkArraySearchData(xSql,agintDaiCnt,agstrDaiTbl,false)
	select case agstrDaiFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
		agintError = 99
		exit function
	end select

	'中分類マスタからデータ取得
	xSql = " SELECT 大分類CD,中分類CD,中分類名称 " _
		 & " FROM M_中分類 " _
		 & " WHERE M_中分類.企業CD = " & aglngKigyoCd _
		 & " ORDER BY 大分類CD,中分類CD " 
			 
	agstrChuFlg = cfMkArraySearchData(xSql,agintChuCnt,agstrChuTbl,false)
	select case agstrChuFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetBunrui(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
		agintError = 99
		exit function
	end select
	
	afGetBunrui = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'*　　　    　: 2008/09/08 Rev.8.9.8 閉店店舗対応 by M.Iiduka
'************************************************************************
Dim xSql
Dim xTemp
Dim xTempData()
Dim apstrTempDay
Dim apstrMonth

	afGetTenpo= false
	
	if (agintTenpoKbn = "1") then '【本部】 
	
		'本日月度の最終日取得(決算日より求める)
		xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
		select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
			agintError = 99
			exit function
		end select

		apstrTempDay=cfSetDatetime

		call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(1,0),apstrMonth)	'月度取得
		call csGetGetudoDate(apstrMonth,xTempData(0,0),xTempData(1,0),agstrDateF,agstrDateT) '月度開始日取得
	
		'店舗マスタからデータ取得
		xSql = "SELECT 0,'選択なし' " _
			 & "FROM M_企業 " _
			 & "WHERE M_企業.企業CD = " & aglngKigyoCd & " " _
		     & "UNION SELECT M_店舗.店舗CD,M_店舗.店舗名称 " _
			 & "FROM M_店舗 " _
	         & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD " _
	         & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
	         & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "_
	         & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) " _
	         & " ELSE '9999/99/99' END)>='" & agstrDateF & "' " _
			 & "ORDER BY 1 "
		
		agstrTenpoFlg = cfMkArraySearchData(xSql,agintTenpoCnt,agstrTenpoTbl,false)
		select case agstrTenpoFlg
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
			agintError = 99
			exit function
		end select
	else
		agintTenpoCnt = 1
		redim agstrTenpoTbl(1,0)
		agstrTenpoTbl(0,0) = aglngTenpoCd
		agstrTenpoTbl(1,0) = ""
		agstrTenpoFlg = SQL_SUCCESS
	end if
	
	afGetTenpo= true
	
End function
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: function afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetGyotai= false
	
	'業態マスタからデータ取得
	if (agintTenpoKbn = "1") then
	'本部
		xSql = "SELECT 0,'選択なし' " _
			 & "FROM M_企業 " _
			 & "WHERE M_企業.企業CD = " & aglngKigyoCd & " " _
		     & "UNION SELECT M_業態.業態CD,M_業態.業態名称 " _
			 & "FROM M_業態 " _
			 & "WHERE M_業態.企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY 1 "
	else
	'店舗
		xSql = "SELECT M_業態.業態CD,M_業態.業態名称 FROM M_業態 " _
			 & "inner join M_店舗 on M_業態.企業CD = M_店舗.企業CD " _
			 & " and M_業態.業態CD = M_店舗.業態CD " _
			 & "WHERE M_業態.企業CD = " & aglngKigyoCd & " " _
			 & " and M_店舗.店舗CD = " & aglngTenpoCd & " ORDER BY M_業態.業態CD"
	end if
		
	agstrGyotaiFlg = cfMkArraySearchData(xSql,agintGyotaiCnt,agstrGyotaiTbl,false)
	select case agstrGyotaiFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGyotai(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
		agintError = 99
		exit function
	case SQL_SUCCESS

	end select
	
	afGetGyotai= true
	
End function
%>

<%
function afGetHacchu()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 002
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'*　　　    　: 2005/01/25 発注分類『選択なし』に伴う修正 By:Motono
'************************************************************************
Dim xSql

	afGetHacchu = false
	
	if (agintTenpoKbn = "1") then
	'本部
		xSql = "SELECT DISTINCT 0,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
			 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
			 & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " AND (M_発注分類.使用区分=0 or M_発注分類.使用区分=2) " _
			 & "GROUP BY right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 " _
		     & "UNION SELECT DISTINCT M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
			 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
			 & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " AND (M_発注分類.使用区分=0 or M_発注分類.使用区分=2) " _
			 & "ORDER BY 1,2 " 
	else
	'店舗
		xSql = "SELECT DISTINCT M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_発注分類 " _
			 & "inner JOIN  M_企業 ON  M_発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_店舗 ON  M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD " _
			 & "WHERE M_発注分類.企業CD = " & aglngKigyoCd & " and M_発注分類.店舗CD = " & aglngTenpoCd _
			 & "AND (M_発注分類.使用区分=0 or M_発注分類.使用区分=2) " _
			 & "ORDER BY M_発注分類.店舗CD,right('0000' + CONVERT(varchar,(発注分類CD)),4)"
	end if
	agstrHaccyuFlg = cfMkArraySearchData(xSql,agintHacchuCnt,agstrHacchuTbl,false)
	select case agstrHaccyuFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetHacchu(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
		agintError = 99
		exit function
	end select
	
	afGetHacchu = true
	
End function
%>

<%
function afGetGyotaiHacchu()
'************************************************************************
'*  関数名　　: function afGetGyotaiHacchu() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'*　　　    　: 2005/01/25 発注分類『選択なし』に伴う修正 By:Motono
'************************************************************************
Dim xSql

	afGetGyotaiHacchu = false
	
	if (agintTenpoKbn = "1") then
	'本部
		xSql = "SELECT DISTINCT 0,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
			 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
			 & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd _
			 & "AND (M_業態発注分類.使用区分=0 or M_業態発注分類.使用区分=2) " _
			 & "GROUP BY right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 " _
		     & "UNION SELECT DISTINCT M_業態発注分類.業態CD,right('0000' + CONVERT(varchar,(発注分類CD)),4),発注分類名称 FROM M_業態発注分類 " _
			 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
			 & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd & " AND (M_業態発注分類.使用区分=0 or M_業態発注分類.使用区分=2) " _
			 & "ORDER BY 1,2 "
	else
	'店舗
		xSql = "SELECT DISTINCT M_業態発注分類.業態CD,発注分類CD,発注分類名称 FROM M_業態発注分類 " _
			 & "inner JOIN  M_企業 ON  M_業態発注分類.企業CD = M_企業.企業CD " _
			 & "inner JOIN  M_店舗 ON  M_業態発注分類.企業CD = M_店舗.企業CD AND M_業態発注分類.業態CD = M_店舗.業態CD " _
			 & "inner JOIN  M_業態 ON  M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD " _
			 & "WHERE M_業態発注分類.企業CD = " & aglngKigyoCd  & " and M_店舗.店舗CD = " & aglngTenpoCd _
			 & "AND (M_業態発注分類.使用区分=0 or M_業態発注分類.使用区分=2) " _
			 & "ORDER BY M_業態発注分類.業態CD,M_業態発注分類.発注分類CD"	
	end if
	agstrGHaccyuFlg = cfMkArraySearchData(xSql,agintGyotaiHacchuCnt,agstrGyotaiHacchuTbl,false)
	select case agstrGHaccyuFlg
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetGyotaiHacchu(list.asp):" & err.Description & "【SQL】" & xSql, "Error","ggf250")
		agintError = 99
		exit function
	end select
	
	afGetGyotaiHacchu = true
	
End function
%>

<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'*　　　    　: 2008/09/08 Rev.8.9.8 閉店店舗対応 by M.Iiduka
'************************************************************************
dim apIdx               '添字
dim apIdy               '添字
dim apstrData           '
Dim apintI
%>
<script Language="JavaScript">
<!--

var xIdx;										//添字
var xWkData;									//ＷＫ領域
var xStr;										//文字格納領域
var xTenpoKbn = <%=agintTenpoKbn%>;				//店舗区分
var xGyotaiCnt = <%=agintGyotaiCnt%>;			//業態件数
var xTenpoCnt = <%=agintTenpoCnt%>;				//店舗件数
var xaryGyotaiData = new Array(xGyotaiCnt);		//業態テーブル
var xaryTenpoData = new Array(xTenpoCnt);		//店舗テーブル
var xKigyoCd									//企業CD

	//業態テーブル確保
	for (xIdx = 0; xIdx<=xGyotaiCnt; xIdx++){
		xaryGyotaiData[xIdx] = new Array(1);
	}
	<%
	for apIdx = 0 to 1 step 1
		for apIdy = 0 to agintGyotaiCnt - 1 step 1
			apstrData = agstrGyotaiTbl(apIdx,apIdy)
			%>
				xaryGyotaiData[<%=apIdx%>][<%=apIdy%>] = "<%=apstrData%>";
			<%
		next
	next
	%>
	
	//店舗テーブル確保
	for (xIdx = 0; xIdx<=xTenpoCnt ; xIdx++){
		xaryTenpoData[xIdx] = new Array(1);
	}
	<%
	for apIdx = 0 to 1 step 1
		for apIdy = 0 to agintTenpoCnt - 1 step 1
			apstrData = agstrTenpoTbl(apIdx,apIdy)
			%>
				xaryTenpoData[<%=apIdx%>][<%=apIdy%>] = "<%=apstrData%>";
			<%
		next
	next
	%>

//初期処理
function afInnerHTML()
{
	if (xTenpoKbn == "1"){
		afChangeJyoken(3);}
	else{
		afChangeJyoken(5);}
}
	
//検索条件変更
function afChangeJyoken(apintFlg)
{
	switch(Number(apintFlg)){
	case 3:
		frmKensaku.selTenpoList.length = 0;
		frmKensaku.selTenpoList.length = Number(xGyotaiCnt);
		if (Number(xGyotaiCnt) > 0){
			for (xIdx=0;xIdx<=Number(xGyotaiCnt) - 1;xIdx++){
				frmKensaku.selTenpoList[xIdx].value = xaryGyotaiData[0][xIdx];
				frmKensaku.selTenpoList[xIdx].text = xaryGyotaiData[1][xIdx];
			}
		}
		idSearchTenpo.innerHTML="　";
		idTenpoNm.innerHTML="業態";
		afChangeTenpo();
		break;
	case 4:
		frmKensaku.selTenpoList.length = 0;
		frmKensaku.selTenpoList.length = Number(xTenpoCnt);
		if (Number(xTenpoCnt) > 0){
			for (xIdx=0;xIdx<=Number(xTenpoCnt) - 1;xIdx++){
				frmKensaku.selTenpoList[xIdx].value = xaryTenpoData[0][xIdx];
				frmKensaku.selTenpoList[xIdx].text = xaryTenpoData[1][xIdx];
			}
		}
		xKigyoCd = <%=aglngKigyoCd%>
		if (xTenpoKbn == "1"){
			sStr = "<INPUT type='button' value='店舗検索' name=btnSearchTenpo style='HEIGHT: 22px; WIDTH: 90px' "
			sStr = sStr + "onclick=csOpenTenpoSubWinS('frmKensaku.selTenpoList',xKigyoCd,'<%=agstrDateF%>','afChangeTenpo()')>"
			idSearchTenpo.innerHTML = sStr;
		}else{
			idSearchTenpo.innerHTML="　";
		}
		idTenpoNm.innerHTML="店舗";
		afChangeTenpo();
		break;
	case 5:
		break;
	case 6:
		sStr = "<select name='selHacchu' style='WIDTH: 215px' size=1>"
		sStr = sStr + "<OPTION selected value=0>選択なし</OPTION>"
		<%for apintI=0 to agintGyotaiHacchuCnt-1%>
			sStr = sStr + "<option value=<% = agstrGyotaiHacchuTbl(1,apintI) %>><% = agstrGyotaiHacchuTbl(2,apintI) %></option>";
		<%next%>
		sStr = sStr + "</select>"
		TenpoID.innerHTML  = sStr;
		document.frmKensaku.selTenpoList.value=<%=agstrGyotaiTbl(0,0)%>;
		break;
	case 7:
		sStr = "<select name='selHacchu' style='WIDTH: 215px' size=1>"
		sStr = sStr + "<OPTION selected value=0>選択なし</OPTION>"
		<%for apintI=0 to agintHacchuCnt-1%>
			sStr = sStr + "<option value=<% = agstrHacchuTbl(1,apintI) %>><% = agstrHacchuTbl(2,apintI) %></option>";
		<%next%>
		sStr = sStr + "</select>"
		TenpoID.innerHTML= sStr;
		document.frmKensaku.selTenpoList.value=<%=agstrTenpoTbl(0,0)%>;
		break;
	}
	<% if agintTenpoKbn = "0" then %>
		document.frmKensaku.selTenpoList.value=<%=aglngTenpoCd%>;
	<% end if %>
}


//店舗・業態変更
function afChangeTenpo()
{
	<%if agintTenpoKbn = "1" then%>
		if (frmKensaku.rdoJyoken[0].checked == true){
			<%if agintBumonFlg=1 then %>
				csChgSecondListValue(frmKensaku.selBumon,0,null,false,true,valBumon,txtBumon,cntBumon);
			<%end if %>
				csChgSecondListValue(frmKensaku.selHacchu,frmKensaku.selTenpoList.selectedIndex,null,false,true,valGyotaiHacchu,txtGyotaiHacchu,cntGyotaiHacchu);
		}else{
			<%if agintBumonFlg=1 then %>
				csChgSecondListValue(frmKensaku.selBumon,frmKensaku.selTenpoList.selectedIndex,null,false,true,valBumon,txtBumon,cntBumon);
			<%end if %>
			csChgSecondListValue(frmKensaku.selHacchu,frmKensaku.selTenpoList.selectedIndex,null,false,true,valHacchu,txtHacchu,cntHacchu);
		}					
	<%end if %>
}

//-->
</script>
<%
End Sub
%>

<%
Sub asDisplayMsg()
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg
Dim apintIdx

	select case agintError
	case 10
		apstrMsg = "ダウンロード対象データはありませんでした"
		if agintError <> 99 then
			'操作監視履歴(検索終了)
			if PG_KANSHI="ON" then
				call cfSrchWriteEndLog(false,agstrSKanshiDate)
			end if
		end if
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body>
	<table width=100% height=100%>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>
</html>
<%
	
end sub
%>
