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
'*  ファイル名  : meisai.asp
'*  機能概要    : 買掛締対象仕入先表示
'*  備考        :
'*  更新履歴    : 2004/03/26 Ver 001 版数を001とする  by 山村
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.document.imgExec.removeAttribute("disabled");
	parent.fraCommand.document.imgExec.src="../images/jikko.gif";
}

//締実行中のコマンド画面の変更処理
function afCommandRedrawNone()
{
	parent.fraCommand.document.imgKensaku.setAttribute("disabled", true);
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraCommand.document.imgExec.setAttribute("disabled", true);
	parent.fraCommand.document.imgExec.src="../images/jikko_disable.gif";
}

//全行チェック
function afSentakuChecked(apFlg)
{
	var jIdx = 1;
	if (frmMeisai.hidRecCnt.value==0){
		frmMeisai.chkShime.checked = apFlg;}
	else{
		for(jIdx=0;jIdx<=frmMeisai.hidRecCnt.value;jIdx++){
			frmMeisai.chkShime[jIdx].checked = apFlg;}
	}
}

//-->
</script>
</head>
<%

Dim aplngKigyoCd	'ﾛｸﾞｲﾝ企業
Dim apselKigyoCd	'選択企業(FC登録先企業)
Dim apselShime		'選択締日
Dim apstrShiire()	'締対象仕入先
Dim apstrMonth		'締対象年月
	
	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call Main()
			'DB切断
			call cfCloseDatabase
		end if
	end if
		
sub Main()
	
	aplngKigyoCd = Session("WK_ComCD")
	apselKigyoCd = Request("selKigyo")
	apselShime   = Request("selShime")
	apstrMonth	 = Request("selYear") & "/" & cfZeroFmt(cint(Request("selMonth")),2)

	select case cstr(Request("hidPhase"))
	case "1"
		if Not(afSetShime()) then exit sub
		if Not(afGetShiiresaki()) then exit sub
	case else
		if Not(afGetShiiresaki()) then exit sub
	end select
		
End sub
%>

<%
function afSetShime()
'************************************************************************
'*  関数名　　: afSetShime() 
'*  版数　　　: 001
'*  機能概要　: 締対象仕入先設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/30 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xTaisyo
Dim xIdx
Dim wshShell		'オブジェクト
	
	afSetShime=false

	xTaisyo = split(Request("chkShime"),",")
	
	for xIdx=0 to ubound(xTaisyo) 
		xSql = " INSERT INTO WS_FC買掛締め (FCｵｰﾅｰ企業CD,企業CD,仕入先CD,締年月)"
		xSql = xSql & " VALUES (" 
		xSql = xSql & aplngKigyoCd & "," & left(Trim(xTaisyo(xIdx)),8) 
		xSql = xSql & "," & right(Trim(xTaisyo(xIdx)),8) & ",'" & apstrMonth & "')"
		
		objConn.execute xSql
	next
	Set wshShell = Server.CreateObject("WScript.Shell")
	wshShell.Run SERVER_EXEPATH & "gkf170.exe " & cfZerofmt(aplngKigyoCd,8) & Request("rdoSort") & ASPIT_TYPE  & Session("LogonID") 
	Set wshShell=Nothing
	
	afSetShime=true
	
end function
%>

<%
function afGetShiiresaki()
'************************************************************************
'*  関数名　　: afGetShiiresaki() 
'*  版数　　　: 001
'*  機能概要　: 対象仕入先取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/26 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp
Dim xSql
Dim xZenMonth	'締対象年月の前月

	xZenMonth = left(DateAdd("m",-1,apstrMonth & "/01"),7)

	afGetShiiresaki=false
	
	xSql = " SELECT M_企業仕入先.企業CD,M_企業.企業略称,M_企業仕入先.仕入先CD,M_仕入先.仕入先略称"
	xSql = xSql & ",CASE WHEN M_企業仕入先.締日=99 THEN '末日' ELSE convert(varchar,M_企業仕入先.締日) END"
	xSql = xSql & ",WK_買掛締.締年月日,WK_買掛締結果.処理ﾒｯｾｰｼﾞ,WK_買掛締処理.締年月,WK_買掛締結果.処理ｽﾃｰﾀｽ"
	xSql = xSql & ",WK_買掛本締.買掛締年月日,WK_買掛締状況.処理ﾒｯｾｰｼﾞ"
	xSql = xSql & " FROM (SELECT M_店舗仕入先選択.企業CD,M_店舗仕入先選択.仕入先CD FROM M_店舗仕入先選択 "
	xSql = xSql & "		  INNER JOIN (SELECT 企業CD,店舗CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ") WK_FCマスタ"
	xSql = xSql & "         ON WK_FCマスタ.企業CD=M_店舗仕入先選択.企業CD"
	xSql = xSql & "		   AND WK_FCマスタ.店舗CD=M_店舗仕入先選択.店舗CD"
	xSql = xSql & "		  GROUP BY M_店舗仕入先選択.企業CD,M_店舗仕入先選択.仕入先CD) M_店舗仕入先選択"
	xSql = xSql & " INNER JOIN M_企業仕入先 "
	xSql = xSql & "  ON M_店舗仕入先選択.企業CD=M_企業仕入先.企業CD"
	xSql = xSql & " AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN M_企業 "
	xSql = xSql & "  ON M_店舗仕入先選択.企業CD=M_企業.企業CD"
	xSql = xSql & " LEFT JOIN M_仕入先 "
	xSql = xSql & "  ON M_店舗仕入先選択.仕入先CD=M_仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,仕入先CD,MAX(買掛締年月日) AS 締年月日 FROM S_FC買掛締F"
	xSql = xSql & "			   WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd 
	xSql = xSql & "			   GROUP BY 企業CD,仕入先CD) AS WK_買掛締"
	xSql = xSql & "  ON M_店舗仕入先選択.企業CD=WK_買掛締.企業CD"
	xSql = xSql & " AND M_店舗仕入先選択.仕入先CD=WK_買掛締.仕入先CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,仕入先CD,処理ﾒｯｾｰｼﾞ,処理ｽﾃｰﾀｽ FROM WS_FC買掛締め管理"
	xSql = xSql & "			   WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & " AND left(締年月日,7) IN "
	xSql = xSql & "           (SELECT left(締年月日,7) FROM WS_FC買掛締め管理 AS WK_締年月 "
	xSql = xSql & "            WHERE WS_FC買掛締め管理.FCｵｰﾅｰ企業CD=WK_締年月.FCｵｰﾅｰ企業CD "
	xSql = xSql & "            AND WS_FC買掛締め管理.企業CD=WK_締年月.企業CD AND WS_FC買掛締め管理.仕入先CD=WK_締年月.仕入先CD"
	xSql = xSql & "            AND WK_締年月.処理ｽﾃｰﾀｽ<>2)"
	xSql = xSql & "			   GROUP BY 企業CD,仕入先CD,処理ﾒｯｾｰｼﾞ,処理ｽﾃｰﾀｽ) AS WK_買掛締状況"
	xSql = xSql & "  ON M_店舗仕入先選択.企業CD=WK_買掛締状況.企業CD"
	xSql = xSql & " AND M_店舗仕入先選択.仕入先CD=WK_買掛締状況.仕入先CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,仕入先CD,処理ﾒｯｾｰｼﾞ,処理ｽﾃｰﾀｽ FROM WS_FC買掛締め管理"
	xSql = xSql & "			   WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & " AND left(締年月日,7)='" & apstrMonth & "') AS WK_買掛締結果"
	xSql = xSql & "  ON M_店舗仕入先選択.企業CD=WK_買掛締結果.企業CD"
	xSql = xSql & " AND M_店舗仕入先選択.仕入先CD=WK_買掛締結果.仕入先CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,仕入先CD,締年月 FROM WS_FC買掛締め"
	xSql = xSql & "			   WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ") AS WK_買掛締処理"
	xSql = xSql & "  ON M_店舗仕入先選択.企業CD=WK_買掛締処理.企業CD"
	xSql = xSql & " AND M_店舗仕入先選択.仕入先CD=WK_買掛締処理.仕入先CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,仕入先CD,買掛締年月日 FROM S_買掛締F"
	xSql = xSql & "			   WHERE Left(買掛締年月日,7)='" & apstrMonth & "') AS WK_買掛本締"
	xSql = xSql & "  ON M_店舗仕入先選択.企業CD=WK_買掛本締.企業CD"
	xSql = xSql & " AND M_店舗仕入先選択.仕入先CD=WK_買掛本締.仕入先CD"

	if left(Request("selShime"),8)<>"NOSELECT" then
		xSql = xSql & " WHERE M_企業仕入先.締日 IN (" & Request("selShime") & ")"
	end if
	if Request("selKigyo")<>"0" then
		if Request("selShime")<>"NOSELECT" then
			xSql = xSql & " AND M_企業仕入先.企業CD=" & Request("selKigyo")
		else
			xSql = xSql & " WHERE M_企業仕入先.企業CD=" & Request("selKigyo")
		end if
	end if
	xSql = xSql & " GROUP BY M_企業仕入先.企業CD,M_企業.企業略称,M_企業仕入先.仕入先CD,M_仕入先.仕入先略称,M_企業仕入先.締日,WK_買掛締状況.処理ﾒｯｾｰｼﾞ"
	xSql = xSql & ",WK_買掛本締.買掛締年月日,WK_買掛締.締年月日,WK_買掛締結果.処理ﾒｯｾｰｼﾞ,WK_買掛締処理.締年月,WK_買掛締結果.処理ｽﾃｰﾀｽ"
	if Request("rdoSort")="1" then
		xSql = xSql & " ORDER BY M_企業仕入先.企業CD,M_企業仕入先.仕入先CD"
	else
		xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD,M_企業仕入先.企業CD"
	end if
	'検索データの取得
'	Response.Write xsql
	select case cfMkArraySearchData(xSql,xTemp,apstrShiire,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit function
	case else
	'HTML文作成
		call asEditHTML
	end select	

	afGetShiiresaki=true
	
End function
%>


<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/03/26 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xKey
Dim xchkOnCnt
Dim xBgColor
Dim xFoColor
Dim xStatus
Dim xchkHTML
Dim xBiko
Dim xOnload
Dim xMeta

Const COL_KIGYOCD=0
Const COL_KIGYONM=1
Const COL_SIIRECD=2
Const COL_SIIRENM=3
Const COL_SHIMEDAY=4
Const COL_SHIME=5
Const COL_MSG=6
Const COL_STATUS=8
Const COL_STATUS2=7
Const COL_HONSIME=9
Const COL_NEWMSG=10

	xOnload="CommandRedrawOK();"
	xMeta=""
	for xIdx=0 to ubound(apstrShiire,2)
		if not isNull(apstrShiire(COL_STATUS2,xIdx)) then
			xOnload = "afCommandRedrawNone();"
			xMeta ="<META HTTP-EQUIV=Refresh CONTENT=10;URL='meisai.asp?selKigyo=" & Request("selKigyo") & "&selShime=" & Request("selShime") & "&selYear=" & Request("selYear") & "&selMonth=" & Request("selMonth") & "&rdoSort=" & Request("rdoSort") & "'>"
			exit for
		end if
	next
%>

<body onload="<%=xOnload%>">
	<center>
	<%=xMeta%>
	<form action="meisai.asp" method="post" target="_self" name="frmMeisai">
<%	if xMeta="" then	%>
	<table WIDTH="100%" height="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td noWrap ALIGN="Right">
				<input type="button" value="全件選択" name="btnChecked_All" style="WIDTH: 90px" onclick="afSentakuChecked(true);"></td>
			<td width="10px"></td>
			<td noWrap ALIGN="Left">
				<input type="button" value="全件選択解除" name="btnChecked_None" style="WIDTH: 90px" onclick="afSentakuChecked(false);"></td>
<%	else	%>
	<table WIDTH="50%" height="26px" BORDER="1" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td noWrap ALIGN="center" bgcolor="<% = BUYING_TABLE_FIELD %>"><b><font color="red"><marquee>締実行中です。10秒おきに更新されます</marquee></font></b></td>
<%	end if	%>
		</tr>
	</table>
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" 
	 bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
		<tr height="20px" ALIGN="center" bgcolor="<% = BUYING_TABLE_TITLE %>">
			<td noWrap width="45px"><font color="white">選択</font></td>
			<td noWrap width="300px"><font color="white">仕入先</font></td>
<%	if Request("rdoSort")="2" then	%>
			<td noWrap width="200px"><font color="white">企業</font></td>
<%	end if	%>
			<td noWrap width="50px"><font color="white">種類</font></td>
			<td noWrap width="50px"><font color="white">締日</font></td>
			<td noWrap width="240x"><font color="white">備考</font></td>	</tr>
<%
	xKey="0"
	xchkOnCnt=-1
	for xIdx=0 to ubound(apstrShiire,2)
		if apstrShiire(COL_STATUS,xIdx)="1" then 
		'締処理中
			xBiko = "<marquee>" & apstrShiire(COL_MSG,xIdx) & "</marquee>"
			xStatus = "処理中"
			xBgColor = "BlanchedAlmond"
			xFoColor = "blue"
			xchkHTML = "&nbsp;"
		else
			if apstrShiire(COL_SHIME,xIdx)>=apstrMonth then
			'締済
				xBiko = apstrShiire(COL_MSG,xIdx)
				xStatus = "締済"
				xBgColor = "DarkGray"
				xFoColor = "white"
				xchkHTML = "&nbsp;"
			else
				if not isNull(apstrShiire(COL_STATUS2,xIdx)) and isNull(apstrShiire(COL_STATUS,xIdx)) then
				'他月処理中
					xStatus = "処理中"
					xBiko = apstrShiire(COL_STATUS2,xIdx) & "月度処理中"
					xBgColor = BUYING_TABLE_FIELD
					xFoColor = "black"
					xchkHTML = "&nbsp;"
				else
					if isNull(apstrShiire(COL_HONSIME,xIdx)) then 
					'FCｻﾞｰ未締
						xBiko = "企業(FCｻﾞｰ)の買掛締が未実行です"
						xStatus = ""
						xBgColor = "PaleGoldenrod"
						xFoColor = "black"
						xchkHTML = "&nbsp;"
					else	
						if isNull(apstrShiire(COL_SHIME,xIdx)) or left(apstrShiire(COL_SHIME,xIdx),7) = left(Format(Dateadd("m",-1,apstrMonth & "/01"),"yyyy/mm/dd"),7) then
						'初回締(締履歴無し)
							xBiko = apstrShiire(COL_MSG,xIdx)
							xStatus = ""
							xBgColor = BUYING_TABLE_FIELD
							xFoColor = "black"
							if xMeta<>"" then
								xchkHTML = "&nbsp;"
							else
								xchkHTML = "<input type='checkbox' value='" & cfZeroFmt(ccur(apstrShiire(COL_KIGYOCD,xIdx)),8) & cfZeroFmt(ccur(apstrShiire(COL_SIIRECD,xIdx)),8) & "' name='chkShime'>"
								xchkOnCnt=xchkOnCnt+1
							end if
						else
							'前月締未実行
							xBiko = "前月の締が未実行です"
							xStatus = "前無"
							xBgColor = "PaleGoldenrod"
							xFoColor = "black"
							xchkHTML = "&nbsp;"
						end if
					end if
				end if
			end if
		end if
		if cstr(xKey)<>cstr(apstrShiire(COL_KIGYOCD,xIdx)) and Request("rdoSort")="1" then	
		'企業優先%>
		<tr height="20px" bgcolor="Tan">
			<td noWrap ALIGN="left" colspan="5"><%= cfSetSpace(apstrShiire(COL_KIGYONM,xIdx)) %></td>
<%		end if	%>
		<tr height="20px" bgcolor="<% = xBgColor %>">
			<td noWrap ALIGN="center"><%=xchkHTML%></td>
			<td noWrap ALIGN="left"><font color="<%=xFoColor%>"><%= cfSetSpace(apstrShiire(COL_SIIRENM,xIdx)) %></font></td>
<%	if Request("rdoSort")="2" then	'仕入先優先%>
			<td noWrap ALIGN="left"><font color="<%=xFoColor%>"><%= cfSetSpace(apstrShiire(COL_KIGYONM,xIdx)) %></font></td>
<%	end if	%>
			<td noWrap ALIGN="center"><font color="<%=xFoColor%>"><%= cfSetSpace(xStatus) %></td>
			<td noWrap ALIGN="center"><font color="<%=xFoColor%>"><%= cfSetSpace(apstrShiire(COL_SHIMEDAY,xIdx)) %></font></td>
			<td noWrap ALIGN="left"><font color="<%=xFoColor%>"><%= cfSetSpace(xBiko) %></font></td>

<%		xKey=apstrShiire(COL_KIGYOCD,xIdx)
	next%>
		<input type="hidden" name="hidRecCnt" value="<%=xchkOnCnt%>">
		<input type="hidden" name="selKigyo" value="<%=Request("selKigyo")%>">
		<input type="hidden" name="selShime" value="<%=Request("selShime")%>">
		<input type="hidden" name="selYear" value="<%=Request("selYear")%>">
		<input type="hidden" name="selMonth" value="<%=Request("selMonth")%>">
		<input type="hidden" name="rdoSort" value="<%=Request("rdoSort")%>">
		<input type="hidden" name="hidPhase" value="0">
		</form>
	</table>
	</center>
<%
end sub
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名      : Sub asErrorHTML() 
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2004/03/26 Ver 001 版数を001とする  by 山村
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
Dim xMsg

	select case cint(pErrCd)
	case SQL_DATA_NONE
		xMsg = "検索データはありませんでした"
	case SQL_NG
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
	'HTML作成
%>

<script Language="JavaScript">
<!--
parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif";
parent.fraCommand.document.imgExec.setAttribute("disabled", true);
parent.fraCommand.document.imgExec.src="../images/jikko_disable.gif";
//-->
</script>

<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>

</body>
</html>

<%
end sub
%>

