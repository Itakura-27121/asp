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
'*  機能概要    : 仕入先情報の明細画面を作成
'*  備考        :
'*  更新履歴    : 2004/02/16 Ver 001 版数を001とする  by 山村
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
}

//-->
</script>
</head>

<%

Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agintKensakuHoko	'検索方向
	
Dim agintHyojiKensu		'表示件数
Dim agintJyouken		'検索条件
	
Dim aglngKigyoCd		'企業CD
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agstrUserId			'ﾕｰｻﾞｰID

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if
	
Sub asMain()
'************************************************************************
'*  関数名　　: asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	
	agintJyouken = Request("rdoJyoken")						'検索条件
	agintHyojiKensu = Request("selKensu")					'表示件数

	agintKensakuHoko = Request("hidKensakuHoukou")			'検索方向
	agintRcdNum		= cint(Request("hidRcdNumber"))

	agstrUserId  = Session("LogonID")						'ﾕｰｻﾞｰID
	aglngKigyoCd = Session("Wk_ComCD")						'企業コード
	agstrSessionID	= Session.SessionID						'セッションID
		
	if not (afGetData()) then exit sub
	
end sub
%>


<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/02/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql		'SQL
	
	xSql = " SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称,M_企業仕入先.締日"
	xSql = xSql & ",M_買掛ｺﾝﾄﾛｰﾙ.区分,M_買掛ｺﾝﾄﾛｰﾙ.日数,M_買掛ｺﾝﾄﾛｰﾙ.日付"
	xSql = xSql & ",M_企業.企業略称,WM_企業買掛設定.区分,WM_企業買掛設定.日数,WM_企業買掛設定.日付"
	xSql = xSql & ",WK_買掛締.締日"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " LEFT JOIN M_買掛ｺﾝﾄﾛｰﾙ"
	xSql = xSql & " ON M_企業仕入先.企業CD=M_買掛ｺﾝﾄﾛｰﾙ.企業CD"  
	xSql = xSql & " AND M_企業仕入先.仕入先CD=M_買掛ｺﾝﾄﾛｰﾙ.仕入先CD"  
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql & " ON M_企業仕入先.企業CD=M_企業.企業CD"  
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_買掛ｺﾝﾄﾛｰﾙ WHERE 仕入先CD=0) WM_企業買掛設定"
	xSql = xSql & " ON M_企業仕入先.企業CD=WM_企業買掛設定.企業CD"  
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,仕入先CD,MAX(買掛締年月日) AS 締日 FROM S_買掛締F"
	xSql = xSql & "            WHERE 企業CD=" & aglngKigyoCd & " GROUP BY 企業CD,仕入先CD) WK_買掛締"
	xSql = xSql & " ON M_企業仕入先.企業CD=WK_買掛締.企業CD"  
	xSql = xSql & " AND M_企業仕入先.仕入先CD=WK_買掛締.仕入先CD"  
	xSql = xSql & " WHERE M_企業仕入先.企業CD=" & aglngKigyoCd 
	xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD" 
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(xSql,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,false)
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(3)	
		exit function	
	case SQL_NG
		call asDisplayMsg(99)	
		exit function	
	case else
		'HTML文作成
		call asEditHTML
	end select
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xButtonNext
Dim xButtonBack
Dim xShime
Dim xSyosai
Dim xSettei
Dim xOkDay
Dim xShimeNextDay
Dim xNextDay

Const CON_SHIIRECD = 0
Const CON_SHIIRENM = 1
Const CON_SHIME = 2
Const CON_KBN = 3
Const CON_DAY = 4
Const CON_DATE = 5
Const CON_KIGYONM = 6
Const CON_KKBN = 7
Const CON_KDAY = 8
Const CON_KDATE = 9
Const CON_SHIMEDAY = 10

'HTML作成
%>
<script language="JavaScript">
<!--
function MovePage(xNum)
{
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidRcdNumber.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmMeisai.submit();
}

function ajUpdate(jKeyCd)
{
	frmUpd.hidKeyCd.value=jKeyCd;
	frmUpd.submit();
	return;
}
//-->
</script>

<body OnLoad="CommandRedrawOK();">
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr>
		<td NOWRAP align="center" valign="top"></td>
<%
	'改ページボタン表示判別
	select case agintResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();'>"
	end select

	select case agvalTblData(CON_KKBN,0)
	case "1"
		xSettei="日数指定"
		xSyosai=agvalTblData(CON_KDAY,0) & "日"
		xNextDay=Format(Dateadd("d",-1*cint(agvalTblData(CON_KDAY,0))+1,now),"yyyy/mm/dd")
	case "2"
		xSettei="日付指定"
		xSyosai=agvalTblData(CON_KDATE,0)
		xNextDay=Format(Dateadd("d",1,agvalTblData(CON_KDATE,0)),"yyyy/mm/dd")
	case else
		xSettei="買掛締日"
		xSyosai="&nbsp;"
	end select
	
%>
		<input type="hidden" name="selKensu" value="<% = agintHyojiKensu %>">			<!--表示件数-->
		<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
		<input type="hidden" name="hidRcdNumber" value="<%= agintRcdNum %>">			<!--開始ﾚｺｰﾄﾞ位置-->

		<!-- ボタン表示(ボタン全使用可) -->
		<td width="25%" align="right" nowrap>
		</td>
		<td width="50%" align="center">
			<table align="center" border="0" cellPadding="0" cellSpacing="0" width="100%">
			<tr height="21px">
				<td NOWRAP align="right" width="50%"><%=xButtonBack%></td>
				<td NOWRAP width="250px">
				<table align="center" border="1" cellPadding="0" cellSpacing="0" width="100%">
				<tr height="21px">
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width="100%" border="1">
					<font color="white">件数：</font>
					<font color="white"><strong><% = agintRcdCnt %></strong></font>
					<font color="white">件（</font>
					<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
					<%for xIdx=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
						if xIdx = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
							%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
						else
							%><option value="<%=xIdx%>"><%=xIdx%></option><%
						end if
					next%></select>
					<font color="white"> / <% = (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu) %>ページ）
					</font></td></tr></table></td>
				<td NOWRAP align="left" width="50%"><%=xButtonNext%></td></tr>
			</table></td>
		<td width="25%" align="left" nowrap>
		</td></tr>
	</table>

	<!--見出し・明細部-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px">
		<td width="80px" align="center"><font color="white">仕入先CD</font></td>
		<td width="250px" align="center"><font color="white">仕入先名</font></td>
		<td width="50px" align="center"><font color="white">締日</font></td>	
		<td width="70px" align="center"><font color="white">制御方法</font></td>	
		<td width="80px" align="center"><font color="white">詳細設定</font></td>	
		<td width="200px" align="center"><font color="white">修正可能日付【<%=Format(now,"yyyy/mm/dd")%>現在】</font></td>	
		</tr>
	<tr height="20px" bgcolor="#ffb466">
		<!--企業名-->
		<td align="left" colspan="3" >&nbsp;
			<a href="#" onclick="ajUpdate(0);"><%=agvalTblData(CON_KIGYONM,0)%></a></td>
		<!--設定-->
		<td align="center"><%=xSettei%></td>
		<!--設定詳細-->
		<td align="left"><%=xSyosai%></td>
		<td align="left">&nbsp;</td>
		</tr>
<%
	for xIdx =0 to ubound(agvalTblData,2)
		if agvalTblData(CON_SHIME,xIdx)="99" then
			xShime="末日"
		else
			xShime=agvalTblData(CON_SHIME,xIdx)
		end if
		if agvalTblData(CON_SHIMEDAY,xIdx)<>"" then
		    if right(agvalTblData(CON_SHIMEDAY,xIdx),2)="99" then
				xShimeNextDay = Format(Dateadd("m",1,left(agvalTblData(CON_SHIMEDAY,xIdx),8) & "01"),"yyyy/mm/dd")
			else
				xShimeNextDay = Format(Dateadd("d",1,agvalTblData(CON_SHIMEDAY,xIdx)),"yyyy/mm/dd")
			end if
		else
			xShimeNextDay=""
		end if
		select case agvalTblData(CON_KBN,xIdx)
		case "0"
			xSettei="買掛締日"
			xSyosai="&nbsp;"
			if xShimeNextDay="" then
				xOkDay=""
			else
				xOkDay=xShimeNextDay & " 以降"
			end if
		case "1"
			xSettei="日数指定"
			xSyosai=agvalTblData(CON_DAY,xIdx) & "日"
			xOkDay=Format(Dateadd("d",-1*cint(agvalTblData(CON_DAY,xIdx))+1,now),"yyyy/mm/dd")
			if xOkDay<xShimeNextDay then
				xOkDay = xShimeNextDay
			end if
			xOkDay = xOkDay + " 以降"
		case "2"
			xSettei="日付指定"
			xSyosai=agvalTblData(CON_DATE,xIdx)
			xOkDay=Format(Dateadd("d",1,agvalTblData(CON_DATE,xIdx)),"yyyy/mm/dd")
			if xOkDay<xShimeNextDay then
				xOkDay = xShimeNextDay
			end if
			xOkDay = xOkDay + " 以降"
		case else
			xSettei="&nbsp;"
			xSyosai="&nbsp;"
			xOkDay=xNextDay
			if xOkDay<xShimeNextDay then
				xOkDay = xShimeNextDay
			end if
			if xOkDay = "" then
				xOkDay = "&nbsp;"
			else
				xOkDay = xOkDay + " 以降"
			end if
		end select
%>
	<tr height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<!--仕入先CD-->
		<td align="right"><% = agvalTblData(CON_SHIIRECD,xIdx) %>
			<input type="hidden" name="hidKeyCd" value="<% = agvalTblData(CON_SHIIRECD,xIdx) %>"></td>
		<!--仕入先名-->
		<td align="left">
			<a href="#" onclick="ajUpdate(<% = agvalTblData(CON_SHIIRECD,xIdx) %>);"><% = cfSetSpace(agvalTblData(CON_SHIIRENM,xIdx)) %></a></td>
		<!--締日-->
		<td align="center"><% = xShime %></td>
		<!--設定-->
		<td align="center"><%=xSettei%></td>
		<!--設定詳細-->
		<td align="left"><%=xSyosai%></td>
		<!--制御日付-->
		<td align="left"><%=xOkDay%></td>
		</tr>
<%
	next
%>
	</table>
	</form>
	<form action="update.asp" method="post" name="frmUpd" target="fraUpdate">
		<input type="hidden" name="hidKeyCd">
	</form>
	</center>
	
</body>
</html>

<%
end sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/02/16 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pMsgCd
	case 3
		xMsg = "検索データがありません"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
%>
	
<body onload="CommandRedrawOK();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
</html>
<% 

End sub
%>


