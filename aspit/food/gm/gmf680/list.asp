<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/05 Ver 001 版数を001とする  by 田代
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//検索範囲From＆Toのチェック
function ChkFromTo()
{	
	//全角から半角へ変更(txtFrom)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(txtFrom)
	<% csIsNumeric "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(txtTo)
	<% csIsNumeric "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	return true;
}

// 選択時に科目CDをコマンド画面のフォーム(hidKamokuCd,hidHojyoKamokuCd)に送る
function asDataSend(apintKamokuCd,apintHojyoKamokuCd)
{
	//明細表示用
	frmMeisai.hidKamokuCd.value = apintKamokuCd;
	frmMeisai.hidHojyoKamokuCd.value = apintHojyoKamokuCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//-->
</script>

<%
	call csSetCookie
	
	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agstrKensakuNm			'検索条件名称
	Dim agstrKamokuData()		'検索結果データ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintHyoujiKensu		'表示件数
	Dim agintKamokuCd			'科目CD
	Dim aglngKigyoCd			'企業CD
	
	'メイン
	call asMain

	call csSetCookie
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	aglngKigyoCd = Session("wk_ComCD")
	
	'表示件数
	agintHyoujiKensu = cint(Request("selHyoujiKensuList"))
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then			
		
		'SQL文
		xStr = "SELECT 科目CD,科目名称 FROM M_科目"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd 
	    xStr = xStr & " AND 集計区分 = 0"
		xStr = xStr & " AND 経費区分 = 1"
		xStr = xStr & " ORDER BY 科目CD"

		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrKamokuData,True)
	
		select case agintResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asDisplayMsg(1)
			exit sub
		case SQL_NG
		'DBエラー時処理
			call asDisplayMsg(9)
			exit sub
		case else
		'HTML文作成
			call asEditHTML_KamokuM
		end select

		'HTML文作成
		%>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font>
				</td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">名称</font>
				</td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
				</td>
			</tr>
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
		 onclick=" if (ChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSerch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		</form>
		</center>		
		
		</body>
		</html>

		<%
		exit sub
	end if
		
	'補助科目CD
	aglngFrom = Request("txtFrom")
	if aglngFrom="" then
		aglngFrom = 0
	end if
	aglngTo = Request("txtTo")
	if aglngTo="" then
		aglngTo = 9999
	end if
	
	'初期検索範囲設定
	'科目CD
	if Request("selKamokuList")="NOSELECT" then
		agintKamokuCd = ""
	else
		agintKamokuCd = Request("selKamokuList")
	end if	
	
	'科目名
	agstrKensakuNm = Request("txtKana")
	
	'Where条件分作成
	xWhere = ""
	if agintKamokuCd <> "" then
		xWhere = " M_補助科目.科目CD = " & agintKamokuCd
	end if
	if xWhere <> "" then
		xWhere = xWhere & " AND M_補助科目.補助科目CD >= " & aglngFrom & " and M_補助科目.補助科目CD <= " & aglngTo
	else
		xWhere = " M_補助科目.補助科目CD >= " & aglngFrom & " and M_補助科目.補助科目CD <= " & aglngTo
	end if  
	if agstrKensakuNm <> "" then
		xWhere = xWhere & " AND M_補助科目.補助科目名称 LIKE '%" & agstrKensakuNm & "%'" 
	end if
	
	'SQL文
	xStr = "SELECT M_補助科目.科目CD,M_補助科目.補助科目CD,M_補助科目.補助科目名称,M_科目.科目名称 " & _
		   "FROM M_補助科目,M_科目 " & _
		   "WHERE M_補助科目.企業CD = " & aglngKigyoCd & " AND " & xWhere & " " & _
		   "AND M_科目.科目CD=M_補助科目.科目CD AND M_科目.企業CD=M_補助科目.企業CD " & _
	       "ORDER BY M_補助科目.科目CD,M_補助科目.補助科目CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call  asDisplayMsg(10)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call  asDisplayMsg(20)
	case SQL_NG
	'DBエラー時の処理
		call  asDisplayMsg(99)
	case else
	'HTML文作成
		call asEditHTML
	end select
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agintResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="selKamokuList" value="<% = agintKamokuCd %>">
		<input type="hidden" name="txtKana" value=<% = agstrKensakuNm %>></FORM>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: asKekkaTbl 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
Dim apintIndx 
Dim apintKamokuCd
	%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="27%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="73%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">名称</font></td></tr>
			<form action method="post" name="frmList">
	<%
	apintIndx = 0
	apintKamokuCd=99999
	Do until apintIndx > ubound(agstrTblData,2) 
		if clng(apintKamokuCd)<>clng(agstrTblData(0,apintIndx)) then
			apintKamokuCd=clng(agstrTblData(0,apintIndx))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2><%=agstrTblData(3,apintIndx)%></td>
		</tr>
		<% else %>	
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--メニューグループCD-->
			<td align="right">
			<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(1,apintIndx)%>);frmMeisai.submit();"><% = agstrTblData(1,apintIndx) %></a></td>
			<!--メニューグループ名称-->
			<td>
			<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(1,apintIndx)%>);frmMeisai.submit();"><% = agstrTblData(2,apintIndx) %></a></td>
		</tr>
		<%
		 apintIndx = apintIndx + 1
		end if
	Loop
	%>
	</table>
	</form>
<!--明細表示-->
<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidKamokuCd"> 
	<input type="hidden" name="hidHojyoKamokuCd">  
</form>

	<%
end sub
%>

<%
Sub asEditHTML_KamokuM()
'************************************************************************
'*  関数名　　: asEditHTML_KamokuM
'*  版数　　　: 001
'*  機能概要　: 科目CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
Dim apintIndx 
	'検索結果データ表示
	%>
	<center>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();">
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
	<td ALIGN="center"><font color="white">補助科目検索</font></td>
	</tr>
	</table>

	<table WIDTH="240px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
<%	
			for apintIndx=5 to 25 step 5
				if apintIndx=cint(agintHyoujiKensu) then
%>
					<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
<%
				else
%>
					<option value="<%=apintIndx%>"><%=apintIndx%></option>
<%
				end if
			next
%>
				</select>
				<font color="black">件</font></td></tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">科目名称</font></td>
			<td NOWRAP align="center" WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="10" id="KamokuList" name="selKamokuList" style="WIDTH:160px" ALIGN="center">
				<option value="NOSELECT" selected >選択なし </option>
				<%
				apintIndx = 0
				Do until apintIndx > ubound(agstrKamokuData,2)  
				%>
					<option value="<% = agstrKamokuData(0,apintIndx) %>"><% = agstrKamokuData(1,apintIndx) %></option>
				<%		
					 apintIndx = apintIndx + 1
				Loop
				%>
				</select></td></tr>
<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/05 Ver 001 版数を001とする  by 田代
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "科目マスタに該当データがありません"
	case 9
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case 10
		apstrMsg = "検索データはありませんでした"
	case 20
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
	if apintMsgCd < 10 then
%>
		<script language="JavaScript">
		<!--
		function Display_HTML()
		{
			parent.location.href="data_none.asp?xMsg=<%=apstrMsg%>";
		}
		-->
		</script>
		<body onload="Display_HTML();">
		</body>
		</html>
<%	
	else
%>
		<body>
			<center>
			<strong><font color="red"><%=apstrMsg%></font></strong>
			<p>
			<form action="list.asp" method="post" name="frmMeisai" target="fraList">
				<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
				<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></center>
		</body>
		</html>
<%
	end if
	
end sub
%>

