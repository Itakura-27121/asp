<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 科目マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 山本
'*  　　　　　　　: 2002/04/02 Ver 002 集計科目をまとめて表示する by 林田
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索内容のチェック
function afChkSearch()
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
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	return true;
}

//明細表示用
function afDataSend(xCd)
{
	//明細表示用
	frmMeisai.hidKamokuCd.value = xCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//-->
</SCRIPT>

<%
	call csSetCookie
	
	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt				'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu		'表示件数
	Dim agKigyoCd			'企業コード
	
	'メイン
	call asMain

Sub asMain()


	'セッションチェック
	if not cfSessionChk then exit sub
	agKigyoCd=Session("wk_ComCD")
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<BODY onload="document.frmSearch.txtFrom.focus();">
		<CENTER>
			<FORM action="list.asp" method="post" name="frmSearch" target="fraList">
				<INPUT type="hidden" name="hidKensakuHoukou" value="0">
				<INPUT type="hidden" name="hidRcdNumber" value="0">
				<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
				<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
					<TD ALIGN="center"><FONT color=white>科目検索</FONT></TD></TR>
				</table>
				<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
						<font color="white">表示件数</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
						<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
						<%	
						for aglngCnt=5 to 25 step 5
							if aglngCnt=cint(agintHyoujiKensu) then	%>
							<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
							<%else%>
							<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
							<%end if
						next
						%>
						</select>件</td>	</tr>
				<TR>
					<TD NOWRAP WIDTH=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
						<FONT color=white>コード</FONT></TD>
					<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %> >
						<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=4 style="text-align:right">
						～
						<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=4 style="text-align:right"></TD></TR>
				<TR>
					<TD NOWRAP WIDTH=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
						<FONT color=white>名称</FONT></TD>
					<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %> >
					＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊</TD></TR>
				</TABLE>
				<P>
					<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
					 onclick=" if (afChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id=button1 name=button1>
					<INPUT type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id=reset1 name=reset1></FORM></CENTER>
		</BODY>
		</HTML>
		<%
		exit sub
	end if
	

	if Request("txtFrom")="" then
		aglngFrom = 0
	else
		aglngFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngTo = 9999
	else
		aglngTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	
	'ﾃﾞｰﾀ抽出SQL
	call asDataGet
	
'	xStr = "select 科目CD,科目名称 from M_科目 where 企業CD = " & Session("wk_ComCD") & " and "
'	xStr = xStr & " 科目CD >= " & aglngFrom & " and 科目CD <= " & aglngTo
'	if agstrKensakuNm <> "" then
'		xStr = xStr & " and 科目名称 like '%" & agstrKensakuNm & "%'"
'	end if
'	xStr = xStr & " order by 科目CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'エラー時の処理
		call asErrorHTML
	case else
		'ﾚｺｰﾄﾞ件数
		if afGetCount = false then exit sub
		'HTML文作成
		call asEdithtml
	end select
end sub
%>

<%
Sub asDataGet()
'************************************************************************
'*  関数名　　: Sub asDataGet() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ抽出SQL
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 林田
'************************************************************************

	'SQL文
	
	'集計科目
	xStr =  " SELECT 集計科目.科目CD,下位科目.科目CD," & _
			" 下位科目.科目名称,集計科目.科目名称," & _
			" 1 AS 順番" & _
			" FROM" & _
			" (SELECT * FROM M_科目" & _
			" WHERE M_科目.企業CD=" & Session("wk_ComCD") & " AND" & _ 
			" (M_科目.科目CD >= " & aglngFrom & " and M_科目.科目CD <= " & aglngTo & ") AND" & _
			" (M_科目.集計区分=1)"

	if agstrKensakuNm <> "" then
		xStr = xStr & " AND (M_科目.科目名称 like '%" & agstrKensakuNm & "%')"
	end if

	xStr = xStr & _
			" ) 集計科目"

	'科目(集計科目にひもついているもの)
	xStr = xStr & _
			" LEFT JOIN" & _
			" (SELECT * FROM M_科目" & _
			" WHERE M_科目.企業CD=" & Session("wk_ComCD") & " AND" & _ 
			" (M_科目.科目CD >= " & aglngFrom & " and M_科目.科目CD <= " & aglngTo & ") AND" & _
			" (M_科目.集計科目CD<>0) AND	(M_科目.集計区分=0)"

	if agstrKensakuNm <> "" then
		xStr = xStr & " AND (M_科目.科目名称 like '%" & agstrKensakuNm & "%')"
	end if

	xStr = xStr & _
			" ) 下位科目 ON" & _
			" 集計科目.科目CD=下位科目.集計科目CD"

	'科目
	xStr = xStr & _
			" UNION" & _
			" SELECT M_科目.集計科目CD,M_科目.科目CD," & _
			" M_科目.科目名称,null," & _
			" 2 AS 順番" & _
			" FROM M_科目" & _
			" WHERE M_科目.企業CD=" & Session("wk_ComCD") & " AND" & _ 
			" (M_科目.科目CD >= " & aglngFrom & " and M_科目.科目CD <= " & aglngTo & ") AND" & _
			" (M_科目.集計科目CD=0) AND (M_科目.集計区分<>1)"

	if agstrKensakuNm <> "" then
		xStr = xStr & " AND (M_科目.科目名称 like '%" & agstrKensakuNm & "%')"
	end if

	xStr = xStr & _
			" ORDER BY 順番,集計科目.科目CD,下位科目.科目CD"

End Sub
%>

<%
Function afGetCount()
'************************************************************************
'*  関数名　　: Function afGetCount() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ抽出SQL
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintValue

	afGetCount = false

	'SQL文
	'件数を求める
	xStr =  " SELECT COUNT(科目CD)" & _
			" FROM M_科目" & _
			" WHERE M_科目.企業CD=" & Session("wk_ComCD") & " AND" & _ 
			" (M_科目.科目CD >= " & aglngFrom & " and M_科目.科目CD <= " & aglngTo & ")" 

	if agstrKensakuNm <> "" then
		xStr = xStr & " AND (M_科目.科目名称 like '%" & agstrKensakuNm & "%')"
	end if

	Select Case cfGetSearchData(xStr,apintValue,true)
	case SQL_NG
	'ｴﾗｰ
		call asErrorHTML
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		aglngTotalData = 0
		call asNullHTML
		exit function
	case SQL_SUCCESS
		aglngTotalData = apintValue
	end select

	afGetCount = true

End Function
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agstrResultFlg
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
	
	if agstrResultFlg <> BUTTON_NONE then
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
		<input type="hidden" name="txtKana" value=<% = agstrKensakuNm %>></FORM>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'*  　　　　　: 2002/04/02 Ver 002 集計科目をまとめて表示する by 林田
'************************************************************************
Dim apintKamokuCd
	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %> height=15px>
			<FONT color=white>件数：</FONT>
			<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
			<FONT color=white>
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)</FONT></TD></TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<TD width=50px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
		<TD width=190px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>科目名称</FONT></TD></TR>
	<%
	aglngCnt = 0
	apintKamokuCd=99999
	Do until aglngCnt > ubound(agstrTblData,2) 
		if clng(apintKamokuCd)<>clng(agstrTblData(0,aglngCnt)) then
			apintKamokuCd=clng(agstrTblData(0,aglngCnt))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2>
			<!--科目名称-->
			<% if cfSetSpace(agstrTblData(3,aglngCnt)) = "　" then %>
				<%=cfSetSpace(agstrTblData(3,aglngCnt))%>
			<% else %>
				<a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt) %>);frmMeisai.submit();">
				<% = agstrTblData(0,aglngCnt) %></a>
				<a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt) %>);frmMeisai.submit();">
				<% = agstrTblData(3,aglngCnt) %></a>
			<% end if %>
			<% '集計科目のみのときの対応
				If (aglngCnt < ubound(agstrTblData,2) AND _
					cfSetSpace(agstrTblData(2,aglngCnt)) = "　") then
					if clng(apintKamokuCd)<>clng(agstrTblData(0,aglngCnt+1)) then
						aglngCnt = aglngCnt + 1
					end if
				Else
					'最終件が集計科目のみ
					If aglngCnt = ubound(agstrTblData,2) and cfSetSpace(agstrTblData(2,aglngCnt)) = "　" then
						aglngCnt = aglngCnt + 1
					end if
				End If
			%>
			</td>
		</tr>
		<% else %>	
		<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--科目CD-->
			<TD width=50px align=right><a href="javascript:afDataSend(<% = agstrTblData(1,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></TD>
			<!--科目名称-->
			<TD width=190px><a href="javascript:afDataSend(<% = agstrTblData(1,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(2,aglngCnt) %></a></TD>
		</TR>
			<!--科目CD-->
<!--			<TD width=50px align=right><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(0,aglngCnt) %></a></TD>-->
			<!--科目名称-->
<!--			<TD width=190px><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></TD></TR>-->
		<%
		aglngCnt = aglngCnt + 1
		end if
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidKamokuCd"></form>
	</TABLE>
	<%
end sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
	'HTML作成
	%>
	<BODY onload="frmShinki.submit();">
		<CENTER>
		<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
		<!--新規登録-->
		<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai">
			<input type="hidden" name="hidPhase" value="2">
		</form>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山本
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>ユーザによりデータが削除されています。<BR>
		検索をやり直してください。</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/12 Ver 001 版数を001とする  by 山村
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">処理がタイムアウトになりました<BR>時間をおいて再度実行してください</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>