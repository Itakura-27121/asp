<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 店舗部門マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/08 Ver 001 版数を001とする  by 東嶋
'*	　　　　　　　: 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*　　　　　　　　: 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'************************************************************************
%>


<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索範囲From＆Toのチェック
function afChkFromTo()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
//add sta Rev 10.12.1
var jYear
var jMonth
var jDay
//終了日付チェック
	//全角から半角へ変更
	<% csToHankaku "document.frmSearch.txtYear" %>
	//数値チェック
	<% csIsCode "document.frmSearch.txtYear" %>
	
	jYear  = document.frmSearch.txtYear.value;
	jMonth = document.frmSearch.selMonth.value;
	jDay   = document.frmSearch.selDay.value;
	if (jYear != "" || jMonth != "00" || jDay != "00"){
	//日付が全て入力されている場合、妥当性ﾁｪｯｸ
		<% csChkDate "document.frmSearch.txtYear", _
					 "document.frmSearch.selMonth", _
					 "document.frmSearch.selDay" %>
	}else{
		if (jYear == "" && jMonth == "00" && jDay == "00"){
		//全て未入力の場合は、ｽﾙｰ
		}else{
		//どれか1つが未入力
			alert("日付の設定が誤っています");
			document.frmSearch.txtYear.focus();
			return false;
		}
	}
//add end Rev 10.12.1
	return true;
}

//明細表示用
function afDataSend(xTenpoCd,xBumonCd)
{
	//明細表示用
	frmMeisai.hidTenpoCd.value = xTenpoCd;
	frmMeisai.hidBumonCd.value = xBumonCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
-->
</script>
</head>

<%

	call csSetCookie

	Dim agstrTenpoData()		'店舗検索結果データ
	Dim agstrTblData()			'部門検索結果データ	
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agintHyoujiKensu		'検索データ表示件数
	Dim agstrKensakuNm			'検索条件名称
	Dim aglngTenpoCd			'部門CD
	Dim aglngCnt_i				'カウンタ
'add sta Rev 10.12.1
	Dim aplngIdx
	Dim apintYear		'終了日付(年)
	Dim apintMonth		'終了日付(月)
	Dim apintDay		'終了日付(日)
	Dim apstrHiduke
'add end Rev 10.12.1
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
		
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
	
		'M_店舗検索
		'SQL文
		xStr = "select 店舗CD,店舗名称 from M_店舗 where 企業CD = " & Session("wk_ComCD")
	
		'検索データの取得
		agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTenpoData,True)
			
		select case agstrResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			 call asNullHTML_TenpoM
		case SQL_NG
		'Dbエラー時処理
'add sta Rev 10.12.1
			Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf070")
'add end Rev 10.12.1
			call asErrorHTML_TenpoM
		case else	
		'HTML文作成
			call asEditHTML_TenpoM
		end select
		
		'HTML文作成
		%>
			<tr>
				<td nowrap width=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>コード</font>
				</td>
				<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td nowrap width=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>名称</font>
				</td>
				<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
				</td>
			</tr>
			<!-- add sta Rev 10.12.1 -->
			<%'終了日付%>
			<tr>
				<td nowrap width=65px bgcolor="<%=MASTER_TABLE_TITLE%>">
					<font color=white>終了日付</font>
				</td>
				<td nowrap width="160px" bgcolor="<%=MASTER_TABLE_FIELD%>">
					<%'年%>
					<input type="text" maxlength="4" name="txtYear" style="text-align:left;HEIGHT:20px;WIDTH:35px"
					 value="<%=Year(Now)%>">年
					<%'月%>
					<select size="1" name="selMonth" style="HEIGHT:20px;WIDTH:38px">
							<option value="00"> </option>
					<%For aplngIdx = 1 To  12
						If Cint(aplngIdx) = Cint(Month(Now)) Then%>
							<option value="<%=Right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
						<%Else%>
							<option value="<%=Right("00" & aplngIdx,2)%>"><%=aplngIdx%></option>
						<%End If			
					Next%>
					</select>月
					<%'日%>
					<select size="1" name="selDay" style="HEIGHT:20px;WIDTH:38px">
							<option value="00"> </option>
					<%For aplngIdx = 1 To  31
						If Cint(aplngIdx) = Cint(Day(Now)) Then%>
							<option value="<%=Right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
						<%Else%>
							<option value="<%=Right("00" & aplngIdx,2)%>"><%=aplngIdx%></option>
						<%End If			
					Next%>
					</select>日
				</td>
			</tr>
			<!-- add end Rev 10.12.1 -->
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
		 onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		</form>
		</center>
		</body>
		</html>
		<%
		exit sub
	end if
	

	
	'初期検索範囲設定
	
	'部門検索
	if Request("selTenpoList")="NOSELECT" then
		aglngTenpoCd = ""
	else
		aglngTenpoCd = Request("selTenpoList")
	end if
		
	'部門支店検索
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
'add sta Rev 10.12.1
'終了日付
	'検索ﾎﾞﾀﾝ押下時
	If Request("txtYear") = "" And Request("selMonth") = "00" And Request("selDay") = "00" Then
		apstrHiduke = ""
	Else
		apstrHiduke = Right("0000" & Request("txtYear"),4) & "/" & Request("selMonth") & "/" & Request("selDay")
	End If
	'初期検索時
	If Request("txtYear") = "" And Request("selMonth") = "" And Request("selDay") = "" Then
		apstrHiduke = Format(Now,"yyyy/mm/dd")
	End If
'add end Rev 10.12.1
	
	'Where条件分作成
	xWhere = ""
	if aglngTenpoCd <> "" then
		xWhere = " M_部門.店舗CD = " & aglngTenpoCd 
	end if
	if xWhere <> "" then
		xWhere = xWhere & " AND M_部門.部門CD >= " & aglngFrom & " and M_部門.部門CD <= " & aglngTo
	else
		xWhere = " M_部門.部門CD >= " & aglngFrom & " and M_部門.部門CD <= " & aglngTo
	end if  
	if agstrKensakuNm <> "" then
		xWhere = xWhere & " AND M_部門.部門名称 like '%" & agstrKensakuNm & "%'" 
	end if
'add sta Rev 10.12.1
	'終了日付
	If apstrHiduke <> "" Then
		xWhere = xWhere & " AND CASE WHEN 終了日付 IS NULL OR 終了日付 = '' THEN '9999/99/99'"
		xWhere = xWhere &												  " ELSE 終了日付 END >= '" & apstrHiduke & "'" 
	End If
'add end Rev 10.12.1
	
	xStr = "Select M_部門.店舗CD,M_部門.部門CD,M_部門.部門名称,M_店舗.店舗名称 " & _
	       "From M_部門 inner join M_店舗 on M_部門.店舗CD = M_店舗.店舗CD and M_部門.企業CD = M_店舗.企業CD " & _
	       "where " & xWhere & " AND M_部門.企業CD = " & Session("wk_ComCD") & _
	       "order by M_部門.店舗CD,M_部門.部門CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
'add sta Rev 10.12.1
		Call csOutputLogTxt(Err.Number, "asMain(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf070")
'add end Rev 10.12.1
		call asErrorHTML
	case else
	'HTML文作成
		call asEditHTML
	end select
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'*　　　　　　: 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'************************************************************************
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
					onclick=frmBeforedata.submit();></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick=frmNextdata.submit();></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<form action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou"	value=2>
		<input type="hidden" name="hidRcdNumber"		value="<%=aglngRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList"	value="<%=agintHyoujiKensu%>">
		<input type="hidden" name="selTenpoList"		value="<%=aglngTenpoCd%>">
		<input type="hidden" name="txtFrom"				value="<%=aglngFrom%>">
		<input type="hidden" name="txtTo"				value="<%=aglngTo%>">
		<input type="hidden" name="txtKana"				value="<%=agstrKensakuNm%>">
		<!-- add sta Rev 10.12.1 -->
		<input type="hidden" name="txtYear"				value="<%=Request("txtYear")%>">
		<input type="hidden" name="selMonth"			value="<%=Request("selMonth")%>">
		<input type="hidden" name="selDay"				value="<%=Request("selDay")%>">
		<!-- add end Rev 10.12.1 -->
	</form>
	<!--次ボタン用フォーム-->
	<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou"	value=1>
		<input type="hidden" name="hidRcdNumber"		value="<%=aglngRcdNum%>">
		<input type="hidden" name="selHyoujiKensuList"	value="<%=agintHyoujiKensu%>">
		<input type="hidden" name="selTenpoList"		value="<%=aglngTenpoCd%>">
		<input type="hidden" name="txtFrom"				value="<%=aglngFrom%>">
		<input type="hidden" name="txtTo"				value="<%=aglngTo%>">
		<input type="hidden" name="txtKana"				value="<%=agstrKensakuNm%>">
		<!-- add sta Rev 10.12.1 -->
		<input type="hidden" name="txtYear"				value="<%=Request("txtYear")%>">
		<input type="hidden" name="selMonth"			value="<%=Request("selMonth")%>">
		<input type="hidden" name="selDay"				value="<%=Request("selDay")%>">
		<!-- add end Rev 10.12.1 -->
	</form>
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim aplngTenpoCd
	'HTML文作成
	%>
	<table width="240px" height=20px align="center" border="1" cellspacing="1" cellpadding="2" 
		bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr align="center">
		<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %>>
		<font color=white>件数：</font>
		<font color=white><strong><% = aglngTotalData %></strong></font>
		<font color=white>
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="240px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
	<td width=50px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>コード</font></td>
	<td width=190px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>部門名</font></td>
	</tr>
	<%
	aglngCnt_i = 0
	aplngTenpoCd=99999
	Do until aglngCnt_i > ubound(agstrTblData,2) 
		if clng(aplngTenpoCd)<>clng(agstrTblData(0,aglngCnt_i)) then
			aplngTenpoCd=clng(agstrTblData(0,aglngCnt_i))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2><%=agstrTblData(3,aglngCnt_i)%></td>
		</tr>
		<% else %>	
		<tr bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--部門CD-->
			<td width=50px align=right><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt_i) %>,<% = agstrTblData(1,aglngCnt_i) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt_i) %></a></td>
			<!--部門名-->
			<td width=190px><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt_i) %>,<% = agstrTblData(1,aglngCnt_i) %>);frmMeisai.submit();"><% = agstrTblData(2,aglngCnt_i) %></a></td>
		</tr>
		<%
		aglngCnt_i = aglngCnt_i + 1
		end if
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidTenpoCd">
			<input type="hidden" name="hidBumonCd"></form>
	</table>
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	</form>
	</center>
	</body>
	</html>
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	</form>
	</center>
	</body>
	</html>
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています<br>
	検索をやり直してください</font></strong>
	<p>
	<FORM action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<INPUT type="submit" value="検索画面に戻る" id=button1 name=subBack>
	</FORM>	
	</center>
	</body>
	</html>
	<%
end sub
%>
	
<%
Sub asEditHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 部門CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	
	'検索結果データ表示
	%>
	<center>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();">
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
	<td align="center"><font color="white">部門検索</font></td>
	</tr>
	</table>

	<table width="240px" height="20px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font>
			</td>
			<td nowrap width="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
				<%	
				for aglngCnt_i=5 to 25 step 5
					if aglngCnt_i=cint(agintHyoujiKensu) then	%>
					<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
					<%else%>
					<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
					<%end if
				next
				%>
				</select>件</td>	</tr>
		<tr>
			<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" ><font color="white">店舗</font></td>
			<td nowrap align="center" width="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="10" id="GinkoCdList" name="selTenpoList" style="WIDTH:160px" align="center">
				<%
					call csMakeList(agstrTenpoData,0,1,"NOSELECT",True,aglngTotalData)
				%>	
				</select>
			</td>
		</tr>
<%
end sub
%>
		
<%
Sub asNullHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function afTenpoM_NONE_HTML()
	{
		parent.location.href="TenpoMdata_none.asp?xMsg=店舗マスタに該当データがありませんでした";
	}
	-->
	</script>
	<body onload="afTenpoM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function afTenpoM_ERROR_HTML()
	{
		parent.location.href="TenpoMdata_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="afTenpoM_ERROR_HTML();">
	</body>
	</html>
<%	
end sub
%>

		
	
	
	
	
	
	
	
	
	
	
	