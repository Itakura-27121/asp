<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾒﾆｭｰ分類マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　	 : 2006/05/10 Ver 001 版数を001とする  by T.Tanaka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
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
function afDataSend(BunruiKubn,BunruiCd)
{
	//明細表示用
	frmMeisai.hidMenuBunruiKubn.value = BunruiKubn;
	frmMeisai.hidMenuBunruiCd.value = BunruiCd;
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
	
	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt			'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu	'表示件数
	DIM aglngKbun			'分類区分
	DIM aglngBunruiKbun		'分類区分カウント
	'メイン
	call asMain
%>

<%
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<body onload="document.frmSearch.txtFrom.focus();">
		<center>
			<form action="list.asp" method="post" name="frmSearch" target="fraList">
				<input type="hidden" name="hidKensakuHoukou" value="0">
				<input type="hidden" name="hidRcdNumber" value="0">
				<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
					<td ALIGN="center"><font color="white">検索条件</font></td></tr>
				</table>
				<table WIDTH="240px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">表示件数</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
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
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">コード</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right">
						～
						<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right"></td></tr>
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">名称</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					＊<input type="text" name="txtKana" maxlength="50" style="HEIGHT: 22px; WIDTH: 135px">＊</td></tr>
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">分類区分</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					  <input type="radio" name="radBunruiKubn" value="0" checked>全て
					  <input type="radio" name="radBunruiKubn" value="1">分類1
					  <input type="radio" name="radBunruiKubn" value="2">分類2				  
					  </td></tr>
				</table>
				<p>
					<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (afChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="button1">
					<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="reset1"></form></center>
		</body>
		</html>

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
	
	aglngKbun = 0
	if Request("radBunruiKubn") <> 0 then
		aglngKbun =  Request("radBunruiKubn")
	end if

	'SQL文
	xStr = "SELECT ﾒﾆｭｰ分類区分,ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類"
	xStr = xStr & " WHERE 企業CD = " & Session("WK_ComCD")
	xStr = xStr & " AND ﾒﾆｭｰ分類CD >= " & aglngFrom
	xStr = xStr & " AND ﾒﾆｭｰ分類CD <= " & aglngTo
	
	if agstrKensakuNm <> "" then
		xStr = xStr & " AND ﾒﾆｭｰ分類名称 LIKE '%" & agstrKensakuNm & "%'"
	end if
	
	if aglngKbun <> 0 then
		xStr = xStr & " AND ﾒﾆｭｰ分類区分 =" & aglngKbun	
	end if
		
	xStr = xStr & " ORDER BY ﾒﾆｭｰ分類区分, ﾒﾆｭｰ分類CD"
	
	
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
	'HTML文作成
		call asEdithtml
	end select
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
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
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="1" CELLPADDING="1">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmBeforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmNextdata.submit();"></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<form action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<input type="hidden" name="radBunruiKubn" value="<% = aglngKbun %>"></form>
		
	<!--次ボタン用フォーム-->
	<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<input type="hidden" name="radBunruiKubn" value="<% = aglngKbun %>"></form>
</body>
</html>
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
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
	%>
<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
	<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngTotalData %></strong></font>
			<font color="white">
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="50px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="190px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">名称</font></td></tr>
	
	<%
	aglngCnt = 0
	aglngBunruiKbun = 0
	Do until aglngCnt > ubound(agstrTblData,2) 

		if clng(aglngBunruiKbun) <> clng(agstrTblData(0,aglngCnt)) then
			aglngBunruiKbun = clng(agstrTblData(0,aglngCnt))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2>メニュー分類<%=agstrTblData(0,aglngCnt)%></td>
		</tr>
		
		<% else %>	
		
			<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--ﾒﾆｭｰ分類CD-->
			<td width="50px" align="right"><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt)%> ,<% = agstrTblData(1,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
			<!--名称-->
			<td width="190px"><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt)%> ,<% = agstrTblData(1,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(2,aglngCnt) %></a></td></tr>
		<%
		aglngCnt = aglngCnt + 1
		end if
	Loop
	%>
	
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value = "0">
			<input type="hidden" name="hidMenuBunruiKubn">
			<input type="hidden" name="hidMenuBunruiCd"></form>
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
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">検索結果がありませんでした</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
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
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">ユーザによりデータが削除されています。<br>
		検索をやり直してください。</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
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
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>