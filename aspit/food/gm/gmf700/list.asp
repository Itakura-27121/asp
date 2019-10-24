<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: テーブルマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/11 Ver 001 版数を001とする  by 志藤
'************************************************************************

%>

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
	<% csToHankaku "document.frmChgPage.txtFrom" %>
	//数値チェック(txtFrom)
	<% csIsNumeric "document.frmChgPage.txtFrom" %>
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmChgPage.txtTo" %>
	//数値チェック(txtTo)
	<% csIsNumeric "document.frmChgPage.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmChgPage.txtFrom","document.frmChgPage.txtTo" %>
	//全角から半角へ変更(txtFrom)
	<% csToHankaku "document.frmChgPage.txtTFrom" %>
	//数値チェック(txtFrom)
	<% csIsNumeric "document.frmChgPage.txtTFrom" %>
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmChgPage.txtTTo" %>
	//数値チェック(txtTo)
	<% csIsNumeric "document.frmChgPage.txtTTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmChgPage.txtTFrom","document.frmChgPage.txtTTo" %>
	return true;
}

//データ選択時に店舗CDをコマンド画面のフォームに送る
function asDataSend(apintTenpoCd,apintHeyaCd,apintTableNum,apintTeiin,xHeyaNm,xTenpoNm)
{
	//明細表示用
	frmMeisai.selTenpoCd.value = apintTenpoCd;
	frmMeisai.txtHeyaCd.value = apintHeyaCd;
	frmMeisai.txtTableNum.value = apintTableNum;
	frmMeisai.txtTeiin.value = apintTeiin;
	frmMeisai.hidHeyaNm.value = xHeyaNm;
	frmMeisai.hidTenpoNm.value = xTenpoNm;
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
	Dim aglngTFrom				'検索範囲From(テーブル№)
	Dim aglngTTo				'検索範囲To(テーブル№)
	Dim agstrKensakuNm			'検索条件名称
	Dim agstrTenpoData()		'検索結果データ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintHyoujiKensu		'表示件数
	Dim agintTenpoCd			'店舗CD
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
		xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗区分 = 0 " 
		xStr = xStr & " ORDER BY 店舗CD"
		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTenpoData,True)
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
			call asEditHTML_TenpoM
		end select

		'HTML文作成
		%>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">部屋コード</font></td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right"></td></tr>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">部屋名称</font></td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊</td></tr>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">テーブル№</font></td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtTFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right"></td></tr>
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (ChkFromTo()){asSetCookie(frmChgPage.selHyoujiKensuList.value);frmChgPage.submit();}" id="button1" name="btnSerch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear"></form>
		</center>		
		
		</body>
		
		</html>
		<%
		exit sub
	end if
		
	aglngFrom = Request("txtFrom")
	if aglngFrom="" then
		aglngFrom = 0
	end if
	aglngTo = Request("txtTo")
	if aglngTo="" then
		aglngTo = 9999
	end if
	
	aglngTFrom = Request("txtTFrom")
	if aglngTFrom="" then
		aglngTFrom = 0
	end if
	aglngTTo = Request("txtTTo")
	if aglngTTo="" then
		aglngTTo = 9999
	end if
	
	'店舗CD
	if Request("selTenpoList")="NOSELECT" then
		agintTenpoCd = ""
	else
		agintTenpoCd = Request("selTenpoList")
	end if	
	agstrKensakuNm = Request("txtKana")
	
	'Where条件分作成
	xWhere = ""
	if agintTenpoCd <> "" then
		xWhere = " M_ﾃｰﾌﾞﾙ.店舗CD = " & agintTenpoCd
	end if
	if xWhere <> "" then
		xWhere = xWhere & " AND M_ﾃｰﾌﾞﾙ.部屋CD >= " & aglngFrom & " and M_ﾃｰﾌﾞﾙ.部屋CD <= " & aglngTo
	else
		xWhere = " M_ﾃｰﾌﾞﾙ.部屋CD >= " & aglngFrom & " and M_ﾃｰﾌﾞﾙ.部屋CD <= " & aglngTo
	end if  
	if xWhere <> "" then
		xWhere = xWhere & " AND M_ﾃｰﾌﾞﾙ.[ﾃｰﾌﾞﾙ№] >= " & aglngTFrom & " and M_ﾃｰﾌﾞﾙ.[ﾃｰﾌﾞﾙ№] <= " & aglngTTo
	else
		xWhere = " M_ﾃｰﾌﾞﾙ.[ﾃｰﾌﾞﾙ№] >= " & aglngTFrom & " and M_ﾃｰﾌﾞﾙ.[ﾃｰﾌﾞﾙ№] <= " & aglngTTo
	end if 
	if agstrKensakuNm <> "" then
		xWhere = xWhere & " AND M_部屋.部屋名称 LIKE '%" & agstrKensakuNm & "%'" 
	end if
	
	'SQL文
	xStr = "SELECT M_ﾃｰﾌﾞﾙ.店舗CD,M_ﾃｰﾌﾞﾙ.[ﾃｰﾌﾞﾙ№],M_ﾃｰﾌﾞﾙ.定員,M_ﾃｰﾌﾞﾙ.部屋CD,M_部屋.部屋名称,M_店舗.店舗名称 " & _
		   "FROM M_ﾃｰﾌﾞﾙ,M_店舗,M_部屋 " & _
		   "WHERE M_ﾃｰﾌﾞﾙ.企業CD = " & aglngKigyoCd & " AND " & xWhere & " " & _
		   "AND M_店舗.店舗CD=M_ﾃｰﾌﾞﾙ.店舗CD AND M_店舗.企業CD=M_ﾃｰﾌﾞﾙ.企業CD " & _
		   "AND M_部屋.店舗CD=M_ﾃｰﾌﾞﾙ.店舗CD AND M_部屋.企業CD=M_ﾃｰﾌﾞﾙ.企業CD " & _
		   "AND M_部屋.部屋CD=M_ﾃｰﾌﾞﾙ.部屋CD AND M_店舗.店舗区分 = 0 " & _
	       "ORDER BY M_ﾃｰﾌﾞﾙ.店舗CD,M_ﾃｰﾌﾞﾙ.部屋CD,M_ﾃｰﾌﾞﾙ.[ﾃｰﾌﾞﾙ№]"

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
'*  更新履歴　: 2001/12/11 Ver 001 版数を001とする  by 志藤
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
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
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtTFrom" value="<% = aglngTFrom %>">
		<input type="hidden" name="txtTTo" value="<% = aglngTTo %>">
		<input type="hidden" name="selTenpoList" value="<% = agintTenpoCd %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>"></form>
</body>
</html>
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
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apintIndx 
Dim apintTenpoCd
	%>
	<table WIDTH="285px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="285px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="55px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾃｰﾌﾞﾙ№</font></td>
		<td width="40px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">定員</font></td>
		<td width="60px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋ｺｰﾄﾞ</font></td>
		<td width="130px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部屋名称</font></td></tr>
			<form action method="post" name="frmList">
	<%
	apintIndx = 0
	apintTenpoCd=99999
	Do until apintIndx > ubound(agstrTblData,2) 
		if clng(apintTenpoCd)<>clng(agstrTblData(0,apintIndx)) then
			apintTenpoCd=clng(agstrTblData(0,apintIndx))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td colspan="4"><%=agstrTblData(5,apintIndx)%></td></tr>
		<% else %>	
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<td align="right">
			<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(3,apintIndx)%>,<% = agstrTblData(1,apintIndx)%>,<% = agstrTblData(2,apintIndx)%>,'<% = agstrTblData(4,apintIndx)%>','<% = agstrTblData(5,apintIndx)%>');frmMeisai.submit();"><% = agstrTblData(1,apintIndx) %></a></td>
			<td align="right">
			<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(3,apintIndx)%>,<% = agstrTblData(1,apintIndx)%>,<% = agstrTblData(2,apintIndx)%>,'<% = agstrTblData(4,apintIndx)%>','<% = agstrTblData(5,apintIndx)%>');frmMeisai.submit();"><% = agstrTblData(2,apintIndx) %></a></td>
			<td align="right">
			<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(3,apintIndx)%>,<% = agstrTblData(1,apintIndx)%>,<% = agstrTblData(2,apintIndx)%>,'<% = agstrTblData(4,apintIndx)%>','<% = agstrTblData(5,apintIndx)%>');frmMeisai.submit();"><% = agstrTblData(3,apintIndx) %></a></td>
			<td>
			<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(3,apintIndx)%>,<% = agstrTblData(1,apintIndx)%>,<% = agstrTblData(2,apintIndx)%>,'<% = agstrTblData(4,apintIndx)%>','<% = agstrTblData(5,apintIndx)%>');frmMeisai.submit();"><% = agstrTblData(4,apintIndx) %></a></td>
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
	<input type="hidden" name="selTenpoCd"> 
	<input type="hidden" name="txtHeyaCd">
	<input type="hidden" name="txtTableNum">
	<input type="hidden" name="txtTeiin">
	<input type="hidden" name="hidHeyaNm">
	<input type="hidden" name="hidTenpoNm"></form>
	<%
end sub
%>

<%
Sub asEditHTML_TenpoM()
'************************************************************************
'*  関数名　　: asEditHTML_TenpoM
'*  版数　　　: 001
'*  機能概要　: 店舗CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apintIndx 
	'検索結果データ表示
	
	%>
	<center>
		<body onload="document.frmChgPage.selHyoujiKensuList.focus();">
		<form action="list.asp" method="post" name="frmChgPage" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<p>
		<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td ALIGN="center"><font color="white">テーブル検索</font></td></tr>
		</table>

		<table WIDTH="240px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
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
	
	<%
	
	'4=店舗,3=本部
	if cint(Session("WK_ComType"))=3 then%>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">店舗名称</font></td>
			<td NOWRAP align="center" WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="10" id="TenpoList" name="selTenpoList" style="WIDTH:160px" ALIGN="center">
				<option value="NOSELECT" selected>選択なし </option>
				<%
				apintIndx = 0
				Do until apintIndx > ubound(agstrTenpoData,2)  
				%>
					<option value="<% = agstrTenpoData(0,apintIndx) %>"><% = agstrTenpoData(1,apintIndx) %></option>
				<%		
					 apintIndx = apintIndx + 1
				Loop
				%>
				</select></td></tr>
	<%else%>
		<input type="hidden" name="selTenpoList" value="<%=Session("wk_BrcCD")%>">
	<%end if%>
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
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗マスタに該当データがありません"
	case 10
		apstrMsg = "検索データはありませんでした"
	case 20
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body>
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
</body>
</html>
<%
	
end sub
%>

