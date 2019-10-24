<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 銀行支店マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/01 Ver 001 版数を001とする  by 田中
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*  　　　　　　　: 2012/01/26 Rev 12.1.26 銀行情報での検索機能(検索部)、銀行CD指定補助機能(明細部)追加 by 酒匂
'************************************************************************
%>
<%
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
	
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmSearch.txtGinkoFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmSearch.txtGinkoFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmSearch.txtGinkoTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmSearch.txtGinkoTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtGinkoFrom","document.frmSearch.txtGinkoTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtGinkoKana" %>	
	return true;
}

//明細表示用
function afDataSend(xGinkoCd,xShitenCd)
{
	//明細表示用
	frmMeisai.hidGinkoCd.value = xGinkoCd;
	frmMeisai.hidGinkoshitenCd.value = xShitenCd;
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

	Dim agstrGinkoData()		'銀行検索結果データ
	Dim agstrTblData()			'支店検索結果データ	
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim aglngShitenFrom			'支店検索範囲From
	Dim aglngShitenTo			'支店検索範囲To
	Dim aglngShitenTotal		'支店検索データトータル件数
	Dim agintShitenKensu		'支店検索データ表示件数
	Dim agstrGinkoKensakuNm		'銀行検索条件名称
	Dim agstrShitenKensakuNm	'支店検索条件名称
	Dim aglngGinkoCd			'銀行CD
	Dim agstrShiten				'支店名
	Dim aglngCnt_i				'カウンタ
	Dim aglngGinkoFrom			'銀行検索範囲From
	Dim aglngGinkoTo			'銀行検索範囲To
	Dim agstrGinko				'銀行名
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintShitenKensu = Request("selHyoujiKensuList")
		
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
	
		'M_銀行検索
		'SQL文
		xStr = "Select 銀行CD,銀行名 from M_銀行 order by 銀行CD"
	
		'検索データの取得
		agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrGinkoData,True)
			
		select case agstrResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		'検索データ総数設定
			 aglngShitenTotal = 0
			 call asNullHTML_GinkoM
		case SQL_NG
		'Dbエラー時処理
		'検索データ総数設定
			 aglngShitenTotal = 0
			 call asErrorHTML_GinkoM
		case else	
		'HTML文作成
			'検索データ総数設定
			aglngShitenTotal = aglngTotalData
			call asEditHTML_GinkoM
		end select
		
		'HTML文作成
		%>
			<tr>
				<td nowrap  bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>銀行コード</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name="txtGinkoFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtGinkoTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td nowrap  bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>銀行名称</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
				＊<input type="text" name="txtGinkoKana" style="HEIGHT: 22px; WIDTH: 180px">＊
				</td>
			</tr>
			<tr>
				<td nowrap  bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>支店コード</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td nowrap  bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>支店名称</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 180px">＊
				</td>
			</tr>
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
	
		'銀行検索
		if Request("selGinkoList")="NOSELECT" then
			aglngGinkoCd = ""
		else
			aglngGinkoCd = Request("selGinkoList")
		end if
	
		'銀行検索(ｺｰﾄﾞ、ｶﾅ)
		if Request("txtGinkoFrom")="" then
			aglngGinkoFrom = 0
		else
			aglngGinkoFrom = Request("txtGinkoFrom")
		end if
		if Request("txtGinkoTo")="" then
			aglngGinkoTo = 9999
		else
			aglngGinkoTo = Request("txtGinkoTo")
		end if
		if Request("txtGinkoKana")="" then
			agstrGinko = ""
		else
			agstrGinko = Request("txtGinkoKana")
		end if	
		
		'銀行支店検索
		if Request("txtFrom")="" then
			aglngShitenFrom = 0
		else
			aglngShitenFrom = Request("txtFrom")
		end if
		if Request("txtTo")="" then
			aglngShitenTo = 9999
		else
			aglngShitenTo = Request("txtTo")
		end if
		if Request("txtKana")="" then
			agstrShiten = ""
		else
			agstrShiten = Request("txtKana")
		end if
	
	'Where条件分作成
	xWhere = ""
	if aglngGinkoCd <> "" then
		xWhere = " M_銀行支店.銀行CD = " & aglngGinkoCd
	end if
	if xWhere <> "" then
		xWhere = xWhere & " AND M_銀行支店.銀行CD >= " & aglngGinkoFrom & " and M_銀行支店.銀行CD <= " & aglngGinkoTo
	else
		xWhere = " M_銀行支店.銀行CD >= " & aglngGinkoFrom & " and M_銀行支店.銀行CD <= " & aglngGinkoTo
	end if  
	if agstrGinko <> "" then
		xWhere = xWhere & " AND M_銀行.銀行名 like '%" & agstrGinko & "%'" 
	end if
	if xWhere <> "" then
		xWhere = xWhere & " AND M_銀行支店.銀行支店CD >= " & aglngShitenFrom & " and M_銀行支店.銀行支店CD <= " & aglngShitenTo
	else
		xWhere = " M_銀行支店.銀行支店CD >= " & aglngShitenFrom & " and M_銀行支店.銀行支店CD <= " & aglngShitenTo
	end if  
	if agstrShiten <> "" then
		xWhere = xWhere & " AND M_銀行支店.支店名 like '%" & agstrShiten & "%'" 
	end if
	
	'検索結果表示用名称設定
	'銀行名
	if aglngGinkoCd <> "" then
		'指定した銀行CDより名称を取得
		xStr = "select 銀行名 From M_銀行 "
		xStr = xStr & "where 銀行CD = " & aglngGinkoCd
		agstrResultFlg = cfGetSearchData(xStr,agstrGinkoKensakuNm,true)
		if agstrResultFlg <> SQL_SUCCESS then
			agstrGinkoKensakuNm = "無し"
		end if		
	else
		agstrGinkoKensakuNm = "無し"
	end if 
	'支店名
	if agstrShiten <> "" then
		agstrShitenKensakuNm = "＊" & agstrShiten & "＊"
	else
		agstrShitenKensakuNm = "無し"
	end if
	
	'SQL文
	xStr = "Select M_銀行支店.銀行CD,M_銀行支店.銀行支店CD,M_銀行支店.支店名,M_銀行.銀行名 " & _
	       "From M_銀行支店 inner join M_銀行 on M_銀行支店.銀行CD=M_銀行.銀行CD " & _
	       "where " & xWhere & _
	       "order by M_銀行支店.銀行CD,M_銀行支店.銀行支店CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintShitenKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		aglngShitenTotal = 0
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		aglngShitenTotal = 0
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		'検索データ総数設定
		aglngShitenTotal = 0
		call asErrorHTML
	case else
	'HTML文作成
		'検索データ総数設定
		aglngShitenTotal = aglngTotalData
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2012/01/26 Rev 12.1.26 銀行情報での検索機能(検索部)、銀行CD指定補助機能(明細部)追加 by 酒匂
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
	<FORM action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=2>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintShitenKensu %>>
		<input type="hidden" name="selGinkoList" value=<% = aglngGinkoCd %>>
		<input type="hidden" name="txtFrom" value=<% = aglngShitenFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngShitenTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrShiten %>>
		<input type="hidden" name="txtGinkoFrom" value=<% = aglngGinkoFrom %>>
		<input type="hidden" name="txtGinkoTo" value=<% = aglngGinkoTo %>>
		<input type="hidden" name="txtGinkoKana" value=<% = agstrGinko %>>
	</form>
	<!--次ボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=1>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintShitenKensu %>>
		<input type="hidden" name="selGinkoList" value=<% = aglngGinkoCd %>>
		<input type="hidden" name="txtFrom" value=<% = aglngShitenFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngShitenTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrShiten %>>
		<input type="hidden" name="txtGinkoFrom" value=<% = aglngGinkoFrom %>>
		<input type="hidden" name="txtGinkoTo" value=<% = aglngGinkoTo %>>
		<input type="hidden" name="txtGinkoKana" value=<% = agstrGinko %>>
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2012/01/26 Rev 12.1.26 銀行情報での検索機能(検索部)、銀行CD指定補助機能(明細部)追加 by 酒匂
'************************************************************************
Dim aplngGinkoCd
	'HTML文作成
	%>
	<table width="290px" height=20px align="center" border="1" cellspacing="1" cellpadding="2" 
		bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr align="center">
		<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %>>
		<font color=white>件数：</font>
		<font color=white><strong><% = aglngShitenTotal %></strong></font>
		<font color=white>
		件（<% = aglngRcdNum/CInt(agintShitenKensu)+1%> / <% = (aglngShitenTotal+CInt(agintShitenKensu)-1)\CInt(agintShitenKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="290px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
	<td width=50px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>コード</font></td>
	<td width=240px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>支店名</font></td>
	</tr>
	<%
	aglngCnt_i = 0
	aplngGinkoCd=99999
	Do until aglngCnt_i > ubound(agstrTblData,2) 
		if clng(aplngGinkoCd)<>clng(agstrTblData(0,aglngCnt_i)) then
			aplngGinkoCd=clng(agstrTblData(0,aglngCnt_i))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2><%=agstrTblData(3,aglngCnt_i)%></td>
		</tr>
		<% else %>	
		<tr bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--銀行支店CD-->
			<td width=50px align=right><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt_i) %>,<% = agstrTblData(1,aglngCnt_i) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt_i) %></a></td>
			<!--支店名-->
			<td width=240px><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt_i) %>,<% = agstrTblData(1,aglngCnt_i) %>);frmMeisai.submit();"><% = agstrTblData(2,aglngCnt_i) %></a></td>
		</tr>
		<%
		aglngCnt_i = aglngCnt_i + 1
		end if
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidGinkoCd">
			<input type="hidden" name="hidGinkoshitenCd"></form>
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2012/01/26 Rev 12.1.26 銀行情報での検索機能(検索部)、銀行CD指定補助機能(明細部)追加 by 酒匂
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	<input type="hidden" name="selHyoujiKensuList" value=<% = agintShitenKensu %>>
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2012/01/26 Rev 12.1.26 銀行情報での検索機能(検索部)、銀行CD指定補助機能(明細部)追加 by 酒匂
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	<input type="hidden" name="selHyoujiKensuList" value=<% = agintShitenKensu %>>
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
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2012/01/26 Rev 12.1.26 銀行情報での検索機能(検索部)、銀行CD指定補助機能(明細部)追加 by 酒匂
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
	<input type="hidden" name="selHyoujiKensuList" value=<% = agintShitenKensu %>>
	</FORM>	
	</center>
	</body>
	</html>
	<%
end sub
%>
	
<%
Sub asEditHTML_GinkoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_GinkoM() 
'*  版数　　　: 001
'*  機能概要　: 銀行CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2012/01/26 Rev 12.1.26 銀行情報での検索機能(検索部)、銀行CD指定補助機能(明細部)追加 by 酒匂
'************************************************************************
	
	'検索結果データ表示
	%>
	<center>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();">
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table width="290px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
	<td align="center"><font color="white">銀行支店検索</font></td>
	</tr>
	</table>

	<table width="290px" height="20px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">表示件数</font>
			</td>
			<td nowrap width="" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
				<%	
				for aglngCnt_i=5 to 25 step 5
					if aglngCnt_i=cint(agintShitenKensu) then	%>
					<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
					<%else%>
					<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
					<%end if
				next
				%>
				</select>件</td>	</tr>
		<tr>
			<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" ><font color="white">銀行</font></td>
			<td nowrap align="center" width="" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="10" id="GinkoCdList" name="selGinkoList" style="WIDTH:100%" align="center">
				<%
					call csMakeList(agstrGinkoData,0,1,"NOSELECT",True,aglngTotalData)
				%>	
				</select>
			</td>
		</tr>
<%
end sub
%>
		
<%
Sub asNullHTML_GinkoM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_GinkoM() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function afGinkoM_NONE_HTML()
	{
		parent.location.href="ginkomdata_none.asp?xMsg=銀行マスタに該当データがありませんでした";
	}
	-->
	</script>
	<body onload="afGinkoM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_GinkoM()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_GinkoM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function afGinkoM_ERROR_HTML()
	{
		parent.location.href="ginkomdata_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="afGinkoM_ERROR_HTML();">
	</body>
	</html>
<%	
end sub
%>

		
	
	
	
	
	
	
	
	
	
	
	