<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 004
'*  機能概要　　　: 仕入先営業所マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*				  : 2001/03/07 Ver 002 デフォルト表示の変更 by 山村
'*				  : 2001/04/12 Ver 003 ログイン仕入先のみ営業所設定でするように変更
'*				  : 2001/04/17 Ver 004 METAﾀｸﾞの位置変更　by 林田
'*				  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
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
	return true;
}

//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//明細部にデータを送る
function asDataSend(apintShiireCd,apitEigyoCd,xShinseiChk)
{
	//明細表示用
	frmMeisai.hidShiiresakiCd.value = apintShiireCd;
	frmMeisai.hidEigyosyoCd.value = apitEigyoCd;
	frmMeisai.hidShinseiChk.value =xShinseiChk;
}

//次・前データ押下時のデータ引渡し
function asDataSend_NB(xShinseiChk)
{
	//変更申請ﾌﾗｸﾞ
	frmSearch.hidShinseiChk.value = xShinseiChk
	
}
//-->
</script>
</head>

<%
	call csSetCookie

	Dim agstrShiiresakiData()		'仕入先検索結果データ
	Dim agstrTblData()				'営業所検索結果データ	
	Dim aglngRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrResultFlg				'検索結果フラグ
	Dim aglngEigyosyoFrom			'営業所検索範囲From
	Dim aglngEigyosyoTo				'営業所検索範囲To
	Dim aglngEigyosyoTotal			'営業所検索データトータル件数
	Dim agintEigyosyoKensu			'営業所検索データ表示件数
	Dim agstrShiiresakiKensakuNm	'仕入先検索条件名称
	Dim agstrEigyosyoKensakuNm		'営業所検索条件名称
	Dim aglngShiiresakiCd			'仕入先CD
	Dim agstrEigyosyo				'営業所名
	
	Dim agintShinseiChk				'--- 申請中のみﾌﾗｸﾞ（0:申請中のみﾁｪｯｸなし、1:申請中のみﾁｪｯｸあり）
	Dim agintShinseiFlg				'--- 変更申請ﾌﾗｸﾞ(0:申請なしデータ、1:申請有りデータ）
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'表示件数
	agintEigyosyoKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
	
		'M_仕入先検索
		'SQL文
		'xStr = "Select 仕入先CD,仕入先名称 from M_仕入先 order by 仕入先CD"
	
		'検索データの取得
		'agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrShiiresakiData,True)
			
		'select case agstrResultFlg
		'case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		'検索データ総数設定
		'	 aglngEigyosyoTotal = 0
		'	 call asNullHTML_ShiiresakiM
		'case SQL_NG
		'Dbエラー時処理
		'検索データ総数設定
		'	 aglngEigyosyoTotal = 0
		'	 call asErrorHTML_ShiiresakiM
		'case else	
		'HTML文作成
			'検索データ総数設定
		'	aglngEigyosyoTotal = aglngTotalData
			call asEditHTML_ShiiresakiM
		'end select
		
		'HTML文作成
		%>
			<tr>
				<td nowrap width=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>コード</font>
				</td>
				<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="3" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="3" style="text-align:right">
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
			<tr>
				<td nowrap width=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>変更更新</font>
				</td>
				<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="checkbox" name="chkShinsei" >申請中のみ
				</td>
			</tr>
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
		</form>
		</center>
		</body>
		</html>
		<%
		exit sub
	end if
	
	
	'初期検索範囲設定
		
	'仕入先検索
'	if Request("selShiiresakiList")="NOSELECT" then
'		aglngShiiresakiCd = ""
'	else
'		aglngShiiresakiCd = Request("selShiiresakiList")
'	end if
	
	aglngShiiresakiCd = Session("wk_ComCD")
		
	'仕入先営業所検索
	if Request("txtFrom")="" then
		aglngEigyosyoFrom = 0
	else
		aglngEigyosyoFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngEigyosyoTo = 999
	else
		aglngEigyosyoTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrEigyosyo = ""
	else
		agstrEigyosyo = Request("txtKana")
	end if
	if Request("chkShinsei")="" then
		agintShinseiChk = ""
	else
		agintShinseiChk = Request("chkShinsei")
	end if
	
	'Where条件文作成
	xWhere = ""
	if aglngShiiresakiCd <> "" then
		xWhere = " M_仕入先営業所.仕入先CD = " & aglngShiiresakiCd
	end if
	if xWhere <> "" then
		xWhere = xWhere & " AND M_仕入先営業所.営業所CD >= " & aglngEigyosyoFrom & " and M_仕入先営業所.営業所CD <= " & aglngEigyosyoTo
	else
		xWhere = " 営業所CD >= " & aglngEigyosyoFrom & " and M_仕入先営業所.営業所CD <= " & aglngEigyosyoTo
	end if  
	if agstrEigyosyo <> "" then
		xWhere = xWhere & " AND M_仕入先営業所.営業所名称 like '%" & agstrEigyosyo & "%'" 
	end if
	if agintShinseiChk <> "" then
		xwhere = xwhere & " and M_仕入先営業所_申請.営業所CD is not null"
	end if
	
	'検索結果表示用名称設定
	'仕入先名
'	if aglngShiiresakiCd <> "" then
		'指定した仕入先CDより名称を取得
'		xStr = "Select 仕入先名称 From M_仕入先 "
'		xStr = xStr & "where 仕入先CD = " & aglngShiiresakiCd
'		agstrResultFlg = cfGetSearchData(xStr,agstrShiiresakiKensakuNm,true)
'		if agstrResultFlg <> SQL_SUCCESS then
'			agstrShiiresakiKensakuNm = "無し"
'		end if		
'	else
'		agstrShiiresakiKensakuNm = "無し"
'	end if
	
	'営業所名
'	if agstrEigyosyo <> "" then
'		agstrEigyosyoKensakuNm = "＊" & agstrEigyosyo & "＊"
'	else
'		agstrEigyosyoKensakuNm = "無し"
'	end if
	
	'SQL文
	xStr = ""
	xstr = xstr & " SELECT M_仕入先営業所.仕入先CD,M_仕入先営業所.営業所CD,M_仕入先営業所.営業所名称,M_仕入先.仕入先名称"
	xstr = xstr &		" ,case when M_仕入先営業所_申請.営業所CD is not null then '有' else '　' end"
	xstr = xstr & " FROM M_仕入先営業所 INNER JOIN M_仕入先 ON M_仕入先営業所.仕入先CD=M_仕入先.仕入先CD"
	xstr = xstr & " left join M_仕入先営業所_申請"
	xstr = xstr &  " on M_仕入先営業所.仕入先CD = M_仕入先営業所_申請.仕入先CD"
	xstr = xstr & " and M_仕入先営業所.営業所CD = M_仕入先営業所_申請.営業所CD"
	xstr = xstr & " and M_仕入先営業所_申請.反映済ﾌﾗｸﾞ = 0"
	xstr = xstr & " WHERE " & xWhere
	xstr = xstr & " order by M_仕入先営業所.仕入先CD,M_仕入先営業所.営業所CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintEigyosyoKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		aglngEigyosyoTotal = 0
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		aglngEigyosyoTotal = 0
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		'検索データ総数設定
		aglngEigyosyoTotal = 0
		call asErrorHTML
	case else
	'HTML文作成
		'検索データ総数設定
		aglngEigyosyoTotal = aglngTotalData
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
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'************************************************************************
	'HTML作成
	%>
	<body>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</body>
		</html>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<table width=100% align=center border=0 cellspacing=0 cellpadding=0>
			<tr>
				<td nowrap align=center height=27px valign=top>
				<input type="button" value="前のデータ" id="button1" name="button1" 
				onclick="frmBeforedata.submit();"></td>
				<td nowrap align=center height=27px valign=top>
				<input type="button" value="次のデータ" id="button1" name="button1" 
				disabled></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=2>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintEigyosyoKensu %>>
<!--	<input type="hidden" name="selShiiresakiList" value=<% = aglngShiiresakiCd %>>-->
		<input type="hidden" name="txtFrom" value=<% = aglngEigyosyoFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngEigyosyoTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrEigyosyo %>>
		<input type="hidden" name="chkShinsei" value =<% =agintShinseiChk%>>
		</form>
		</body>
		</html>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<table width=100% align=center border=0 cellspacing=0 cellpadding=0>
			<tr>
				<td nowrap align=center height=27px valign=top><input type="button" value="前のデータ" id="button1" name="button1"onclick="frmBeforedata.submit();"></td>
				<td nowrap align=center height=27px valign=top><input type="button" value="次のデータ" id="button1" name="button1" onclick="frmNextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=2>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintEigyosyoKensu %>>
<!--		<input type="hidden" name="selShiiresakiList" value=<% = aglngShiiresakiCd %>>-->
		<input type="hidden" name="txtFrom" value=<% = aglngEigyosyoFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngEigyosyoTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrEigyosyo %>>
		</form>
		<!--次ボタン用フォーム-->
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=1>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintEigyosyoKensu %>>
<!--		<input type="hidden" name="selShiiresakiList" value=<% = aglngShiiresakiCd %>>-->
		<input type="hidden" name="txtFrom" value=<% = aglngEigyosyoFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngEigyosyoTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrEigyosyo %>>
		<input type="hidden" name="chkShinsei" value =<% =agintShinseiChk%>>
		</form>
		</body>
		</html>
		<%
	case BUTTON_NEXT
		%>
		<table width=100% align=center border=0 cellspacing=0 cellpadding=0>
			<tr>
				<td nowrap align=center height=27px valign=top>
				<input type="button" value="前のデータ" id="button1" name="button1" disabled>
				</td>
				<td nowrap align=center height=27px valign=top>
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="frmNextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--次ボタン用フォーム-->
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=1>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintEigyosyoKensu %>>
<!--		<input type="hidden" name="selShiiresakiList" value=<% = aglngShiiresakiCd %>>-->
		<input type="hidden" name="txtFrom" value=<% = aglngEigyosyoFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngEigyosyoTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrEigyosyo %>>
		<input type="hidden" name="chkShinsei" value =<% =agintShinseiChk%>>
		</form>
		</body>
		</html>
		<%
	end select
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
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'*			  : 2011/05/17 Ver 11.5.17 申請情報・緊急連絡先情報の追加、お知らせ自動登録機能追加  by 高木
'************************************************************************
dim apintIndx 
dim apintShiiresakiCd
	'HTML文作成
	%>
	<table width="240px" height=20px align="center" border="1" cellspacing="1" cellpadding="2" 
		bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr align="center">
		<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %>>
		<font color=white>件数：</font>
		<font color=white><strong><% = aglngEigyosyoTotal %></strong></font>
		<font color=white>
		件（<% = aglngRcdNum/CInt(agintEigyosyoKensu)+1%> / <% = (aglngEigyosyoTotal+CInt(agintEigyosyoKensu)-1)\CInt(agintEigyosyoKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="240px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
	<td width=45px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>コード</font></td>
	<td width=165px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>営業所名</font></td>
	<td width=40px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>申請</font></td>
	</tr>
	<%
'	apintIndx = 0
'	apintShiiresakiCd=99999
	Do until apintIndx > ubound(agstrTblData,2) 
	'	if clng(apintShiiresakiCd)<>clng(agstrTblData(0,apintIndx)) then
	'		apintShiiresakiCd=clng(agstrTblData(0,apintIndx))
		%>
		<!--<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2><%=agstrTblData(3,apintIndx)%></td>
		</tr>-->
		<% 'else %>	
		
	  <%
	  %>
		<tr bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--営業所CD-->
		  <%
			if agstrTblData(4,apintIndx) = "有" then
				agintShinseiFlg = "1"
			else
				agintShinseiFlg = "0"
			end if
		  %>
			<td width=45px align=right><a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx) %>,<% = agstrTblData(1,apintIndx) %>,<%=agintShinseiFlg%>);frmMeisai.submit();"><% = agstrTblData(1,apintIndx) %></a></td>
			<!--営業所名-->
			<td width=165px><a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx) %>,<% = agstrTblData(1,apintIndx) %>,<%=agintShinseiFlg %>);frmMeisai.submit();"><% = agstrTblData(2,apintIndx) %></a></td>
			<!--申請-->
			<td width=40px align=center><font color="Red"><% = agstrTblData(4,apintIndx) %></a></td>
		</tr>
		<%
		 apintIndx = apintIndx + 1
		'end if
	Loop
	%>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidShiiresakiCd">		   
		<input type="hidden" name="hidEigyosyoCd">			   
		<input type="hidden" name="hidShinseiChk">
	</form>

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
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	<input type="hidden" name="selHyoujiKensuList" value="<% = agintEigyosyoKensu %>">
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
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'************************************************************************
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています<br>
	検索をやり直してください</font></strong>
	<p>
	<FORM action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="hidden" name="selHyoujiKensuList" value="<% = agintEigyosyoKensu %>">
	<INPUT type="submit" value="検索画面に戻る" id=button1 name=subBack>
	</FORM>	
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
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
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
Sub asEditHTML_ShiiresakiM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_ShiiresakiM() 
'*  版数　　　: 001
'*  機能概要　: 仕入先CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim apintIdx	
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
	<td align="center"><font color="white">仕入先営業所検索</font></td>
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
				<%	for apintIdx=5 to 25 step 5
					if apintIdx=cint(agintEigyosyoKensu) then
					%>
							<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
					<%else%>
							<option value="<%=apintIdx%>"><%=apintIdx%></option>
					<%end if
					next%>
				</select>件
			</td>
		</tr>
		<!--<tr>
			<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" ><font color="white">仕入先</font></td>
			<td nowrap align="center" width="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="10" id="ShiiresakiCdList" name="selShiiresakiList" style="WIDTH:160px" align="center">
				<%
					'call csMakeList(agstrShiiresakiData,0,1,"NOSELECT",True,aglngTotalData)
				%>	
				</select>
			</td>
		</tr>-->
<%
end sub
%>
		
<%
Sub asNullHTML_ShiiresakiM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_ShiiresakiM() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function afShiiresakiM_NONE_HTML()
	{
		parent.location.href="shiiresakimdata_none.asp?xMsg=仕入先マスタに該当データがありませんでした";
	}
	-->
	</script>
	<body onload="afShiiresakiM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_ShiiresakiM()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_ShiiresakiM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/08 Ver 001 版数を001とする  by 田中
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function afShiiresakiM_ERROR_HTML()
	{
		parent.location.href="shiiresakimdata_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="afShiiresakiM_ERROR_HTML();">
	</body>
	</html>
<%	
end sub
%>
