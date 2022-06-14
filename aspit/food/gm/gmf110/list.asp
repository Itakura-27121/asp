<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 仕入先マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/05 Ver 001 版数を001とする  by 田中
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*                : 2011/05/18 Rev 11.5.18 ユーザー項目変更申請対応 by 江崎
'*                : Rev 17.3.2  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*                : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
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
function asDataSend(apintShiireCd)
{
	//明細表示用
	frmMeisai.hidShiiresakiCd.value = apintShiireCd;
}

//-->
</script>
</head>

<%

	call csSetCookie

	Dim agstrTblData()			'検索結果データ	
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim aglngShiiresakiFrom		'仕入先検索範囲From
	Dim aglngShiiresakiTo		'仕入先検索範囲To
	Dim aglngShiiresakiTotal	'検索データトータル件数
	Dim agintShiiresakiKensu	'検索データ表示件数
	Dim agstrShiiresaki			'仕入先名称
	Dim aglngCnt_i				'カウンタ
	Dim agstrKensakuNm			'検索条件名称
	Dim aglngShiiresakiCd		'仕入先CD
	Dim agintSinsei				'変更申請
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub

	'表示件数
	agintShiiresakiKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<body onload="document.frmSearch.txtFrom.focus();">
		<center>
		<form action="list.asp" method="post" name="frmSearch" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<table width="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr bgcolor=<% = MASTER_TABLE_TITLE %>>
		<td ALIGN="center"><font color=white>仕入先検索</font></td>
		</tr>
		</table>
		<table width="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
			<tr>
				<td nowrap width="55px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
				<font color="white">表示件数</font>
				</td>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" >
					<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
					<%	for aglngCnt_i=5 to 25 step 5
						if aglngCnt_i=cint(agintShiiresakiKensu) then
						%>
								<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
						<%else%>
								<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
						<%end if
						next%>
					</select>件
				</td>
			</tr>
			<tr>
				<td nowrap width=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>コード</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=8 style="text-align:right">
				</td>
			</tr>
			<tr>
				<td nowrap width=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>名称</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 140px">＊
				</td>
			</tr>
			<tr>
				<td nowrap width=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>変更申請</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="checkbox" name="chkShinsei" 
				       onclick="if(chkShinsei.checked==true){chkShinsei.value=1;}">申請中のみ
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

		if Request("txtFrom")="" then
			aglngShiiresakiFrom = 0
		else
			aglngShiiresakiFrom = Request("txtFrom")
		end if
		if Request("txtTo")="" then
			aglngShiiresakiTo = 99999999
		else
			aglngShiiresakiTo = Request("txtTo")
		end if
		if Request("txtKana")="" then
			agstrShiiresaki = ""
		else
			agstrShiiresaki = Request("txtKana")
		end if
		agintSinsei = Request("chkShinsei")

	'検索条件名称表示設定
	if agstrShiiresaki="" then
		agstrKensakuNm = "無し"
	else
		agstrKensakuNm = "＊" & agstrShiiresaki & "＊"
	end if
		
	'SQL文
	xStr = "    Select M_仕入先.仕入先CD," & _
	       "           M_仕入先.仕入先名称," & _
	       "           case when M_仕入先_申請.仕入先CD is not null then '有' else '　' end" & _
	       "      from M_仕入先 WITH(NOLOCK)" & _
	       " left join M_仕入先_申請 WITH(NOLOCK) on " & _
	       "           M_仕入先.仕入先CD = M_仕入先_申請.仕入先CD " & _
	       "      and  M_仕入先_申請.反映済ﾌﾗｸﾞ = 0 " & _
	       " where M_仕入先.仕入先CD >= " & aglngShiiresakiFrom & _
	       "   and M_仕入先.仕入先CD <= " & aglngShiiresakiTo
	
	if agstrShiiresaki <> "" then
		xStr = xStr & " and M_仕入先.仕入先名称 like '%" & agstrShiiresaki & "%'"
	end if

	If agintSinsei = "1" Then
		xStr = xStr & " AND M_仕入先_申請.仕入先CD is not null"
	End If

	xStr = xStr & " order by M_仕入先.仕入先CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintShiiresakiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		aglngShiiresakiTotal = 0
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		aglngShiiresakiTotal = 0
		call asDelHTML
	case else
	'HTML文作成
		'検索データ総数設定
		aglngShiiresakiTotal = aglngTotalData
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
'*  更新履歴　: 2000/02/05 Ver 001 版数を001とする  by 田中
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
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintShiiresakiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngShiiresakiFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngShiiresakiTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrShiiresaki %>>
        <input type="hidden" name="chkShinsei" value=<% = agintSinsei %>>
		</form>
		</body>
		</html>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<table width=100% align=center border=0 cellspacing=0 cellpadding=0>
			<tr>
				<td nowrap align=center height=27px valign=top><input type="button" value="前のデータ" id="button1" name="button1"onclick=frmBeforedata.submit();></td>
				<td nowrap align=center height=27px valign=top><input type="button" value="次のデータ" id="button1" name="button1" onclick=frmNextdata.submit();></td>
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
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintShiiresakiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngShiiresakiFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngShiiresakiTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrShiiresaki %>>
        <input type="hidden" name="chkShinsei" value=<% = agintSinsei %>>
		</form>
		<!--次ボタン用フォーム-->
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=1>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintShiiresakiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngShiiresakiFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngShiiresakiTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrShiiresaki %>>
        <input type="hidden" name="chkShinsei" value=<% = agintSinsei %>>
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
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintShiiresakiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngShiiresakiFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngShiiresakiTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrShiiresaki %>>
        <input type="hidden" name="chkShinsei" value=<% = agintSinsei %>>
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
'*  更新履歴　: 2000/02/05 Ver 001 版数を001とする  by 田中
'*            : 2011/05/17 Rev 11.5.17 表示項目に「申請」を追加 by 江崎
'************************************************************************
	%>
	<table width="240px" height=20px align="center" border="1" cellspacing="1" cellpadding="2" 
		bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr align="center">
		<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %>>
		<font color=white>件数：</font>
		<font color=white><strong><% = aglngShiiresakiTotal %></strong></font>
		<font color=white>
		件（<% = aglngRcdNum/CInt(agintShiiresakiKensu)+1%> / <% = (aglngShiiresakiTotal+CInt(agintShiiresakiKensu)-1)\CInt(agintShiiresakiKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="240px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
	<td width=65px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>コード</font></td>
	<td width=165px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>仕入先名称</font></td>
	<td width=50px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>申請</font></td>
	</tr>
	<%
	aglngCnt_i = 0
	Do until aglngCnt_i > ubound(agstrTblData,2) 
		%>
		<tr bgcolor=<% = MASTER_TABLE_FIELD %>>
			<!--仕入先CD-->
			<td width=65px align=right><a href="javascript:asDataSend(<% = agstrTblData(0,aglngCnt_i) %>);frmMeisai.submit();"><% = agstrTblData(0,aglngCnt_i) %></a></td>
			<!--仕入先名称-->
			<td style="word-break: break-all; width:165px;"><a href="javascript:asDataSend(<% = agstrTblData(0,aglngCnt_i) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt_i) %></a></td>
			<!--申請-->
			<td width=50px align=center><font color="red"><% = agstrTblData(2,aglngCnt_i) %></font></td>
		</tr>
		<%
		aglngCnt_i = aglngCnt_i + 1
	Loop
	%>
	</table>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidShiiresakiCd">		   
	</form>
	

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
'*  更新履歴　: 2000/02/05 Ver 001 版数を001とする  by 田中
'************************************************************************
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="hidden" name="selHyoujiKensuList" value="<% = agintShiiresakiKensu %>">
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
'*  更新履歴　: 2000/02/05 Ver 001 版数を001とする  by 田中
'************************************************************************
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています<br>
	検索をやり直してください</font></strong>
	<p>
	<FORM action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="hidden" name="selHyoujiKensuList" value="<% = agintShiiresakiKensu %>">
	<INPUT type="submit" value="検索画面に戻る" id=button1 name=subBack>
	</FORM>	
	</center>
	</body>
	</html>
	<%
end sub
%>