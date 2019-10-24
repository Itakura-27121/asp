<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: オブジェクトマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2003/03/04 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MA_MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索範囲From＆Toのチェック
function afChkFromTo()
{	
	//名称検索SQLチェック
	<% csChkSQL "document.frmSearch.txtKana" %>
	return true;
}

//明細表示用
function afDataSend(xObjectKbn,xObjectNm)
{
	//明細表示用
	frmMeisai.hidObjectKbn.value = xObjectKbn;
	frmMeisai.hidObjectNm.value = xObjectNm;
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

	Dim agstrTblData()			'オブジェクト検索結果データ	
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrObjectKbn			'オブジェクト検索区分値
	Dim aglngObjectTotal		'オブジェクト検索データトータル件数
	Dim agintObjectKensu		'オブジェクト検索データ表示件数
	Dim agstrObjectKensakuNm	'オブジェクト検索条件名称
	Dim agstrObject				'オブジェクト名
	Dim aglngCnt_i				'カウンタ
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintObjectKensu = Request("selHyoujiKensuList")

	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<body onload="document.frmSearch.lstKubun.focus();">
		<center>
		<form action="list.asp" method="post" name="frmSearch" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<table width="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<tr bgcolor=<% = MASTER_TABLE_TITLE %>>
		<td nowrap width="240px" ALIGN="center"><font color=white>オブジェクト検索</font></td>
		</tr>
		</table>
		<table width="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
			<tr>
				<td nowrap width="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
				<font color="white">表示件数</font>
				</td>
				<td nowrap width="180px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
					<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
						<%	
						for aglngCnt_i=5 to 25 step 5
							if aglngCnt_i=cint(agintObjectKensu) then	%>
							<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
							<%else%>
							<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
							<%end if
						next
						%>
						</select>件</td>	</tr>
				</td>
			</tr>
			<tr>
				<td nowrap width="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">区分</font>
				</td>
				<td nowrap width="180px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="lstKubun" style="WIDTH:175px">
				<option value="T" selected>[T]able：ﾃｰﾌﾞﾙ</option>
				<option value="F">[F]unction：ﾌｧﾝｸｼｮﾝ(関数)</option>
				<option value="V">[V]iew：ﾋﾞｭｰ</option>
				<option value="TR">[TR]igger：ﾄﾘｶﾞ</option>
				<option value="P">[P]rocedure：ﾌﾟﾛｼｰｼﾞｬ</option>
				<option value="I">[I]ndex：ｲﾝﾃﾞｯｸｽ</option>
				</select>
				</td>
			</tr>
			<tr>
				<td nowrap width="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">名称</font>
				</td>
				<td nowrap width="180px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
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
	'オブジェクト検索
	if Request("lstKubun")="" then
		agstrObjectKbn = ""
	else
		agstrObjectKbn = Request("lstKubun")
	end if
	if Request("txtKana")="" then
		agstrObject = ""
	else
		agstrObject = Request("txtKana")
	end if

	'Where条件分作成
	xWhere = ""
	if agstrObjectKbn <> "" then
		xWhere = "WHERE ｵﾌﾞｼﾞｪｸﾄ区分 = '" & agstrObjectKbn & "' "
	end if
	if agstrObject <> "" then
		if xWhere <> "" then
			xWhere = xWhere & "AND ｵﾌﾞｼﾞｪｸﾄ名 like '%" & agstrObject & "%' "
		else
			xWhere = xWhere & "WHERE ｵﾌﾞｼﾞｪｸﾄ名 like '%" & agstrObject & "%' " 
		end if
	end if
	
	'SQL文
	xStr = "SELECT ｵﾌﾞｼﾞｪｸﾄ区分,ｵﾌﾞｼﾞｪｸﾄ名 FROM MANAGE_ｵﾌﾞｼﾞｪｸﾄ "
	xStr = xStr & xWhere
	xStr = xStr & "ORDER BY ｵﾌﾞｼﾞｪｸﾄ区分,ｵﾌﾞｼﾞｪｸﾄ名"

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintObjectKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		aglngObjectTotal = 0
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		aglngObjectTotal = 0
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		'検索データ総数設定
		aglngObjectTotal = 0
		call asErrorHTML
	case else
	'HTML文作成
		'検索データ総数設定
		aglngObjectTotal = aglngTotalData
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
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by toho大森
'************************************************************************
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
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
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
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintObjectKensu %>">
		<input type="hidden" name="lstKubun" value="<% = agstrObjectKbn %>">
		<input type="hidden" name="txtKana" value="<% = agstrObject %>"></form>
	<!--次ボタン用フォーム-->
	<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintObjectKensu %>">
		<input type="hidden" name="lstKubun" value="<% = agstrObjectKbn %>">
		<input type="hidden" name="txtKana" value="<% = agstrObject %>"></form>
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
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by toho大森
'************************************************************************
Dim apstrObjectKbn
	'HTML文作成
	%>
	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr align="center">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngObjectTotal %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(agintObjectKensu)+1%> / <% = (aglngObjectTotal+CInt(agintObjectKensu)-1)\CInt(agintObjectKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="240px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td colspan=2 width="240px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">オブジェクト</font></td>
	</tr>
	<tr>
		<td width="30px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">区分</font></td>
		<td width="210px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">名称</font></td>
	</tr>
	<%
	aglngCnt_i = 0
	apstrObjectKbn="ZZZZZ"
	Do until aglngCnt_i > ubound(agstrTblData,2) 
		if apstrObjectKbn <> agstrTblData(0,aglngCnt_i) then
			apstrObjectKbn = agstrTblData(0,aglngCnt_i)
		%>
		<% else %>	
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--オブジェクト区分-->
			<td width="30px" align="right"><a href="javascript:afDataSend('<% = agstrTblData(0,aglngCnt_i) %>','<% = agstrTblData(1,aglngCnt_i) %>');frmMeisai.submit();"><% = agstrTblData(0,aglngCnt_i) %></a></td>
			<!--オブジェクト名-->
			<td width="210px"><a href="javascript:afDataSend('<% = agstrTblData(0,aglngCnt_i) %>','<% = agstrTblData(1,aglngCnt_i) %>');frmMeisai.submit();"><% = agstrTblData(1,aglngCnt_i) %></a></td>
		</tr>
		<%
		aglngCnt_i = aglngCnt_i + 1
		end if
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidObjectKbn">
			<input type="hidden" name="hidObjectNm"></form>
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
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by toho大森
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintObjectKensu %>>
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
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintObjectKensu %>>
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
'*  更新履歴　: 2003/03/05 Ver 001 版数を001とする  by toho大森
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています<br>
	検索をやり直してください</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintObjectKensu %>>
	</form>	
	</center>
	</body>
	</html>
	<%
end sub
%>
