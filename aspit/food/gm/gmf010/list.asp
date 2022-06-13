<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 企業マスタの検索画面を作成
'*  備考            :
'*  更新履歴        : 2001/01/23 Ver 001 版数を001とする by 田中
'*                  : 2001/03/16 Ver 002 ﾓｼﾞｭｰﾙの簡略化 by 山村
'*                  : 2011/06/17 Ver 11.6.17 変更申請追加 by T.Yamamura
'*                  : Rev 12.7.12 FTP食材マスタのCSVフォーマット対応(ﾗｼﾞｵﾎﾞﾀﾝﾗﾍﾞﾙ選択可対応) by tamura
'*                  : Rev 17.1.18  レスポンス対応（銀行・銀行支店セレクトをajaxにて処理）WITH(NOLOCK)追加 by 酒匂
'*                  : Rev 22.6.13　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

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
function asDataSend(apintKigyoCd)
{
	//明細表示用
	frmMeisai.txtKigyoCd.value = apintKigyoCd;
}
//-->
</script>


<%
	call csSetCookie
	
	Dim agstrTblData()		'検索結果データ	
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalCnt		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngFrom			'企業検索範囲From
	Dim aglngTo				'企業検索範囲To
	Dim aglngCnt		    'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu	'表示件数
	Dim agstrShinsei     	'変更申請
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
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
	<table width="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>>"
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color=white>企業検索</font></td></tr>
	</table>
	<table width="240px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup width="55px" bgcolor="<% = MASTER_TABLE_TITLE %>"></colgroup>
	<colgroup bgcolor="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td nowrap><font color="white">表示件数</font></td>
		<td nowrap>
			<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
<%
		for aglngCnt=5 to 25 step 5
			if aglngCnt=cint(agintHyoujiKensu) then
%>
				<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
<%			else	%>
				<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
<%			end if
		next
%>
			</select>件
		</td>
	</tr>
	<tr>
		<td nowrap><font color="white">コード</font></td>
		<td nowrap>
			<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
			～
			<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
		</td>
	</tr>
	<tr>
		<td nowrap><font color="white">名称</font></td>
		<td nowrap>
			＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 140px">＊
		</td>
	</tr>
	<tr>
		<td nowrap><font color="white">変更申請</font></td>
		<td nowrap>
			<label for="chkShinsei">
				<input type="checkbox" name="chkShinsei" id="chkShinsei" value="1">申請中のみ
			</label>
		</td>
	</tr>
	</table>
	<p>
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
	 onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}"
	 id="button1" name="btnSearch">
	<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
	</form>
	</center>
</body>
</html>
<%
		exit sub
	end if
	
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	'検索範囲設定
	if Request("txtFrom")="" then
		aglngFrom = 0
	else
		aglngFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngTo = 99999999
	else
		aglngTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	if Request("chkShinsei")="" then
		agstrShinsei = ""
	else
		agstrShinsei = Request("chkShinsei")
	end if
	
	'SQL文
	xStr = "select M_企業.企業CD,M_企業.企業名称, "
	xStr = xStr & " '申請' = case when M_企業_申請.企業CD is not null then '有' else '　' end "
	xStr = xStr & " from M_企業  WITH(NOLOCK)"
	xStr = xStr & " left join M_企業_申請  WITH(NOLOCK)"
	xStr = xStr & " on M_企業.企業CD = M_企業_申請.企業CD AND "
	xStr = xStr & " M_企業_申請.反映済フラグ = '0' "
    xStr = xStr & " where M_企業.企業CD >= " & aglngFrom & " and M_企業.企業CD <= " & aglngTo	
	if agstrKensakuNm <> "" then
		xStr = xStr & " and M_企業.企業名称 like '%" & agstrKensakuNm & "%'"
	end if
	if agstrShinsei <> "" then
		xStr = xStr & " and M_企業_申請.企業CD is not null "
	end if
	xStr = xStr & " order by 企業CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalCnt,agstrTblData,true)

	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(1)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDisplayMsg(2)
	case SQL_NG
	'エラー時
		call asDisplayMsg(9)
	case else
	'HTML文作成
		call asEdithtml
	end select
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名      : Sub asEdithtml()
'*  版数        : 001
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/03/13 Ver 001 版数を001とする  by 山村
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
	<TABLE WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<TR>
			<TD NOWRAP align="center" height="27px" valign="top">
				<INPUT type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%>
				onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();">
			</TD>
			<TD NOWRAP align="center" height="27px" valign="top">
				<INPUT type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%>
				onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();">
			</TD>
		</TR>
	</TABLE>
<%
	end if
	
	'結果表示	
	call asKekkaTbl
%>
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<input type="hidden" name="chkShinsei" value="<% = agstrShinsei %>">
	</FORM>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名      : Sub asKekkaTbl()
'*  版数        : 001
'*  機能概要    : 検索結果のテーブルHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2000/01/23 Ver 001 版数を001とする  by 田中
'************************************************************************
%>
	<table width="250px" height="20px" align="center" border="1" cellspacing="1" cellpadding="1"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngTotalCnt %></strong></font>
			<font color="white">
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalCnt+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="250px" align="center" border="1" cellspacing="1" cellpadding="1"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="40px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font>
		</td>
		<td width="170px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業名称</font>
		</td>
		<td width="40px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">申請</font>
		</td>
	</tr>
<%
	aglngCnt = 0
	Do until aglngCnt > ubound(agstrTblData,2) 
%>
	<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
		<!--企業CD-->
		<td align="right" width="40px"><a href="javascript:asDataSend(<% = agstrTblData(0,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(0,aglngCnt) %></a></td>
		<!--企業名称-->
		<td width="170px" style="word-break: break-all;">&nbsp;<a href="javascript:asDataSend(<% = agstrTblData(0,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
		<!--申請-->
		<td align="center" width="40px"><label><font color="#ff0000"><% = agstrTblData(2,aglngCnt) %></font></label></td>
	</tr>
<%
		aglngCnt = aglngCnt + 1
	Loop
%>
	</table>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="txtKigyoCd">  
	</form>
<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg
'*  版数        : 001
'*  機能概要    : ﾒｯｾｰｼﾞ文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	

%>
<body>
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
	</form>
	</center>
	<!--新規登録-->
	<form action="meisai.asp" method="POST" name="frmShinki" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="2">
	</form>
</body>
</html>
<%
end sub
%>

