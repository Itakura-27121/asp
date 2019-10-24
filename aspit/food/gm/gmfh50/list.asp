<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : list.asp
'*  版数            : 001
'*  機能概要        : 物流センターマスタの検索画面を作成
'*  備考            :
'*  更新履歴        : 2011/03/31 Ver 001 版数を001とする by 木下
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
function asDataSend(xCd,xNm)
{
	//明細表示用
	frmMeisai.hidButuryuCd.value = xCd;
	frmMeisai.hidButuryuNm.value = xNm;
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
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup width="55px" bgcolor="<% = MASTER_TABLE_TITLE %>"></colgroup>
	<colgroup bgcolor="<% = MASTER_TABLE_FIELD %>"></colgroup>
	  <tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color=white>物流センター検索</font></td>
	</tr>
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
			<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right">
			～
			<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right">
		</td>
	</tr>
	<tr>
		<td nowrap><font color="white">名称</font></td>
		<td nowrap>
			＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 140px">＊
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
	
	
	'SQL文
	xStr = "select 物流ｾﾝﾀｰCD,物流ｾﾝﾀｰ名称 from M_物流ｾﾝﾀｰ where 仕入先CD = "  & Session("Wk_ComCd")


	'画面に入力がある場合のみ条件に追加	
	If (aglngFrom <> "") Then
		xStr = xStr & " and 物流ｾﾝﾀｰCD >= " & aglngFrom 
    End If

	If (aglngTo <> "") Then
		xStr = xStr & " and 物流ｾﾝﾀｰCD <= " & aglngTo	
    End If

	If (agstrKensakuNm <> "") Then
		xStr = xStr & " and 物流ｾﾝﾀｰ名称 like '%" & agstrKensakuNm & "%'"
	End if

	xStr = xStr & " order by 物流ｾﾝﾀｰCD"
	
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
'*  更新履歴    : 2011/03/30 Ver 001 版数を001とする  by 木下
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
'*  更新履歴    : 2011/03/30 Ver 001 版数を001とする  by 木下
'************************************************************************
%>

	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="1"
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
	<table width="240px" align="center" border="1" cellspacing="1" cellpadding="1"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	  <tr>
		<td width="60px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font>
		</td>
		<td  width="180px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">物流センター名</font>
		</td>
	  </tr>
<%
	aglngCnt = 0
	Do until aglngCnt > ubound(agstrTblData,2) 
%>
	  <tr bgcolor="<% = MASTER_TABLE_FIELD %>">
		<!--★ 物流センターCD-->
		<td align="right" width="60px"><a href="javascript:asDataSend(<% = agstrTblData(0,aglngCnt)%>,'<%=agstrTblData(1,aglngCnt)%>');frmMeisai.submit();"><% = agstrTblData(0,aglngCnt) %></a></td>
		<!--★ 物流センター名-->
		<td width="180px">&nbsp;<a href="javascript:asDataSend(<% = agstrTblData(0,aglngCnt)%>,'<%=agstrTblData(1,aglngCnt)%>');frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
	  </tr>
<%
		aglngCnt = aglngCnt + 1
	Loop
%>
	</table>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidButuryuCd" value="">  
		<input type="hidden" name="hidButuryuNm" value="">  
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
'*  更新履歴    : 2011/03/30 Ver 001 版数を001とする  by 木下
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 9
		apstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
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

