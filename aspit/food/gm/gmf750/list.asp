<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 1.0.0 
'*  機能概要　　　: 廃棄理由マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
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

//明細表示用
function asDataSend(xHaikiKbn,xHaikiRiyuuCd)
{
	//明細表示用
	frmMeisai.hidHaikiKbn.value = xHaikiKbn;
	//明細表示用
	frmMeisai.hidHaikiRiyuuCd.value = xHaikiRiyuuCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//-->
</script>
</head>

<%
	call csSetCookie

	Dim agstrTblData()		    '検索結果データ	
	Dim aglngRcdNum			    'レコードナンバー
	Dim aglngTotalData		    '検索データ総数
	Dim agstrResultFlg          '検索結果フラグ
	Dim aglngHaikiKbn           '廃棄区分
	Dim aglngHaikiRiyuuFrom		'廃棄理由検索範囲From
	Dim aglngHaikiRiyuuTo		'廃棄理由検索範囲To
	Dim aglngHaikiRiyuuCd		'廃棄理由CD
	Dim aglngHaikiRiyuuTotal	'検索データトータル件数
	Dim agintHaikiRiyuuKensu	'検索データ表示件数
	Dim agstrHaikiRiyuu			'廃棄理由名称
	Dim aglngCnt_i		        'カウンタ
	Dim agstrKensakuNm		    '検索条件名称

	'メイン
		call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	'表示件数
	agintHaikiRiyuuKensu = Request("selHyoujiKensuList")
	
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
		<td ALIGN="center"><font color=white>廃棄理由検索</font></td>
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
						<%	
						for aglngCnt_i=5 to 25 step 5
							if aglngCnt_i=cint(agintHaikiRiyuuKensu) then	%>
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
				<td width="55px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">廃棄区分</font></td>
				<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
					<SELECT name="selHaikiKbn" style="HEIGHT: 22px;WIDTH: 80px;">
						<OPTION value="" <%if aglngHaikiKbn="" then %>SELECTED<%end if%>>選択なし</OPTION>
						<OPTION value="0" <%if aglngHaikiKbn="0" then %>SELECTED<%end if%>>メニュー</OPTION>
						<OPTION value="1" <%if aglngHaikiKbn="1" then %>SELECTED<%end if%>>食材</OPTION>
					</SELECT>
			<tr>
				<td nowrap width=55px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>コード</font>
				</td>
				<td nowrap bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 28px" maxlength="2" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 28px" maxlength="2" style="text-align:right">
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
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
		 onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id=button1 name=button1>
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
		aglngHaikiRiyuuFrom = 0
	else
		aglngHaikiRiyuuFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngHaikiRiyuuTo = 9999
	else
		aglngHaikiRiyuuTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrHaikiRiyuu = ""
	else
		agstrHaikiRiyuu = Request("txtKana")
	end if
	aglngHaikiKbn = Request("selHaikiKbn")
	
	'検索条件名称表示設定
	if agstrHaikiRiyuu="" then
		agstrKensakuNm = "無し"
	else
		agstrKensakuNm = "＊" & agstrHaikiRiyuu & "＊"
	end if
	
	'SQL文
	xStr = "SELECT 廃棄区分,廃棄理由CD,廃棄理由名称 FROM M_廃棄理由"
	xStr = xStr & " WHERE 廃棄理由CD >= " & aglngHaikiRiyuuFrom
	xStr = xStr & " AND 廃棄理由CD <= " & aglngHaikiRiyuuTo
	xStr = xStr & " AND 企業CD = " & Session("wk_ComCD")
	if aglngHaikiKbn <> "" then
	    xStr = xStr & " AND 廃棄区分 = " & aglngHaikiKbn
	end if
	if agstrHaikiRiyuu <> "" then
		xStr = xStr & " AND 廃棄理由名称 LIKE '%" & agstrHaikiRiyuu & "%'"
	end if
	xStr = xStr & " ORDER BY 廃棄区分,廃棄理由CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHaikiRiyuuKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		aglngHaikiRiyuuTotal = 0
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		aglngHaikiRiyuuTotal = 0
		call asDelHTML
    case SQL_NG
    '異常終了時
		aglngHaikiRiyuuTotal = 0
        call asErrorHTML		
	case else
	'HTML文作成
		'検索データ総数設定
		aglngHaikiRiyuuTotal = aglngTotalData
		call asEditHTML
	end select
end sub

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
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
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHaikiRiyuuKensu %>>
		<input type="hidden" name="selHaikiKbn" value=<% = aglngHaikiKbn %>>
		<input type="hidden" name="txtFrom" value=<% = aglngHaikiRiyuuFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngHaikiRiyuuTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrHaikiRiyuu %>"></FORM>
	<!--次ボタン用フォーム-->
	<FORM action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=1>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHaikiRiyuuKensu %>>
		<input type="hidden" name="selHaikiKbn" value=<% = aglngHaikiKbn %>>
		<input type="hidden" name="txtFrom" value=<% = aglngHaikiRiyuuFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngHaikiRiyuuTo %>>
		<input type="hidden" name="txtKana" value="<% = agstrHaikiRiyuu %>"></FORM>
</BODY>
</HTML>
<%
end sub

Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
    Dim apintHaikiKbn_Sv
    Dim apintIndx

	'HTML文作成
	%>
	<table width="265px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
	bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr ALIGN="center">
		<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %>>
		<font color=white>件数：</font>
		<font color=white><strong><% = aglngHaikiRiyuuTotal %></strong></font>
		<font color=white>
		件（<% = aglngRcdNum/CInt(agintHaikiRiyuuKensu)+1%> / <% = (aglngHaikiRiyuuTotal+CInt(agintHaikiRiyuuKensu)-1)\CInt(agintHaikiRiyuuKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="265px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
	<td width=50px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>コード</font></td>
	<td width=190px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>廃棄理由名称</font></td>
	</tr>
	<%
	apintIndx = 0
	apintHaikiKbn_Sv=99999
	Do until apintIndx > ubound(agstrTblData,2) 
		if clng(apintHaikiKbn_Sv)<>clng(agstrTblData(0,apintIndx)) then
			apintHaikiKbn_Sv=clng(agstrTblData(0,apintIndx))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2>
            <% if agstrTblData(0,apintIndx) = "0" then %>            			
                メニュー
            <% else %>
                食材
            <% end if %>                            
			</td>
		</tr>
		<% else %>	
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--廃棄理由CD-->
			<td align="right">
			<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(1,apintIndx)%>);frmMeisai.submit();"><% = agstrTblData(1,apintIndx) %></a></td>
			<!--廃棄理由名称-->
			<td>
			<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(1,apintIndx)%>);frmMeisai.submit();"><% = agstrTblData(2,apintIndx) %></a></td>
		</tr>
		<%
		 apintIndx = apintIndx + 1
		end if
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidHaikiKbn">
			<input type="hidden" name="hidHaikiRiyuuCd">
			</form>
	</table>
	<%
end sub

Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHaikiRiyuuKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
	<%
end sub

Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>ユーザによりデータが削除されています<BR>
		検索をやり直してください</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHaikiRiyuuKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
	<%
end sub

Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/17 Ver 1.0.0 版数を001とする  by 田代
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">処理がタイムアウトになりました<br>時間をおいて再度実行してください</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHaikiRiyuuKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>