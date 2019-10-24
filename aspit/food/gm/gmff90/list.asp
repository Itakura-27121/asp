<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 小口現金科目マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2009/02/04 Ver 001 版数を001とする  by 東嶋
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</HEAD>

<SCRIPT Language="JavaScript">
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
	
	//名称チェック
	<% csChkLength "document.frmSearch.txtKana","20" %>

	return true;
}

//明細表示用
function afDataSend(xCd,xECd,xEName)
{
	//明細表示用
	frmMeisai.hidKamokuCd.value = xCd;
	frmMeisai.hidEigyoukuNo.value = xECd;
	frmMeisai.hidEigyoukuName.value = xEName;

}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//-->
</SCRIPT>

<%
	call csSetCookie
	
	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt				'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu		'表示件数
	Dim agKigyoCd			'企業コード
	dim apEigyouIdCnt       '営業所件数
	dim apstrEigyouTbl()	'営業所格納変数
	dim icount				'ループ用変数
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	agKigyoCd=Session("wk_ComCD")
	
	if  asGetEigyouNameList = false then exit sub'リストボックス用ﾃﾞｰﾀ読み込み（営業所）
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<BODY onload="document.frmSearch.txtFrom.focus();">
		<CENTER>
			<FORM action="list.asp" method="post" name="frmSearch" target="fraList">
				<INPUT type="hidden" name="hidKensakuHoukou" value="0">
				<INPUT type="hidden" name="hidRcdNumber" value="0">
				<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
				<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
					<TD ALIGN="center"><FONT color=white>仕分グループ検索</FONT></TD></TR>
				</table>
				<table WIDTH="240px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
				 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
				<TR>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
						<font color="white">営業所</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
					
					<select size="5" id="BusyoCdList" name="selBusyoList" style="WIDTH:100%">
					<%
						for icount = 0 to apEigyouIdCnt - 1
							%><option value="<% = apstrEigyouTbl(0,icount) %>" ><% = apstrEigyouTbl(1,icount) %></option><%
						next 
					%>	
						<option value="9999" >全営業所</option>
					</select></td>
				
				</TR>
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
						<font color="white">表示件数</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" >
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
				<TR>
					<TD NOWRAP WIDTH=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
						<FONT color=white>コード</FONT></TD>
					<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %> >
						<INPUT type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength=4 style="text-align:right">
						～
						<INPUT type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength=4 style="text-align:right"></TD></TR>
				<TR>
					<TD NOWRAP WIDTH=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
						<FONT color=white >名称</FONT></TD>
					<TD NOWRAP bgcolor=<% = MASTER_TABLE_FIELD %> >
					＊<INPUT type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px" maxlength="20">＊</TD></TR>
				</TABLE>
				<P>
					<INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
					 onclick=" if (afChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id=button1 name=button1>
					<INPUT type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id=reset1 name=reset1></FORM></CENTER>
		</BODY>
		</HTML>
		<%
		exit sub
	else		'********** 初期画面用%>
				<INPUT type="hidden" name="hidKensakuHoukou" >
				<INPUT type="hidden" name="hidRcdNumber">
				<INPUT type="hidden"name="selBusyoList">
				<INPUT type="hidden" name="selHyoujiKensuList" >
				<INPUT type="hidden"  name="selHyoujiKensuList" >
				<INPUT type="hidden" name="txtFrom">
				<INPUT type="hidden" name="txtTo" >
				<INPUT type="hidden" name="txtKana" >
		
		<%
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
	
	'ﾃﾞｰﾀ抽出SQL
	call asDataGet
	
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
		call csOutputLogTxt(err.number, "afMain(list.asp):" & err.Description, "Error","gmf30")
		call asErrorHTML
	case else

		'HTML文作成
		call asEdithtml
	end select
end sub
%>

<%
Sub asDataGet()
'************************************************************************
'*  関数名　　: Sub asDataGet() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ抽出SQL
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/04 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	dim xlngBrcCd
	
	'SQL文
	xStr = ""
	xStr = xStr & "SELECT M_仕分ｸﾞﾙｰﾌﾟ.営業所CD"
	xStr = xStr & "     , M_仕分ｸﾞﾙｰﾌﾟ.仕分ｸﾞﾙｰﾌﾟCD"
	xStr = xStr & "     , M_仕分ｸﾞﾙｰﾌﾟ.仕分ｸﾞﾙｰﾌﾟ名称"
	xStr = xStr & "     ,(CASE WHEN M_仕分ｸﾞﾙｰﾌﾟ.営業所CD = 0 THEN '未設定' ELSE "
	xStr = xStr & "      (CASE WHEN M_仕分ｸﾞﾙｰﾌﾟ.営業所CD = 9999 THEN '全営業所' ELSE M_仕入先営業所.営業所略称 END) END) AS 営業所略称 "
	'xStr = xStr & "     , M_仕入先営業所.営業所略称"
	xStr = xStr & "     , 1 AS 順番"
	xStr = xStr & "  FROM M_仕分ｸﾞﾙｰﾌﾟ"
	xStr = xStr & "  LEFT JOIN"
	xStr = xStr & "       M_仕入先営業所"
	xStr = xStr & "    ON M_仕分ｸﾞﾙｰﾌﾟ.仕入先CD = M_仕入先営業所.仕入先CD"
	xStr = xStr & "   AND M_仕分ｸﾞﾙｰﾌﾟ.営業所CD = M_仕入先営業所.営業所CD"
	xStr = xStr & " WHERE M_仕分ｸﾞﾙｰﾌﾟ.仕分ｸﾞﾙｰﾌﾟCD >= " & aglngFrom
	xStr = xStr & "   AND M_仕分ｸﾞﾙｰﾌﾟ.仕分ｸﾞﾙｰﾌﾟCD <= " & aglngTo 
	xStr = xStr & "   AND M_仕分ｸﾞﾙｰﾌﾟ.仕入先CD = " & agKigyoCd 
	
	select CASE clng(Session("Wk_BrcCd"))
		case 0		'店舗未選択ログイン
			if (Request("selBusyoList") <> "") then 
				xStr = xStr & " AND M_仕分ｸﾞﾙｰﾌﾟ.営業所CD=" & Request("selBusyoList")
			end if
		case else	'店舗選択ログイン
			if (Request("selBusyoList") = "") then 
				xStr = xStr & " AND (M_仕分ｸﾞﾙｰﾌﾟ.営業所CD=" & clng(Session("Wk_BrcCd")) & " or M_仕分ｸﾞﾙｰﾌﾟ.営業所CD=9999)"
			else
				xStr = xStr & " AND M_仕分ｸﾞﾙｰﾌﾟ.営業所CD=" & Request("selBusyoList")
			end if
			
	end select
	if agstrKensakuNm <> "" then
		xStr = xStr & " AND M_仕分ｸﾞﾙｰﾌﾟ.仕分ｸﾞﾙｰﾌﾟ名称 LIKE '%" & agstrKensakuNm & "%'"
	end if


End Sub
%>
<%
function asGetEigyouNameList()
'************************************************************************
'*  関数名　　: asGetKigyouName() 
'*  版数　　　: 001
'*  機能概要　: リストボックス用企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:  xflgas = 0 新規処理　　　= 1 更新処理
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	dim agstrResultFlg
	asGetEigyouNameList = false
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit function
	end if
	
	

	xstr = "SELECT 営業所CD, 営業所略称 FROM M_仕入先営業所 "
	xstr = xstr &  "where 仕入先CD = " & agKigyoCd 
	
	if Session("Wk_BrcCd") <> "0" then
		xstr = xstr & "and 営業所CD = " & clng(Session("Wk_BrcCd"))
	else
		xstr = xstr & " UNION SELECT 0, '未設定'"
	end if
	xstr = xstr & " UNION SELECT NULL, '選択なし'"


	agstrResultFlg = cfMkArraySearchData(xStr,apEigyouIdCnt, apstrEigyouTbl, false)
	Select Case agstrResultFlg
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" , "Error", "gmff90")
			Call asErrorHTML()
			Exit function
	End Select
	
	asGetEigyouNameList = true
	call cfCloseDatabase

end function
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/02/04 Ver 001 版数を001とする  by 東嶋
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
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrKensakuNm %>></FORM>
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
'*  更新履歴　: 2009/02/04 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apintKamokuCd
	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR ALIGN="center">
		<TD NOWRAP bgcolor=<% = MASTER_TABLE_TITLE %> height=15px>
			<FONT color=white>件数：</FONT>
			<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
			<FONT color=white>
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)</FONT></TD></TR>
	</TABLE>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" height=20px ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
		<TD width=50px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>コード</FONT></TD>
		<TD width=190px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><FONT color=white>仕分ｸﾞﾙｰﾌﾟ名称</FONT></TD></TR>
	<%
	aglngCnt = 0
	apintKamokuCd=99999
	Do until aglngCnt > ubound(agstrTblData,2) 
		if clng(apintKamokuCd)<>clng(agstrTblData(0,aglngCnt)) then
			apintKamokuCd=clng(agstrTblData(0,aglngCnt))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2>
			<!--科目名称-->
			<% if cfSetSpace(agstrTblData(3,aglngCnt)) = "　" then '未設定用%>
						<% = cfSetSpace(agstrTblData(3,aglngCnt))%>
			<% else %>
				
				
				<% = agstrTblData(3,aglngCnt) %>
				
			<% end if %>
			<% '集計科目のみのときの対応
				If (aglngCnt < ubound(agstrTblData,2) AND _
					cfSetSpace(agstrTblData(2,aglngCnt)) = "　") then
					if clng(apintKamokuCd)<>clng(agstrTblData(0,aglngCnt+1)) then
						aglngCnt = aglngCnt + 1
					end if
				Else
					'最終件が集計科目のみ
					If aglngCnt = ubound(agstrTblData,2) and cfSetSpace(agstrTblData(2,aglngCnt)) = "　" then
						aglngCnt = aglngCnt + 1
					end if
				End If
			%>
			</td>
		</tr>
		<% else %>	
		<TR bgcolor=<% = MASTER_TABLE_FIELD %>>
			
			<%if Session("Wk_BrcCd")<>"0" and clng(agstrTblData(0,aglngCnt)) = 9999 then '***** 営業所で入ってきた場合、全営業所は参照のみ%>
				<TD width=50px align=right><% = agstrTblData(1,aglngCnt) %></TD>
				<TD width=190px><% = agstrTblData(2,aglngCnt) %></TD>

			<%else%>
				<!--科目CD-->
				<TD width=50px align=right><a href="javascript:afDataSend(<% = agstrTblData(1,aglngCnt) %>,<% = agstrTblData(0,aglngCnt) %>,'<% = agstrTblData(3,aglngCnt) %>');frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
				<!--科目名称-->
				<TD width=190px><a href="javascript:afDataSend(<% = agstrTblData(1,aglngCnt) %>,<% = agstrTblData(0,aglngCnt) %>,'<% = agstrTblData(3,aglngCnt) %>');frmMeisai.submit();"><% = agstrTblData(2,aglngCnt) %></a></TD>

			<%end if%>
				
		</TR>
			<!--科目CD-->
<!--			<TD width=50px align=right><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt) %>,<% = agstrTblData(0,aglngCnt) %>,'<% = agstrTblData(3,aglngCnt) %>');frmMeisai.submit();"><% = agstrTblData(0,aglngCnt) %></a></TD>-->
			<!--科目名称-->
<!--			<TD width=190px><a href="javascript:afDataSend(<% = agstrTblData(0,aglngCnt) %>,<% = agstrTblData(0,aglngCnt) %>,'<% = agstrTblData(3,aglngCnt) %>');frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></TD></TR>-->
		<%
		aglngCnt = aglngCnt + 1
		end if
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidKamokuCd">
			<input type="hidden" name="hidEigyoukuNo">
			<input type="hidden" name="hidEigyoukuName">
			
			</form>
	</TABLE>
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
'*  更新履歴　: 2009/02/04 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
		<%if Session("Wk_BrcCd")="0" then '***** 営業所で入ってきた場合は参照のみ%>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		</FORM>
		<%end if%>
		</CENTER>
	</BODY>
	</HTML>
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
'*  更新履歴　: 2009/02/04 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	'HTML作成
	%>
	<BODY>
		<CENTER>
		<STRONG><FONT color=red>ユーザによりデータが削除されています。<BR>
		検索をやり直してください。</FONT></STRONG>
		<P>
		<FORM action="list.asp" method="post" name="frmMeisai" target="fraList">
			<INPUT type="submit" value="検索画面に戻る" id=button1 name=button1>
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</BODY>
	</HTML>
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
'*  更新履歴　: 2009/02/04 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">処理がタイムアウトになりました<BR>時間をおいて再度実行してください</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></CENTER>
	</body>
	</html>
	<%
end sub
%>