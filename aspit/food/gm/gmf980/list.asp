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
'*  機能概要　　　: 店舗メニューマスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/08/07 Ver 001 版数を001とする  by 中本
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
	return true;
}

//メニュー部門データ選択時に店舗CDをコマンド画面のフォーム(hidTenpoCd,hidMenuCd)に送る
function asDataSend(apintTenpoCd,apintMenuCd)
{
	//明細表示用
	frmMeisai.selTenpoCd.value = apintTenpoCd;
	frmMeisai.txtMenuCd.value = apintMenuCd;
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
	Dim agstrKensakuNm			'検索条件名称
	Dim agstrTenpoData()		'検索結果データ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintHyoujiKensu		'表示件数
	Dim agintTenpoCd			'店舗CD

	Dim aglngKigyoCd			'企業CD
    Dim aglngKidoTenpoCd			'所属店舗コード
    Dim agintTenpoKbn			'店舗区分【0：店舗 1：本部】
	
	'メイン
	call asMain

	call csSetCookie
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")			'企業CD
	aglngKidoTenpoCd = Session("wk_BrcCD")		'店舗CD
	
	if afGetTenpoKbn() = false then exit sub	'店舗区分を取得
	
	'表示件数
	agintHyoujiKensu = cint(Request("selHyoujiKensuList"))
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then			
		
		'SQL文
		xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗区分 = 0 " 
		if agintTenpoKbn <> "1" then
			xStr = xStr & " AND 店舗CD=" & aglngKidoTenpoCd
		end if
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
				<font color="white">コード</font></td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right"></td></tr>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">名称</font></td>
				<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊</td></tr>
		</table>
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
		 onclick=" if (ChkFromTo()){asSetCookie(frmChgPage.selHyoujiKensuList.value);frmChgPage.submit();}" id="button1" name="btnSerch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear"></form>
		</center>		
		
		</body>
		</html>

		<%
		exit sub
	end if
		
	'ﾒﾆｭｰCD
	aglngFrom = Request("txtFrom")
	if aglngFrom="" then
		aglngFrom = 0
	end if
	aglngTo = Request("txtTo")
	if aglngTo="" then
		aglngTo = 99999999
	end if
	
	if agintTenpoKbn="1" then	'本部起動の場合
		if Request("selTenpoList")="NOSELECT" then
			agintTenpoCd = ""
		else
			agintTenpoCd = Request("selTenpoList")
		end if	
	else
		agintTenpoCd = aglngKidoTenpoCd
	end if
	
	agstrKensakuNm = Request("txtKana")
	
	'Where条件分作成
	xWhere = ""
	if agintTenpoCd <> "" then
		xWhere = " M_ｻﾝ店舗ﾒﾆｭｰ予約.店舗CD = " & agintTenpoCd
	end if
	if xWhere <> "" then
		xWhere = xWhere & " AND M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰCD >= " & aglngFrom & " and M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰCD <= " & aglngTo
	else
		xWhere = " M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰCD >= " & aglngFrom & " and M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰCD <= " & aglngTo
	end if  
	if agstrKensakuNm <> "" then
		xWhere = xWhere & " AND M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰ名称 LIKE '%" & agstrKensakuNm & "%'" 
	end if
	
	'SQL文
	xStr = "SELECT M_ｻﾝ店舗ﾒﾆｭｰ予約.店舗CD,M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰCD,M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰ名称,M_店舗.店舗名称,M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰ部門CD,M_ｻﾝ店舗ﾒﾆｭｰ部門予約.ﾒﾆｭｰ部門名称,case when M_ｻﾝﾒﾆｭｰ管理.予約日 = '' or M_ｻﾝﾒﾆｭｰ管理.予約日 is null then '予約日なし' else M_ｻﾝﾒﾆｭｰ管理.予約日 end " & _
		   "FROM M_ｻﾝ店舗ﾒﾆｭｰ予約 " & _
		   "LEFT JOIN M_ｻﾝﾒﾆｭｰ管理 ON M_ｻﾝ店舗ﾒﾆｭｰ予約.企業CD = M_ｻﾝﾒﾆｭｰ管理.企業CD and M_ｻﾝ店舗ﾒﾆｭｰ予約.店舗CD = M_ｻﾝﾒﾆｭｰ管理.店舗CD " & _
		   "INNER JOIN M_ｻﾝ店舗ﾒﾆｭｰ部門予約 on " & _
		   "M_ｻﾝ店舗ﾒﾆｭｰ予約.企業CD = M_ｻﾝ店舗ﾒﾆｭｰ部門予約.企業CD " & _
		   "and M_ｻﾝ店舗ﾒﾆｭｰ予約.店舗CD = M_ｻﾝ店舗ﾒﾆｭｰ部門予約.店舗CD " & _
		   "and M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰ部門CD = M_ｻﾝ店舗ﾒﾆｭｰ部門予約.ﾒﾆｭｰ部門CD,M_店舗 " & _
		   "WHERE M_ｻﾝ店舗ﾒﾆｭｰ予約.企業CD = " & aglngKigyoCd & " AND " & xWhere & " " & _
		   "AND M_店舗.店舗CD=M_ｻﾝ店舗ﾒﾆｭｰ予約.店舗CD AND M_店舗.企業CD=M_ｻﾝ店舗ﾒﾆｭｰ予約.企業CD " & _
	       "ORDER BY M_ｻﾝ店舗ﾒﾆｭｰ予約.店舗CD,M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰ部門CD,M_ｻﾝ店舗ﾒﾆｭｰ予約.ﾒﾆｭｰCD"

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
'*  更新履歴　: 2002/08/08 Ver 001 版数を001とする  by 中本
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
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
		<input type="hidden" name="selTenpoList" value="<% = agintTenpoCd %>">
		<input type="hidden" name="txtKana" value=<% = agstrKensakuNm %>></FORM>
</BODY>
</HTML>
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
'*  更新履歴　: 2002/08/08 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apintIndx 
Dim apintTenpoCd
Dim apintBumonCd
	%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
		</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="27%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="73%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メニュー名称</font></td></tr>
			<form action method="post" name="frmList">
	<%
	apintIndx = 0
	if agintTenpoKbn="1" then	'本部起動の場合
		apintTenpoCd=99999
		apintBumonCd =99999999
	else
		apintTenpoCd=aglngKidoTenpoCd
	end if
	Do until apintIndx > ubound(agstrTblData,2) 
		if clng(apintTenpoCd)<>clng(agstrTblData(0,apintIndx)) then
			apintTenpoCd=clng(agstrTblData(0,apintIndx))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2><%=agstrTblData(3,apintIndx)%>(<%=agstrTblData(6,apintIndx)%>)</td></tr>
		<% else %>	
			<%if apintBumonCd<>clng(agstrTblData(4,apintIndx)) then
				apintBumonCd=clng(agstrTblData(4,apintIndx))%>
				<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
					<td  colspan=2>　<%=agstrTblData(5,apintIndx)%></td>
				</tr>
			<%else%>
				<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
					<!--メニューCD-->
					<td align="right">
					<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(1,apintIndx)%>);frmMeisai.submit();"><% = agstrTblData(1,apintIndx) %></a></td>
					<!--メニュー名称-->
					<td>
					<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,<% = agstrTblData(1,apintIndx)%>);frmMeisai.submit();"><% = agstrTblData(2,apintIndx) %></a></td>
				</tr>
				<%
				 apintIndx = apintIndx + 1
			end if
		end if
	Loop
	%>
	</table>
	</form>
<!--明細表示-->
<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="selTenpoCd"> 
	<input type="hidden" name="txtMenuCd"></form>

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
'*  更新履歴　: 2002/08/08 Ver 001 版数を001とする  by 中本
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
		<td ALIGN="center"><font color="white">メニュー検索</font></td></tr>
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
<% if agintTenpoKbn="1" then	'本部起動の場合%>
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗名称</font></td>
		<td NOWRAP align="center" WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="10" id="TenpoList" name="selTenpoList" style="WIDTH:160px" ALIGN="center">
			<option value="NOSELECT" selected >選択なし </option>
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
<% else	'店舗起動の場合%>
	<input type="hidden" name="selTenpoList" value="<%=aglngKidoTenpoCd%>">
<% end if	%>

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
'*  更新履歴　: 2002/08/08 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim apstrMsg
Dim apstrMsg2

	apstrMsg2 = ""
	select case apintMsgCd
	case 1
		apstrMsg = "店舗マスタに該当データがありません"
	case 10
		apstrMsg = "検索データはありませんでした"
	case 20
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "処理がタイムアウトになりました"
		apstrMsg2 = "時間をおいて再度実行してください"
	end select
	
%>
<body>
	<center>
	<strong><font color="red"><%=apstrMsg%><br><%=apstrMsg2%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></center>
</body>
</html>
<%
	
end sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/08/08 Ver 001 版数を001とする  by 中本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分" _
			 & " FROM M_店舗" _
			 & " WHERE M_店舗.企業CD = " & aglngKigyoCd _
			 & " AND M_店舗.店舗CD = " & aglngKidoTenpoCd 
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>