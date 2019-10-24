<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗メニュー部門マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2004/07/28 Ver 001 版数を001とする  by 山村
'*				  : 2008/04/02 Rev 8.4.2 登録データがないときにエラーとなるバグ修正 by M.Iiduka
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
	<% csToHankaku "document.frmSearch.txtFrom" %>
	//数値チェック(txtFrom)
	<% csIsNumeric "document.frmSearch.txtFrom" %>
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmSearch.txtTo" %>
	//数値チェック(txtTo)
	<% csIsNumeric "document.frmSearch.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
	return true;
}

//メニュー部門データ選択時に店舗CDをコマンド画面のフォーム(hidTenpoCd,hidBumonCd)に送る
function asDataSend(jKigyoCd,jTenpoCd,jBumonCd)
{
	//明細表示用
	frmMeisai.selKigyoCd.value = jKigyoCd;
	frmMeisai.selTenpoCd.value = jTenpoCd;
	frmMeisai.txtBumonCd.value = jBumonCd;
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
	
Dim aplngFrom				'検索範囲From
Dim aplngTo					'検索範囲To
Dim apstrKensakuNm			'検索条件名称
Dim apstrTenpoData()		'店舗検索結果データ
Dim apstrTblData()			'検索結果データ
Dim apstrKigyoData()		'企業(FCザー)
Dim aplngKigyoCnt			'企業(FCザー)検索件数
Dim apstrKigyoResult		'企業(FCザー)検索結果
Dim aplngRcdNum				'レコードナンバー
Dim aplngTotalData			'検索データ総数
Dim apintResultFlg			'検索結果フラグ
Dim apintHyoujiKensu		'表示件数
Dim apintTenpoCd			'店舗CD
Dim apFcOwnerKigyoCd		'企業(FCジー)CD
	
	call csSetCookie
	'メイン
	call asMain


Sub asMain()
'************************************************************************
'*  関数名　　: asMain
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apFcOwnerKigyoCd = Session("wk_ComCD")					'企業(FCジー)CD
	apintHyoujiKensu = cint(Request("selHyoujiKensuList"))	'表示件数
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then			
		
		'SQL文作成(FCザー取得)
		xSql = "SELECT 0,'選択なし' FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
		xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
		xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") FC_店舗"
		xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
		xSql = xSql & " ORDER BY 1" 

		'検索データの取得
		apstrKigyoResult = cfMkArraySearchData(xSql,aplngKigyoCnt,apstrKigyoData,True)		
		select case apstrKigyoResult
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asDisplayMsg(1)
			exit sub
		case SQL_NG
		'Dbエラー時処理
			call asDisplayMsg(9)
			exit sub
		case SQL_SUCCESS
			if aplngKigyoCnt<2 then
				call asDisplayMsg(1)
				exit sub
			end if	
		end select
	
		'SQL文(対象店舗取得)
		xSql = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
		xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
		xSql = xSql & " UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
		xSql = xSql & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
		xSql = xSql & " ORDER BY 1,2"

		'検索データの取得
		apintResultFlg = cfMkArraySearchData(xSql,aplngTotalData,apstrTenpoData,True)
	
		select case apintResultFlg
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
		<tr height="20px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right"></td></tr>
		<tr height="20px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">名称</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊</td></tr>
		</table>
		<p>
			<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (ChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSerch">
			<input type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear" onclick="reset();csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyoList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);">
		</form>
		</center>		
		
	</body>
	</html>

<%
		exit sub
	end if
		
	'ﾒﾆｭｰ部門CD
	aplngFrom = Request("txtFrom")
	if aplngFrom="" then
		aplngFrom = 0
	end if
	aplngTo = Request("txtTo")
	if aplngTo="" then
		aplngTo = 9999
	end if
	apstrKensakuNm = Request("txtKana")
	
	'店舗CD
	if Request("selTenpoList")="NOSELECT" then
		apintTenpoCd = ""
	else
		apintTenpoCd = Request("selTenpoList")
	end if	
	
	'Where条件分作成
	xWhere = ""
	if apintTenpoCd <> "" then
		xWhere = " M_店舗ﾒﾆｭｰ部門.企業CD = " & left(apintTenpoCd,8)
		xWhere = xWhere & " AND M_店舗ﾒﾆｭｰ部門.店舗CD = " & right(apintTenpoCd,4)
	end if
	if xWhere <> "" then
		xWhere = xWhere & " AND M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD >= " & aplngFrom & " and M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD <= " & aplngTo
	else
		xWhere = " M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD >= " & aplngFrom & " and M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD <= " & aplngTo
	end if  
	if apstrKensakuNm <> "" then
		xWhere = xWhere & " AND M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称 LIKE '%" & apstrKensakuNm & "%'" 
	end if
	if Request("selKigyoList")<>"" and Request("selKigyoList")<>"0" then
		xWhere = xWhere & " AND M_店舗ﾒﾆｭｰ部門.企業CD=" & Request("selKigyoList")
	end if
	
	'SQL文
	xStr = "SELECT M_店舗ﾒﾆｭｰ部門.店舗CD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,M_店舗.店舗名称,M_店舗.企業CD,M_企業.企業略称 " & _
		   "FROM M_店舗ﾒﾆｭｰ部門,(SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") M_店舗,M_企業 " & _
		   "WHERE M_店舗.店舗CD=M_店舗ﾒﾆｭｰ部門.店舗CD AND M_店舗.企業CD=M_店舗ﾒﾆｭｰ部門.企業CD " & _
		   "AND M_店舗.企業CD=M_企業.企業CD AND " & xWhere & " " & _
	       "ORDER BY M_店舗ﾒﾆｭｰ部門.企業CD,M_店舗ﾒﾆｭｰ部門.店舗CD,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
	
	'検索開始レコード位置設定
	aplngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	apintResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(apintHyoujiKensu),aplngRcdNum,aplngTotalData,apstrTblData,True)
	
	select case apintResultFlg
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
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim xNextBtn	'ﾎﾞﾀﾝ制御用
Dim xBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
	<% 
	'ページ判定処理
	select case apintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		xNextBtn="disabled"
		xBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		xNextBtn=""
		xBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		xNextBtn=""
		xBackBtn="disabled"
	end select
	
	if apintResultFlg <> BUTTON_NONE then
%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=xBackBtn%> onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=xNextBtn%> onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></td></tr>
		</table>
<%
	end if
	
	'結果表示	
	call asKekkaTbl
%>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% = aplngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = apintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aplngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aplngTo %>">
		<input type="hidden" name="selKigyoList" value="<% = Request("selKigyoList") %>">
		<input type="hidden" name="selTenpoList" value="<% = apintTenpoCd %>">
		<input type="hidden" name="txtKana" value="<% = apstrKensakuNm %>"></form>
		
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
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIndx 
Dim wkTenpoCd
Dim wkKigyoCd
	%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aplngTotalData %></strong></font>
		<font color="white">
		件（<% = aplngRcdNum/CInt(apintHyoujiKensu)+1%> / <% = (aplngTotalData+CInt(apintHyoujiKensu)-1)\CInt(apintHyoujiKensu) %>ページ）
		</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<form action method="post" name="frmList">
	<tr height="20px">
		<td width="50px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font></td>
		<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">メニュー部門名称</font></td></tr>
<%
	xIndx = 0
	wkTenpoCd=99999		'WKに初期値をセット
	wkKigyoCd=999999999	'WKに初期値をセット
	Do until xIndx > ubound(apstrTblData,2) 
		if ccur(wkKigyoCd)<>ccur(apstrTblData(4,xIndx)) then
			wkKigyoCd=clng(apstrTblData(4,xIndx))
%>
			<tr height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<td colspan="2"><font color="white"><%=apstrTblData(5,xIndx)%></font></td></tr>
<%		else 
			if clng(wkTenpoCd)<>clng(apstrTblData(0,xIndx)) then
				wkTenpoCd=clng(apstrTblData(0,xIndx))
%>
			<tr height="20px" bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
				<td colspan="2"><%=apstrTblData(3,xIndx)%></td></tr>
<%			else	%>	
			<tr height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<!--メニュー部門CD-->
				<td align="right">
					<a href="javascript:asDataSend(<% = apstrTblData(4,xIndx)%>,<% = apstrTblData(0,xIndx)%>,<% = apstrTblData(1,xIndx)%>);frmMeisai.submit();"><% = apstrTblData(1,xIndx) %></a></td>
				<!--メニュー部門名称-->
				<td>
					<a href="javascript:asDataSend(<% = apstrTblData(4,xIndx)%>,<% = apstrTblData(0,xIndx)%>,<% = apstrTblData(1,xIndx)%>);frmMeisai.submit();"><% = apstrTblData(2,xIndx) %></a></td></tr>
<%
				xIndx = xIndx + 1
			end if
		end if
	Loop
%>
	</form>
	</table>
	
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="selKigyoCd"> 
		<input type="hidden" name="selTenpoCd"> 
		<input type="hidden" name="txtBumonCd"></form>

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
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIndx	'ｲﾝﾃﾞｯｸｽ

	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apintResultFlg,aplngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue

	'検索結果データ表示
%>

<body onload="document.frmSearch.selHyoujiKensuList.focus();csChgSecondListValue(frmSearch.selTenpoList,frmSearch.selKigyoList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo)">
	<center>
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="240px"ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px"  bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center" width="100%"><font color="white">メニュー部門検索</font></td></tr>
	</table>

	<table WIDTH="240px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
<%	
			for xIndx=5 to 25 step 5
				if xIndx=cint(apintHyoujiKensu) then
%>					<option value="<%=xIndx%>" selected><%=xIndx%></option>	<%
				else
%>					<option value="<%=xIndx%>"><%=xIndx%></option>			<%
				end if
			next
%>
			</select><font color="black">件</font></td></tr>
		<!--企業名-->
	<tr height="20px">
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
			 onchange="csChgSecondListValue(frmSearch.selTenpoList,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo)">
<%
			call csMakeList(apstrKigyoData,0,1,null,false,aplngKigyoCnt)
%>	
			</select></td></tr>
	<tr>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗名称</font></td>
		<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="10" id="TenpoList" name="selTenpoList" style="WIDTH:100%" ALIGN="center">
			</select></td></tr>
<%
end sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/07/28 Ver 001 版数を001とする  by 山村
'*		      : 2008/04/02 Rev 8.4.2 未定義の変数を使用していたため正しい変数に修正 by M.Iiduka
'************************************************************************
Dim xMsg

	select case pMsgCd
	case 1
		xMsg = "店舗マスタに該当データがありません"
	case 9
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	case 10
		xMsg = "検索データはありませんでした"
	case 20
		xMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
	if pMsgCd < 10 or pMsgCd=99 then
%>
		<script language="JavaScript">
		<!--
		function Display_HTML()
		{
			parent.location.href="data_none.asp?xMsg=<%=xMsg%>";
		}
		//-->
		</script>
		<body onload="Display_HTML();">
		</body>
		</html>
<%	
	else
%>
		<body>
			<center>
			<strong><font color="red"><%=xMsg%></font></strong>
			<p>
			<form action="list.asp" method="post" name="frmMeisai" target="fraList">
				<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
				<input type="hidden" name="selHyoujiKensuList" value="<% = apintHyoujiKensu %>"></form></center>
		</body>
		</html>
<%
	end if
	
end sub
%>

