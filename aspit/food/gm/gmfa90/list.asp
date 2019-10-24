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
'*  更新履歴　　　: 2001/09/13 Ver 001 版数を001とする  by 山村
'*          　　　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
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

	//txtFromチェック
	if (document.frmChgPage.txtFrom.value != ""){
		<% csChkMenuCd "document.frmChgPage.txtFrom","コード検索(From)" %>
	}
	//txtToチェック
	if (document.frmChgPage.txtTo.value != ""){
		<% csChkMenuCd "document.frmChgPage.txtTo","コード検索(To)" %>
	}
		
	//大小比較チェック
	<% csStrcompare "document.frmChgPage.txtFrom","document.frmChgPage.txtTo" %>
	
	if ((document.frmChgPage.hidYear.value==''&&document.frmChgPage.hidMonth.value==99&&document.frmChgPage.hidDay.value==99)==false){
		//現開始年を全角から半角へ変換
		<% csToHankaku "document.frmChgPage.hidYear" %>
		//現開始年数値チェック
		<% csIsCode "document.frmChgPage.hidYear" %>
		//現開始日チェック
		<%csChkDate "document.frmChgPage.hidYear","document.frmChgPage.hidMonth","document.frmChgPage.hidDay"%>
	}
	return true;
}

function asDataSend(jKigyoCd,jTenpoCd,jBumonCd)
{
	//明細表示用
	frmMeisai.selKigyoCd.value = jKigyoCd;
	frmMeisai.selTenpoCd.value = jTenpoCd;
	frmMeisai.txtMenuCd.value = jBumonCd;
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

'変数宣言	
Dim apFcOwnerKigyoCd		'企業CD(FCジー)
Dim aplngKigyoCd			'企業CD
Dim apintTenpoCd			'店舗CD
Dim apstrKigyoData()		'企業(FCザー)
Dim aplngKigyoCnt			'企業(FCザー)検索件数
Dim apstrKigyoResult		'企業(FCザー)検索結果
Dim apstrTenpoData()		'店舗
Dim aplngTenpoCnt			'店舗検索件数
Dim apstrTenpoResult		'店舗検索結果
Dim aplngFrom				'検索範囲From
Dim aplngTo					'検索範囲To
Dim apstrKensakuNm			'検索条件名称
Dim apstrNewName
Dim apstrTblData()			'検索結果データ
Dim apstrResultFlg			'検索結果フラグ
Dim aplngRcdNum				'レコードナンバー
Dim apintHyoujiKensu		'表示件数

Dim apYear
Dim apMonth
Dim apDay
Dim apYoyaku
	
	'メイン
	call asMain

	call csSetCookie
	
Sub asMain()
Dim xSql   'SQL
Dim xIdx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apFcOwnerKigyoCd = Session("wk_ComCD")		'企業CD(FCジー)
	
	'表示件数
	apintHyoujiKensu = cint(Request("selHyoujiKensuList"))
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then			
		
		'SQL文作成(FCザー取得)
		xSql = "SELECT 0,'選択なし' FROM M_企業 WHERE 企業CD=" & apFcOwnerKigyoCd
		xSql = xSql & " UNION SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
		xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分 = 0) FC_店舗"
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
			call asDisplayMsg(99)
			exit sub
		case SQL_SUCCESS
			if aplngKigyoCnt<2 then
				call asDisplayMsg(1)
				exit sub
			end if	
		end select

		'SQL文
		xStr = " SELECT 0,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
		xStr = xStr & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
		xStr = xStr & " UNION SELECT 企業CD,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)+RIGHT('000' + CONVERT(VARCHAR,店舗CD),4)"
		xStr = xStr & ",店舗名称 FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & " AND 店舗区分=0"
		xStr = xStr & " ORDER BY 1,2"
		
		'検索データの取得
		apstrTenpoResult = cfMkArraySearchData(xStr,aplngTenpoCnt,apstrTenpoData,True)
		select case apstrTenpoResult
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
		<tr height="25px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">日付</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="hidYear" style="WIDTH: 35px" maxlength="4" value>年
				<select size="1" name="hidMonth" style="WIDTH: 40px">
					<option value="99">&nbsp;</option>
                   <%for xIdx = 1 to 12%>
						 <%if cint(xIdx) = cint(MONTH(NOW)) then%>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx %></option>
						<%else%>
						 <option value="<%=right("00" & xIdx,2)%>"><%=xIdx %></option>
						<%end if%>
				   <%next %>
                   </select>月
                <select size="1" name="hidDay" style="WIDTH: 40px">
                     <option value="99">&nbsp;</option>
                   <%for xIdx = 1 to 31%>
                     <%if cint(xIdx) = cint(DAY(NOW)) then%>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx %></option>
						<%else%>
						 <option value="<%=right("00" & xIdx,2)%>"><%=xIdx %></option>
						<%end if%>
                   <%next %>
                </select>日</td>	</tr>
		<tr height="25px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14" style="text-align:right">
				～<br>
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14" style="text-align:right"></td></tr>
		<tr height="25px">
			<td NOWRAP  bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">名称</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 140px">＊</td></tr>
		<tr height="25px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">新名称</font></td>
			<td NOWRAP  bgcolor="<% = MASTER_TABLE_FIELD %>">
				＊<input type="text" name="txtKanaNew" style="HEIGHT: 22px; WIDTH: 140px">＊</td></tr>
	</table>
	<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (ChkFromTo()){asSetCookie(frmChgPage.selHyoujiKensuList.value);frmChgPage.submit();}" id="button1" name="btnSerch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear"></form>
	</center>		
		
</body>
</html>

<%
		exit sub
	end if
		
	'ﾒﾆｭｰCD
	aplngFrom = Request("txtFrom")
	aplngTo = Request("txtTo")
	
	apYear = Request("hidYear")
	apMonth = Request("hidMonth")
	apDay = Request("hidDay")
	
	apYoyaku = Request("hidYear") & "/" & Request("hidMonth") & "/" & Request("hidDay")
	if apYoyaku = "//" then apYoyaku = "9999/99/99"
	if apYoyaku = "/99/99"  then apYoyaku = "9999/99/99"
		
	apstrNewName = Request("txtKanaNew")
	
	'店舗CD
	if Request("selTenpoList")="NOSELECT" then
		apintTenpoCd = ""
	else
		apintTenpoCd = Request("selTenpoList")
	end if	
	apstrKensakuNm = Request("txtKana")
	
	'Where条件分作成
	xWhere = " 1=1 "
	if apintTenpoCd <> "" then
		xWhere = xWhere & " AND M_店舗ﾒﾆｭｰ.企業CD = " & left(apintTenpoCd,8)
		xWhere = xWhere & " AND M_店舗ﾒﾆｭｰ.店舗CD = " & right(apintTenpoCd,4)
	end if

	if aplngFrom <> "" then
		xWhere = xWhere & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & aplngFrom & "'"
	end if
	if aplngTo <> "" then
		xWhere = xWhere & " and M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & aplngTo & "'"
	end if
	if apstrKensakuNm <> "" then
		xWhere = xWhere & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE '%" & apstrKensakuNm & "%'" 
	end if
	if apstrNewName <> "" then
		xWhere = xWhere & " AND M_店舗ﾒﾆｭｰ.新ﾒﾆｭｰ名称 LIKE '%" & apstrNewName & "%'" 
	end if
	if apYoyaku <> "9999/99/99" then
		xWhere = xWhere & " AND 終了日 > '" & apYoyaku & "' AND 予約日 <= '" & apYoyaku & "'"
	else
		apYoyaku = "0000/00/00"
	end if
	if Request("selKigyoList")<>"" and Request("selKigyoList")<>"0" then
		xWhere = xWhere & " AND M_店舗ﾒﾆｭｰ.企業CD=" & Request("selKigyoList")
	end if
	
	'SQL文
	xSql = "SELECT M_店舗ﾒﾆｭｰ.店舗CD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD" 
	xSql = xSql & ",CASE WHEN 新予約日 <= '" & apYoyaku & "' THEN M_店舗ﾒﾆｭｰ.新ﾒﾆｭｰ名称 ELSE M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 END"
	xSql = xSql & ",M_店舗.店舗名称,M_店舗.企業CD,M_企業.企業略称 " 
	xSql = xSql & " FROM M_店舗ﾒﾆｭｰ,(SELECT * FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & apFcOwnerKigyoCd & ") M_店舗,M_企業 " 
	xSql = xSql & " WHERE M_店舗.店舗CD=M_店舗ﾒﾆｭｰ.店舗CD AND M_店舗.企業CD=M_店舗ﾒﾆｭｰ.企業CD" 
	xSql = xSql & " AND M_店舗ﾒﾆｭｰ.企業CD=M_企業.企業CD AND " & xWhere 
	xSql = xSql & " ORDER BY M_店舗ﾒﾆｭｰ.店舗CD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
	
	'検索開始レコード位置設定
	aplngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	apstrResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(apintHyoujiKensu),aplngRcdNum,aplngTenpoCnt,apstrTblData,True)
	
	select case apstrResultFlg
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
'*  更新履歴　: 2004/07/30 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim xNextBtn	'ﾎﾞﾀﾝ制御用
Dim xBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
	<% 
	'ページ判定処理
	select case apstrResultFlg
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
	
	if apstrResultFlg <> BUTTON_NONE then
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
		<input type="hidden" name="txtKana" value="<% = apstrKensakuNm %>">
		<input type="hidden" name="hidYear" value="<% = apYear %>">
		<input type="hidden" name="hidMonth" value="<% = apMonth %>">
		<input type="hidden" name="hidDay" value="<% = apDay %>">
		<input type="hidden" name="txtKanaNew" value="<% = apstrNewName %>"></form>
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
'*  更新履歴　: 2004/07/30 Ver 001 版数を001とする  by 山村
'*          　: 2012/05/29 Rev 12.5.29 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xIndx 
Dim wkTenpoCd
Dim wkKigyoCd
	%>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aplngTenpoCnt %></strong></font>
		<font color="white">
		件（<% = aplngRcdNum/CInt(apintHyoujiKensu)+1%> / <% = (aplngTenpoCnt+CInt(apintHyoujiKensu)-1)\CInt(apintHyoujiKensu) %>ページ）
		</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="27%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="73%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メニュー名称</font></td></tr>
			<form action method="post" name="frmList">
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
			<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
				<td colspan="2"><%=apstrTblData(3,xIndx)%></td></tr>
			<% else %>	
			<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
				<!--メニューCD-->
				<td align="right">
					<a href="javascript:asDataSend(<% = apstrTblData(4,xIndx)%>,<% = apstrTblData(0,xIndx)%>,'<% = apstrTblData(1,xIndx)%>');frmMeisai.submit();"><% = apstrTblData(1,xIndx) %></a></td>
				<!--メニュー名称-->
				<td>
					<a href="javascript:asDataSend(<% = apstrTblData(4,xIndx)%>,<% = apstrTblData(0,xIndx)%>,'<% = apstrTblData(1,xIndx)%>');frmMeisai.submit();"><% = apstrTblData(2,xIndx) %></a></td></tr>
			</tr>
			<%
			 xIndx = xIndx + 1
			end if
		end if
	Loop
	%>
	</table>
	</form>
<!--明細表示-->
<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="selKigyoCd"> 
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
'*  更新履歴　: 2004/07/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIndx	'ｲﾝﾃﾞｯｸｽ

	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,aplngKigyoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue

'検索結果データ表示
%>

<body onload="document.frmChgPage.selHyoujiKensuList.focus();
              csChgSecondListValue(frmChgPage.selTenpoList,frmChgPage.selKigyoList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);">
<center>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">メニュー検索</font></td></tr>
	</table>

	<table WIDTH="240px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">表示件数</font></td>
		<td NOWRAP WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
<%	
		for xIndx=5 to 25 step 5
			if xIndx=cint(apintHyoujiKensu) then
%>				<option value="<%=xIndx%>" selected><%=xIndx%></option>	<%
			else
%>				<option value="<%=xIndx%>"><%=xIndx%></option>	<%
			end if
		next
%>
			</select><font color="black">件</font></td></tr>
		<!--企業名-->
	<tr height="25px">
		<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">企業名(R)</font></td>
		<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
			 onchange="csChgSecondListValue(frmChgPage.selTenpoList,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo)">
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
'*  更新履歴　: 2004/07/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pMsgCd
	case 1
		xMsg = "店舗マスタに該当データがありません"
	case 10
		xMsg = "検索データはありませんでした"
	case 20
		xMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		xMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	end select
	
%>
<body>
	<center>
	<strong><font color="red"><%=xMsg%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
		<input type="hidden" name="selHyoujiKensuList" value="<% = apintHyoujiKensu %>"></form></center>
</body>
</html>
<%
	
end sub
%>

