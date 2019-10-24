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
'*  更新履歴　　　: 2004/10/14 Ver 001 版数を001とする  by 山村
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

//デフォルト表示件数の取得
function ajSetKensu()
{
	var jKensu = csGetCookie("DefaultKensu");
	if (jKensu==""){
		jKensu=10;
		}		
	frmChgPage.selHyoujiKensuList.value=jKensu;
}

function ajSearch()
{
	if (ChkFromTo()){
		asSetCookie(frmChgPage.selHyoujiKensuList.value);
		frmSearch.submit();
		frmChgPage.submit();}
}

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
function asDataSend(jTenpoCd,jMenuCd)
{
	//明細表示用
	parent.fraSearch.frmSearch.selTenpoCd.value = jTenpoCd;
	parent.fraSearch.frmSearch.selMenuCd.value = jMenuCd;
	parent.fraSearch.frmSearch.submit();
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
	call csGetCookie
	call csSetCookie
	
	Dim aplngKigyoCd			'ﾛｸﾞｲﾝ企業CD
    Dim aplngTenpoCd			'ﾛｸﾞｲﾝ店舗CD
    Dim apintComType			'利用者区分【4：店舗 3：本部】
	Dim apstrTenpoData()		'検索結果データ(店舗)
	Dim apintTenpoCnt			'検索データ総数(店舗)
	Dim apstrMenuBumonData()	'検索結果データ(店舗ﾒﾆｭｰ部門)
	Dim apintMenuBumonCnt		'検索データ総数(店舗ﾒﾆｭｰ部門)
	Dim apstrMenuData()			'検索結果データ
	Dim apintResult				'検索結果フラグ
	
	Dim apselTenpoCd			'選択店舗CD
	Dim apselMenuBumonCd		'選択店舗ﾒﾆｭｰ部門CD
	Dim apintHyoujiKensu		'表示件数
	Dim aplngRcdNum				'レコードナンバー
	Dim aplngFrom				'検索範囲From
	Dim aplngTo					'検索範囲To
	Dim apstrNm					'検索条件名称
		
	'メイン
	call asMain
	call cfCloseDataBase
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	aplngKigyoCd = Session("wk_ComCD")		'企業CD
	aplngTenpoCd = Session("wk_BrcCD")		'店舗CD
	apintComType = Session("Wk_ComType")	'利用者区分
		
	'表示件数
	apintHyoujiKensu = cint(Request("selHyoujiKensuList"))
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then			
		if Not(cfGetMst()) then exit sub	
		'HTML文作成
		call asEditSearch
		exit sub
	end if
		
	apselTenpoCd = Request("selTenpoList")
	apselMenuBumonCd = Request("selMenuBumon")
	'ﾒﾆｭｰCD
	aplngFrom = Request("txtFrom")
	aplngTo = Request("txtTo")
	apstrNm = Request("txtKana")
	
	'Where条件分作成
	xWhere = " WHERE M_ｻﾝ店舗ﾒﾆｭｰ.企業CD = " & aplngKigyoCd & " AND M_ｻﾝ店舗ﾒﾆｭｰ.店舗CD = " & apselTenpoCd
	if apselMenuBumonCd<>"NOSELECT" then
		xWhere = xWhere & " AND M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = " & apselMenuBumonCd 
	end if
	if aplngFrom <> "" then
		xWhere = xWhere & " AND M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰCD >= " & aplngFrom 
	end if
	if aplngTo <> "" then
		xWhere = xWhere & " AND M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰCD <= " & aplngTo 
	end if
	if apstrNm <> "" then
		xWhere = xWhere & " AND M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE '%" & apstrNm & "%'" 
	end if
	
	'SQL文
	xStr = "SELECT M_ｻﾝ店舗ﾒﾆｭｰ.店舗CD,M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰCD,M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称"
	xStr = xStr & ",M_店舗.店舗名称,M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,M_ｻﾝ店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,CNT" 
	xStr = xStr & " FROM M_ｻﾝ店舗ﾒﾆｭｰ"
	xStr = xStr & " INNER JOIN M_ｻﾝ店舗ﾒﾆｭｰ部門" 
	xStr = xStr & " ON M_ｻﾝ店舗ﾒﾆｭｰ.企業CD = M_ｻﾝ店舗ﾒﾆｭｰ部門.企業CD"
	xStr = xStr & " AND M_ｻﾝ店舗ﾒﾆｭｰ.店舗CD = M_ｻﾝ店舗ﾒﾆｭｰ部門.店舗CD" 
	xStr = xStr & " AND M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD = M_ｻﾝ店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD"
	xStr = xStr & " INNER JOIN M_店舗" 
	xStr = xStr & " ON M_ｻﾝ店舗ﾒﾆｭｰ.企業CD=M_店舗.企業CD" 
	xStr = xStr & " AND M_ｻﾝ店舗ﾒﾆｭｰ.店舗CD=M_店舗.店舗CD"
	xStr = xStr & " LEFT JOIN (SELECT 企業CD,店舗CD,ﾒﾆｭｰCD,COUNT(POSﾒﾆｭｰCD) CNT FROM M_POSﾒﾆｭｰﾘﾝｸ GROUP BY 企業CD,店舗CD,ﾒﾆｭｰCD) TBL_ﾘﾝｸ" 
	xStr = xStr & " ON M_ｻﾝ店舗ﾒﾆｭｰ.企業CD=TBL_ﾘﾝｸ.企業CD"
	xStr = xStr & " AND M_ｻﾝ店舗ﾒﾆｭｰ.店舗CD=TBL_ﾘﾝｸ.店舗CD" 
	xStr = xStr & " AND M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰCD=TBL_ﾘﾝｸ.ﾒﾆｭｰCD" 
	xStr = xStr & xWhere
	xStr = xStr & " ORDER BY M_ｻﾝ店舗ﾒﾆｭｰ.店舗CD,M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰ部門CD,M_ｻﾝ店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
	'検索開始レコード位置設定
	aplngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	apintResult = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(apintHyoujiKensu),aplngRcdNum,apintTenpoCnt,apstrMenuData,false)
	
	select case apintResult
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
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim xNextBtn	'ﾎﾞﾀﾝ制御用
Dim xBackBtn	'ﾎﾞﾀﾝ制御用
Dim xIdx 
Dim xTenpoCd
Dim xBumonCd

	'ページ判定処理
	select case apintResult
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
%>
<body>
<% 
	
	if apintResult <> BUTTON_NONE then
%>
	<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="30px">
		<td NOWRAP align="center" height="27px" valign="top">
			<input type="button" value="前のデータ" id="button1" name="button1" <%=xBackBtn%> onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></td>
		<td NOWRAP align="center" height="27px" valign="top">
			<input type="button" value="次のデータ" id="button1" name="button1" <%=xNextBtn%> onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></td></tr>
	</table>
<%
	end if
%>
	<table WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center" height="20px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">件数：</font>
			<font color="white"><strong><% = apintTenpoCnt %></strong></font>
			<font color="white">
			件（<% = aplngRcdNum/CInt(apintHyoujiKensu)+1%> / <% = (apintTenpoCnt+CInt(apintHyoujiKensu)-1)\CInt(apintHyoujiKensu) %>ページ）
			</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td width="23%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="60%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メニュー名称</font></td>
		<td width="17%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">設定数</font></td></tr>
			<form action method="post" name="frmList">
<%
	if apintComType="1" then	'本部起動の場合
		xTenpoCd=99999
		xBumonCd =99999999
	else
		xTenpoCd=aplngTenpoCd
	end if
	for xIdx=0 to ubound(apstrMenuData,2) 
		if apstrMenuData(6,xIdx)="0" then apstrMenuData(6,xIdx)=""
		if clng(xTenpoCd)<>clng(apstrMenuData(0,xIdx)) then
			xTenpoCd=clng(apstrMenuData(0,xIdx))
%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td colspan="3"><%=apstrMenuData(3,xIdx)%></td></tr>
<%		else %>
<%			if xBumonCd<>clng(apstrMenuData(4,xIdx)) then
				xBumonCd=clng(apstrMenuData(4,xIdx))%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td colspan="3">&nbsp;&nbsp;<%=apstrMenuData(5,xIdx)%></td></tr>
<%
			end if
		end if
%>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px">
			<!--メニューCD-->
			<td align="right">
				<a href="javascript:asDataSend(<% = apstrMenuData(0,xIdx)%>,<% = apstrMenuData(1,xIdx)%>);"><% = apstrMenuData(1,xIdx) %></a></td>
			<!--メニュー名称-->
			<td align="left">
				<a href="javascript:asDataSend(<% = apstrMenuData(0,xIdx)%>,<% = apstrMenuData(1,xIdx)%>);"><% = apstrMenuData(2,xIdx) %></a></td>
			<td align="right">&nbsp;<% = apstrMenuData(6,xIdx)%></td></tr>
<%
	next
%>
	</table>
	</form>
	
	<!--明細表示-->
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% = aplngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = apintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aplngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aplngTo %>">
		<input type="hidden" name="selTenpoList" value="<% = apselTenpoCd %>">
		<input type="hidden" name="selMenuBumon" value="<% = apselMenuBumonCd %>">
		<input type="hidden" name="txtKana" value="<% = apstrNm %>">
	</form>
	
</body>
</html>
<%
end sub
%>

<%
Sub asEditSearch()
'************************************************************************
'*  関数名　　: asEditSearch
'*  版数　　　: 001
'*  機能概要　: 店舗CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx 

%>
<body onload="ajSetKensu();frmChgPage.selHyoujiKensuList.focus();
      csChgSecondListValue(frmChgPage.selMenuBumon,0,null,false,true,valMenuBumon,txtMenuBumon,cntMenuBumon)">
	<center>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>" HEIGHT="20px">
		<td ALIGN="center"><font color="white">メニュー検索</font></td></tr>
	</table>

	<table WIDTH="100%" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="20px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
		<td NOWRAP WIDTH="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
<%		for xIdx=5 to 25 step 5
			if xIdx=cint(apintHyoujiKensu) then
%>				<option value="<%=xIdx%>" selected><%=xIdx%></option>
<%			else
%>				<option value="<%=xIdx%>"><%=xIdx%></option>
<%			end if
		next
%>			</select><font color="black">件</font></td></tr>

<% if cint(apintComType)=3 then	'本部起動の場合%>
	<tr height="24px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗名称</font></td>
		<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="TenpoList" name="selTenpoList" style="WIDTH:100%" onchange="csChgSecondListValue(frmChgPage.selMenuBumon,this.selectedIndex,null,false,true,valMenuBumon,txtMenuBumon,cntMenuBumon);
						   frmSearch.hidselTenpo.value=this.value;">
<%
			call csMakeList(apstrTenpoData,0,1,null,false,apintTenpoCnt)
%>	
			</select></td></tr>
<% else	'店舗起動の場合%>
	<input type="hidden" name="selTenpoList" value="<%=aplngTenpoCd%>">
<% end if	%>
	<tr height="24px">
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">ﾒﾆｭｰ部門</font></td>
		<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="TenpoList" name="selMenuBumon" style="WIDTH:100%" ALIGN="center">
<%
	if cint(apintComType)=4 then
			call csMakeList(apstrMenuBumonData,0,1,null,false,apintMenuBumonCnt)
	end if
%>	
			</select></td></tr>
	<tr height="24px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
		<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right">
		～
		<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="8" style="text-align:right"></td></tr>
	<tr height="24px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
		<font color="white">名称</font></td>
		<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
		＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊</td></tr>
	</table>
	<p>
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick="ajSearch();" id="button1" name="btnSerch">
	<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear"></form>
	<form action="search.asp" method="post" name="frmSearch" target="fraSearch" onsubmit="return false">
		<input type="hidden" name="hidselTenpo" value="<%=apstrTenpoData(0,0)%>">
	</form>
	</center>		
		
</body>
</html>

<%
end sub
%>

<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErr
	case 1
		xMsg = "店舗マスタに該当データがありません"
	case 10
		xMsg = "検索データはありませんでした"
	case 20
		xMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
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

<%
function cfGetMst()
'************************************************************************
'*  関数名　　: cfGetMst() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2004/10/14 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL文
Dim xResult

	cfGetMst = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT 店舗CD,店舗名称" 
	xSql = xSql & " FROM M_店舗" 
	xSql = xSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd & " AND 店舗区分=0"
	if cint(apintComtype)=4 then
		xSql = xSql & " AND 店舗CD=" & aplngTenpoCd
	end if
	xSql = xSql & " ORDER BY 店舗CD"
			 
	select case cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoData,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select

	'店舗マスタからデータ取得
	xSql = "SELECT 店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称" 
	xSql = xSql & " FROM M_ｻﾝ店舗ﾒﾆｭｰ部門" 
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd 
	if cint(apintComtype)=4 then
		xSql = xSql & " AND 店舗CD=" & aplngTenpoCd
	end if
	xSql = xSql & " ORDER BY 店舗CD,ﾒﾆｭｰ部門CD"
	
	xResult=cfMkArraySearchData(xSql,apintMenuBumonCnt,apstrMenuBumonData,false)		 
	select case xResult
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	end select

	cgstrSecondValueNm	= "valMenuBumon"					'ﾒﾆｭｰ部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtMenuBumon"						'ﾒﾆｭｰ部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuBumon"					'ﾒﾆｭｰ部門リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrTenpoData,cgintFirst)				'配列セット(店舗)
	call csMoveArray(apstrMenuBumonData,cgintSecond)		'配列セット(ﾒﾆｭｰ部門)
	call csMakeSecondArray(xResult,apintTenpoCnt,0,0,1,2)	'Java配列セット

	call csChgSecondListValue
	
	cfGetMst = true
	
End function
%>