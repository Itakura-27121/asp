<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 請求情報マスタメンテの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2004/12/16 Ver 001 版数を001とする  by 元野
'*  更新履歴　　　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*　　　　　　　　: 2010/11/02 Rev 10.11.2 ユーザー項目変更申請対応　by 神田
'*　更新履歴　　　: 2011/09/13 Rev 11.9.13 企業時、営業担当者項目の追加　by 酒匂
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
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
	Dim aglngCnt		    'カウンタ
	Dim agintHyoujiKensu	'表示件数
	
	Dim aglngFrom			'企業検索範囲From
	Dim aglngTo				'企業検索範囲To
	Dim agstrKensakuNm		'検索条件名称
	
'' add-sta 2011/09/13
	Dim apstrEigyoTantoTbl()		' 営業担当者配列
	Dim aplngEigyoTantoCnt
	Dim aplngEigyoTantoResult
	Dim aglngEigyoTantoCd
'' add-end 2011/09/13
	
	'メイン
	call asMain

Sub asMain()
	Dim xTable
	Dim xJotaiKbn	
	Dim i
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agintHyoujiKensu = Request("selHyoujiKensuList")
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
	
'' add-sta 2011/09/13
		'営業担当者取得
		if afGetEigyoTanto() = false then
			call asDisplayMsg(99)
			exit sub
		end if
'' add-end 2011/09/13		
	
		'HTML文作成
		%>
	<body>
		<center>
		<form action="list.asp" method="post" name="frmSearch" target="fraList">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="hidRcdNumber" value="0">
		<table width="280px" CELLSPACING="0" CELLPADDING="0"><tr><td>
		
		<table width="100%" height="25px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
			<tr>
			<td nowrap width="30%" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">表示件数</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">

<%		for aglngCnt=5 to 25 step 5
			if aglngCnt=cint(agintHyoujiKensu) then%>
					<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
<%			else	%>
					<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
<%			end if
		next%>

				</select>件</td>
			</tr><tr>
			<td nowrap width="30%" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">表示区分</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input type="radio" name="rdoKbn" value="0" checked onclick="document.getElementById('areaEigyoTanto').style.display = 'block';">企業
				<input type="radio" name="rdoKbn" value="1" onclick="document.getElementById('areaEigyoTanto').style.display = 'none';">取引先
<%
'2009/04/21:ADD-start by katahira
'メーカー追加
%>
				<input type="radio" name="rdoKbn" value="2" onclick="document.getElementById('areaEigyoTanto').style.display = 'none';">メーカー
<%
'2009/04/21:ADD-end by katahira	
%>
				</td>
			</tr><tr>
			<td nowrap bgcolor="<%= GD_TABLE_TITLE %>" ALIGN="center" COLSPAN="2" height="20px">
				<font color="white">絞込検索</font></td>
			</tr><tr>
			<td nowrap width="30%" bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT:20px; WIDTH:63px" maxlength="8" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT:20px; WIDTH:63px" maxlength="8" style="text-align:right"></td>
			</tr><tr>
			<td nowrap width="30%" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">名称</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 20px; WIDTH: 140px">＊</td>
			</tr><tr>
			<td nowrap width="30%" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">設定</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input type="radio" name="rdoJtai" value="0" checked>全て
				<input type="radio" name="rdoJtai" value="1">未
				<input type="radio" name="rdoJtai" value="2">済
				<input type="radio" name="rdoJtai" value="3">停止</td>
			</tr>
<%'add sta Rev 10.11.2%>
			<tr>
			<td nowrap width="30%" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">情報変更申請</font>
			</td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">
				<input type="checkbox" name="chkShinsei" value="0">申請中のみ
			</td>
			</tr>		
<%'add end Rev 10.11.2%>
		</table>
<%'add sta Rev 11.9.13%>
		</td></tr>
		<tr><td>
		<div id="areaEigyoTanto" style="display:block;">
		<table width="100%" height="25px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>"
		style=" border-top:none;">
			<tr>
			<td nowrap width="30%" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">営業担当者</font>
			</td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>">

				<select name="selEigyoTanto" style="width:120px;">
					<option value="ALL" selected>全て</option>
					<option value="NONE" >未設定</option>
<%	For i = 0 To aplngEigyoTantoCnt-1 %>
<%		If CStr(apstrEigyoTantoTbl(0, i)) = CStr(aglngEigyoTantoCd) Then %>
					<option value="<%=apstrEigyoTantoTbl(0, i)%>" selected><%=apstrEigyoTantoTbl(1, i)%></option>
<%		Else %>
					<option value="<%=apstrEigyoTantoTbl(0, i)%>"><%=apstrEigyoTantoTbl(1, i)%></option>
<%		End If %>
<%	Next %>
				</select>	
			</td>
			</tr>
		</table>
		</div>
		</td></tr></table>
<%'add end Rev 11.9.13%>
		<p>
			<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (afChkFromTo()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="btnSearch">
			<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear" onclick="document.getElementById('areaEigyoTanto').style.display = 'block';"></form></center>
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

	if Request("rdoKbn")=0 then	'企業
		xTable="企業"
		xJotaiKbn=3

'2009/04/21:UPD-start by katahira
'	else	'仕入先	
'		xTable="仕入先"
'		xJotaiKbn=2
'メーカー追加
	else
		if 	Request("rdoKbn")=2 then 'メーカー
			xTable="メーカー"	
			xJotaiKbn=6
		else
			xTable="仕入先"
			xJotaiKbn=2
		end if

'2009/04/21:UPD-end by katahira	
	

	end if
	'SQL文
	xStr = " SELECT M_" & xTable & "." & xTable & "CD,M_" & xTable & "." & xTable & "名称,"
'chg sta Rev 10.11.2
	xStr = xStr & " Case When TBL_請求申請.反映済ﾌﾗｸﾞ = 0 Then '申請'"
	xStr = xStr & " Else (Case When (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL)"
	xStr = xStr &		" Then (Case When D_請求.停止区分=0 Then '済' Else '停止' End)"
	xStr = xStr &		" Else '　' End)"
	xStr = xStr & " End"
'	xStr = xStr & " Case When (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) "
'	xStr = xStr & " Then (Case When D_請求.停止区分=0 Then '済' Else '停止' End) "
'	xStr = xStr & " Else '　' End"
'chg end Rev 10.11.2
	xStr = xStr & "	FROM D_請求 INNER JOIN M_" & xTable & " ON D_請求.企業CD = M_" & xTable & "." & xTable & "CD"
'add sta Rev 10.11.2
	'*** 請求申請を追加 ***
	xStr = xStr & " LEFT JOIN  (SELECT 企業区分,企業CD,Min(反映済ﾌﾗｸﾞ) AS 反映済ﾌﾗｸﾞ FROM D_請求_申請"
	xStr = xStr &			  " GROUP BY 企業区分,企業CD) TBL_請求申請"
	xStr = xStr & " ON  D_請求.企業CD = TBL_請求申請.企業CD"
	xStr = xStr & " AND D_請求.企業区分 = TBL_請求申請.企業区分"
'add end Rev 10.11.2

'add sta Rev 11.9.13
		'*** 営業担当者での絞り込み***
	if xJotaiKbn=3 then '企業時
		xStr = xStr & " LEFT JOIN M_企業営業担当者"
		xStr = xStr & " ON  D_請求.企業CD = M_企業営業担当者.企業CD"
		xStr = xStr & " AND D_請求.企業区分 = 3"
	end if
'add end Rev 11.9.13
	xStr = xStr & " WHERE D_請求.企業区分="& xJotaiKbn
	xStr = xStr & "	AND M_" & xTable & " ." & xTable & "CD >= " & aglngFrom & " and M_" & xTable & "." & xTable & "CD <= " & aglngTo
	
'2009/04/21:ADD-start by katahira
	if Request("rdoKbn")=2 then 'メーカー
		'メーカーの場合
		xStr = " SELECT M_" & xTable & ".ASPITﾒｰｶｰCD,M_" & xTable & "." & xTable & "名称,"
'chg sta Rev 10.11.2
		xStr = xStr & " Case When TBL_請求申請.反映済ﾌﾗｸﾞ = 0 Then '申請'"
		xStr = xStr & " Else (Case When (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL)"
		xStr = xStr &		" Then (Case When D_請求.停止区分=0 Then '済' Else '停止' End)"
		xStr = xStr &		" Else '　' End)"
		xStr = xStr & " End"
'		xStr = xStr & " Case When (D_請求.契約開始日<>'' or D_請求.契約開始日<>NULL) "
'		xStr = xStr & " Then (Case When D_請求.停止区分=0 Then '済' Else '停止' End) "
'		xStr = xStr & " Else '　' End"
'chg end Rev 10.11.2
		xStr = xStr & "	FROM D_請求 INNER JOIN M_" & xTable & " ON D_請求.企業CD = M_" & xTable & ".ASPITﾒｰｶｰCD"
'add sta Rev 10.11.2
		'*** 請求申請を追加 ***
		xStr = xStr & " LEFT JOIN  (SELECT 企業区分,企業CD,Min(反映済ﾌﾗｸﾞ) AS 反映済ﾌﾗｸﾞ FROM D_請求_申請"
		xStr = xStr &			  " GROUP BY 企業区分,企業CD) TBL_請求申請"
		xStr = xStr & " ON  D_請求.企業CD = TBL_請求申請.企業CD"
		xStr = xStr & " AND D_請求.企業区分 = TBL_請求申請.企業区分"
'add end Rev 10.11.2
		xStr = xStr & " WHERE D_請求.企業区分="& xJotaiKbn
		xStr = xStr & "	AND M_" & xTable & " .ASPITﾒｰｶｰCD >= " & aglngFrom & " and M_" & xTable & ".ASPITﾒｰｶｰCD <= " & aglngTo
	end if
'2009/04/21:ADD-end by katahira	

	if agstrKensakuNm <> "" then
		xStr = xStr & " and " & xTable & "名称 like '%" & agstrKensakuNm & "%'"
	end if

	select case  Request("rdoJtai")
	case 1	'未
		xStr = xStr & " AND (D_請求.契約開始日)Is Null"
	case 2	'済
		xStr = xStr & " AND (D_請求.契約開始日)Is Not Null"
		xStr = xStr & " AND D_請求.停止区分=0"
	case 3	'停止
		xStr = xStr & " AND (D_請求.契約開始日)Is Not Null"
		xStr = xStr & " AND D_請求.停止区分<>0"
	end select

'add sta Rev 10.11.2
	If Request("chkShinsei") <> "" Then
		xStr = xStr & " AND TBL_請求申請.反映済ﾌﾗｸﾞ = 0"
	End If
'add end Rev 10.11.2

'add sta Rev 11.9.13
		'*** 営業担当者での絞り込み***
	if xJotaiKbn=3 then '企業時
		select case trim(Request("selEigyoTanto"))
		case "ALL"
		case "NONE"
			xStr = xStr & " AND M_企業営業担当者.担当者CD is NULL "
		case else
			xStr = xStr & " AND M_企業営業担当者.担当者CD= " & trim(Request("selEigyoTanto"))
		end select
	end if
'add end Rev 11.9.13



'2009/04/21:UPD-start by katahira
'	xStr = xStr & " order by M_" & xTable & "." & xTable & "CD"
	if Request("rdoKbn")=2 then 'メーカー
		'メーカーの場合
		xStr = xStr & " order by M_" & xTable & ".ASPITﾒｰｶｰCD"		
	else
		xStr = xStr & " order by M_" & xTable & "." & xTable & "CD"
	end if
'2009/04/21:UPD-end by katahira		
	
	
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
		Call csOutputLogtxt(aplngEigyoTantoResult, Err.Description & "：" & xSql, "Error", "gdf010")
		call asDisplayMsg(99)
	case else
	'HTML文作成
		call asEdithtml
	end select
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*            : 2011/05/20 Ver 11.5.20 申請項目バグ対応(hidden追加)  by T.Yamamura
'*　          : 2011/09/13 Rev 11.9.13 企業時、営業担当者項目の追加　by 酒匂
'************************************************************************
'HTML作成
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
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<%= aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<%= agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<%= aglngFrom %>">
		<input type="hidden" name="txtTo" value="<%= aglngTo %>">
		<input type="hidden" name="txtKana" value="<%= agstrKensakuNm %>">
		<input type="hidden" name="rdoKbn" value="<%= Request("rdoKbn") %>">
		<input type="hidden" name="rdoJtai" value="<%= Request("rdoJtai") %>">
		<input type="hidden" name="chkShinsei" value="<%= Request("chkShinsei") %>">
		<input type="hidden" name="selEigyoTanto" value="<%= Request("selEigyoTanto") %>">
    </form>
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
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'*　　　　　　: 2010/11/02 Rev 10.11.2 ユーザー項目変更申請対応　by 神田
'************************************************************************
Dim xFont
%>
	<table width="260px" height="20px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td nowrap bgcolor="<% = GD_TABLE_TITLE %>">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngTotalCnt %></strong></font>
			<font color="white">
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalCnt+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="260px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="21%" height="15px" align="center" bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="62%" height="15px" align="center" bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">企業名称</font></td>
		<td width="17%" height="15px" align="center" bgcolor="<% = GD_TABLE_TITLE %>"><font color="white">設定</font></td></tr>
	<%
	aglngCnt = 0
	Do until aglngCnt > ubound(agstrTblData,2) 
	%>
	<tr bgcolor="<% = GD_TABLE_FIELD %>">
		<!--企業CD-->
		<td align="right" width="60px"><a href="javascript:asDataSend(<%= agstrTblData(0,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(0,aglngCnt) %></a></td>
		<!--企業名称-->
		<td width="180px">&nbsp;<a href="javascript:asDataSend(<%= agstrTblData(0,aglngCnt) %>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
		<!--企業設定-->
<%'chg sta Rev 10.11.2
		if agstrTblData(2,aglngCnt)="停止" or agstrTblData(2,aglngCnt)="申請" then
			xFont="Red"
		else
			xFont="Black"
		end if
'chg end Rev 10.11.2%>
			<td width="180px" ALIGN="center"><font color='<%=xFont%>'><%= agstrTblData(2,aglngCnt) %></font></td>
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
		<input type="hidden" name="rdoKbn" value="<%= Request("rdoKbn") %>">
	</form>
	<%
end sub
%>
<%
Function afGetEigyoTanto()
'************************************************************************
'*  関数名　　: function afGetEigyoTanto() 
'*  版数　　　: 001
'*  機能概要　: 営業担当者情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2011/09/13 Rev 11.9.13 新規作成（企業時、営業担当者項目の追加）　by 酒匂
'************************************************************************
	Dim xSql
	Dim xTempCnt
	Dim xTempTbl()
	Dim xTempResult
	
	afGetEigyoTanto = False
	
on error resume next
	
	xSql = "select 担当者CD, 担当者氏名 from M_営業担当者 "
	xSql = xSql & " order by 優先順位 "
	aplngEigyoTantoResult = cfMkArraySearchData(xSql, aplngEigyoTantoCnt, apstrEigyoTantoTbl, true)
	Select Case aplngEigyoTantoResult
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			
		Case Else
			Call csOutputLogtxt(aplngEigyoTantoResult, Err.Description & "：" & xSql, "Error", "gdf010")
			Exit Function
	End Select

	afGetEigyoTanto = True
	Exit Function
End Function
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
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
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
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
</body>
</html>
<%
	
end sub
%>

