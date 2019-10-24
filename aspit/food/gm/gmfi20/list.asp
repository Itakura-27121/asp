<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="gmfi20common.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面、検索結果を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
%>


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
	frmMeisai.hidGroupCd.value = xCd;
	frmMeisai.hidCenterCd.value = xECd;
	frmMeisai.hidCenterName.value = xEName;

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
	
	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt				'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu		'表示件数
	Dim aplngShiiresakiCd			'企業コード
	dim apCenterCnt			'物流ｾﾝﾀｰ件数
	dim apstrCenterTbl()	'物流ｾﾝﾀｰ格納変数
	dim icount				'ループ用変数
	Dim xSearchSql
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	aplngShiiresakiCd=Session("wk_ComCD")

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	if  asGetCenterNameList(1) = false then	'リストボックス用ﾃﾞｰﾀ読み込み（物流センター）
		Call asErrorHTML()
		exit sub
	end if

	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
	if agintHyoujiKensu="" then
		agintHyoujiKensu=10
	end if
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<body onload="document.frmSearch.txtFrom.focus();">
		<center>
			<form action="list.asp" method="post" name="frmSearch" target="fraList">
				<input type="hidden" name="hidKensakuHoukou" value="0">
				<input type="hidden" name="hidRcdNumber" value="0">
				<table WIDTH="260px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
					<td ALIGN="center"><font color="white">取扱商品グループ検索</font></td></tr>
				</table>
				<table WIDTH="260px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td NOWRAP WIDTH="75px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">物流ｾﾝﾀｰ</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					
					<select size="5" id="BusyoCdList" name="selButuryuCenterList" style="WIDTH:100%" multiple>
						<option value="NOSELECT" selected>選択なし</option>
					<%
						for icount = 0 to apCenterCnt - 1
							%><option value="<% = apstrCenterTbl(0,icount) %>"><% = apstrCenterTbl(1,icount) %></option><%
						next 
					%>	
					</select></td>
				
				</tr>
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">表示件数</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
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
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">コード</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>"> 
						<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right;ime-mode: disabled;">
						～
						<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="4" style="text-align:right;ime-mode: disabled;"></td></tr>
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">名称</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px" maxlength="20">＊</td></tr>
				</table>
				<p>
					<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (afChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="button1">
					<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="reset1"></form></center>
		</body>
		</html>
		<%
		exit sub
	else		'********** 初期画面用%>
				<input type="hidden" name="hidKensakuHoukou">
				<input type="hidden" name="hidRcdNumber">
				<input type="hidden" name="selButuryuCenterList">
				<input type="hidden" name="selHyoujiKensuList">
				<input type="hidden" name="txtFrom">
				<input type="hidden" name="txtTo">
				<input type="hidden" name="txtKana">
		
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
	agstrResultFlg = cfMkSearchTbl(xSearchSql,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,false)
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'エラー時の処理
		call csOutputLogTxt(err.number, "afMain(list.asp):" & err.Description, "Error","gmfi20")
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
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim xSql
	
	'SQL文
	xSearchSql = ""
	xSearchSql = xSearchSql & "SELECT M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD"
	xSearchSql = xSearchSql & "     , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD"
	xSearchSql = xSearchSql & "     , M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟ名称"
	xSearchSql = xSearchSql & "     , CASE WHEN M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD = 0 THEN '全物流センター' ELSE M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 END AS 物流ｾﾝﾀｰ名称 "
	xSearchSql = xSearchSql & "     , CASE WHEN M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD = 0 THEN 1 ELSE 0 END AS 順番"
	xSearchSql = xSearchSql & "  FROM M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫"
	xSearchSql = xSearchSql & "  LEFT JOIN"
	xSearchSql = xSearchSql & "       M_物流ｾﾝﾀｰ"
	xSearchSql = xSearchSql & "    ON M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD"
	xSearchSql = xSearchSql & "   AND M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD =M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD"
	xSearchSql = xSearchSql & " WHERE M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD >= " & aglngFrom
	xSearchSql = xSearchSql & "   AND M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD <= " & aglngTo 
	xSearchSql = xSearchSql & "   AND M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD = " & aplngShiiresakiCd 
	
	if (Request("selButuryuCenterList") <> "") and left(Request("selButuryuCenterList"),8) <> "NOSELECT" then 
		xSearchSql = xSearchSql & " AND M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD IN (" & Request("selButuryuCenterList") & ")"
	end if
	if clng(Session("Wk_BrcCd"))<>0 then 
		xSearchSql = xSearchSql & " AND (M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD IN (SELECT 物流ｾﾝﾀｰCD FROM M_物流ｾﾝﾀｰ営業所関連 WHERE 仕入先CD=" & aplngShiiresakiCd & " AND 営業所CD=" & clng(Session("Wk_BrcCd")) & ") or M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD=0)"
	end if
			
	if agstrKensakuNm <> "" then
		xSearchSql = xSearchSql & " AND M_仕分ｸﾞﾙｰﾌﾟ_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟ名称 LIKE '%" & agstrKensakuNm & "%'"
	end if

	xSearchSql = xSearchSql & " ORDER BY 5,1,2"

End Sub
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
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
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
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<input type="hidden" name="selButuryuCenterList" value="<%=Request("selButuryuCenterList")%>">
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
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim aplngCenterCd
	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngTotalData %></strong></font>
			<font color="white">
			件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="50px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="190px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">取扱商品ｸﾞﾙｰﾌﾟ名称</font></td></tr>
	<%
	aglngCnt = 0
	aplngCenterCd=99999
	Do until aglngCnt > ubound(agstrTblData,2) 
		if clng(aplngCenterCd)<>clng(agstrTblData(0,aglngCnt)) then
			aplngCenterCd=clng(agstrTblData(0,aglngCnt))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td colspan="2">
				<% = agstrTblData(3,aglngCnt) %>
			</td>
		</tr>
		<% else %>	
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			
			<%if Session("Wk_BrcCd")<>"0" and clng(agstrTblData(0,aglngCnt)) = 0 then '***** 営業所で入ってきた場合、全物流ｾﾝﾀｰは参照のみ%>
				<td width="50px" align="right"><% = agstrTblData(1,aglngCnt) %></td>
				<td width="190px"><% = agstrTblData(2,aglngCnt) %></td>

			<%else%>
				<!--取扱商品グループCD-->
				<td width="50px" align="right"><a href="javascript:afDataSend(<% = agstrTblData(1,aglngCnt) %>,<% = agstrTblData(0,aglngCnt) %>,'<% = agstrTblData(3,aglngCnt) %>');frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
				<!--取扱商品グループ名称-->
				<td width="190px"><a href="javascript:afDataSend(<% = agstrTblData(1,aglngCnt) %>,<% = agstrTblData(0,aglngCnt) %>,'<% = agstrTblData(3,aglngCnt) %>');frmMeisai.submit();"><% = agstrTblData(2,aglngCnt) %></a></td>

			<%end if%>
				
		</tr>
		<%
		aglngCnt = aglngCnt + 1
		end if
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidGroupCd">
			<input type="hidden" name="hidCenterCd">
			<input type="hidden" name="hidCenterName">
			
			</form>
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
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">検索データはありませんでした</font></strong>
		<%if Session("Wk_BrcCd")="0" then '***** 営業所で入ってきた場合は参照のみ%>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		</form>
		<%end if%>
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
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">ユーザによりデータが削除されています。<br>
		検索をやり直してください。</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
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
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">処理がタイムアウトになりました<br>時間をおいて再度実行してください</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>