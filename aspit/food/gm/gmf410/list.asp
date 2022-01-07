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
'*  機能概要　　　: 発注分類マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*				  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				  : 2001/04/20 Ver 003 店舗・本部の切り分けによる修正　by 大谷
'*				  : 2001/11/14 Ver 004 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*				  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//検索範囲From＆Toのチェック
function afChkFromTo()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmMeisai.txtFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmMeisai.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmMeisai.txtTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmMeisai.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmMeisai.txtFrom","document.frmMeisai.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmMeisai.txtKana" %>
	return true;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}
//明細部にデータを送る
function asDataSend(apintTenpoCd,apintHattyuBunruiCd,apintJyokenKbn,apintKigyoCd)
{
	//明細表示用
	frmMeisai.hidTenpoCd.value = apintTenpoCd;
	frmMeisai.hidHattyuBunruiCd.value = apintHattyuBunruiCd;
	frmMeisai.hidJyokenKbn.value = apintJyokenKbn;
	frmMeisai.hidKigyoCd.value = apintKigyoCd;
}
//検索ボタン使用不可解除
function CommandRedrawOK()
{
    parent.fraCommand.imgKensakuimg.removeAttribute("disabled");
    parent.fraCommand.imgKensakuimg.src="../images/kensaku.gif";
}
-->
</script>
</head>

<%
	call csSetCookie
	
	Dim aglngKigyoCd				'企業CD
	
	Dim agstrTenpoData()			'店舗検索結果データ
	Dim agstrTblData()				'発注分類検索結果データ
	Dim aglngRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrResultFlg				'検索結果フラグ
	Dim aglngHattyuBunruiFrom		'発注分類検索範囲From
	Dim aglngHattyuBunruiTo			'発注分類検索範囲To
	Dim aglngHattyuBunruiTotal		'発注分類検索データトータル件数
	Dim agintHattyuBunruiKensu		'発注分類検索データ表示件数
	Dim agstrTenpoKensakuNm			'店舗検索条件名称
	Dim agstrHattyuBunruiKensakuNm	'発注分類検索条件名称
	Dim agintTenpoCd				'店舗CD
	Dim agstrHattyuBunrui			'発注分類名称
	Dim agintJTenpoCd				'自店舗CD						（2001/04/20 追加 Otani）
	Dim agintTenpoKbn				'店舗区分（1：本部 1以外：店舗）（2001/04/20 追加 Otani）
	'2001/11/14 add start
	Dim aglngDataCnt				'業データ件数
	Dim agstrData()					'検索結果データ
	Dim aglngTenpoCnt				'店舗データ件数
	Dim aglngGyotaiCnt				'業態データ件数
	Dim agstrGyotaiData()			'業態検索結果データ
	Dim aglngKigyoCnt				'企業データ件数
	Dim agstrKigyoData()			'企業検索結果データ
	Dim agintJyokenKbn              '検索条件
	Dim agintComType                '利用者区分
	Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
	Dim agblnResultFlg				'検索結果フラグ
	Dim aglngSelKigyoCd             '企業CD
	'2001/11/14 add end
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd  = Session("wk_ComCD") '企業CD
	agintJTenpoCd = Session("wk_BrcCD") '自店舗CD
	
	'表示件数
	agintHattyuBunruiKensu = Request("selHyoujiKensuList")
	
	'*** 2001/11/14 update start takamatsu ***
'	agintComType = Session("wk_ComType") '自店舗CD
	agintComType = cstr(Session("wk_ComType")) '自店舗CD
	'仕入先取得
	if not(afGetKigyoCd()) then
		exit sub
	end if
	
	if agintComType = CON_SIIRE then '【仕入先】
		agintTenpoKbn="1"
	else
		'店舗区分取得
		if Not (afGetTenpoKbn) then
			exit sub
		end if
	end if
	
	'再検索ﾎﾞﾀﾝ押下時
	if Request("hidKensakuHoukou") = "" then
		
		'M_店舗検索
		call afGetTenpoCd
	
		'M_業態検索
		call afGetGyotaiCd
		
		if aglngTenpoCnt > 0 or aglngGyotaiCnt > 0 then
			call asEditHTML_TenpoM
		else
			agintError = 2
			call asNullHTML_TenpoM
		end if
		'*** 2001/11/14 update end takamatsu ***
		
		'HTML文作成
		%>
			<tr>
				<td nowrap width=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>コード</font>
				</td>
				<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				</td>
			</tr>
			<tr>
				<td nowrap width="65px" bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>名称</font>
				</td>
				<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
				</td>
			</tr>
		</table>
		<input type="hidden" name="hidJyokenKbn" value="<%=Request("rdoJyoken")%>">
		<input type="hidden" name="hidTenpoKbn" value="<%=agintTenpoKbn%>">
		<input type="hidden" name="hidKigyoCd" value="<%=Request("selKigyo")%>">
		<input type="hidden" name="hidJTenpoCd" value="<%=agintJTenpoCd %>">	
		<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
			onclick=" if (afChkFromTo()){asSetCookie(frmMeisai.selHyoujiKensuList.value);frmMeisai.submit();}" 
			id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear" onclick="reset();afInnerHTML();">
		</form>
		</center>
		<%call asEditJAVA%>
		</body>
		</html>
		<%
		exit sub
	end if
	
	'初期検索範囲設定
	
	'企業検索
	if Request("selKigyo")="NOSELECT" then
		aglngSelKigyoCd = ""
	else
		aglngSelKigyoCd = Request("selKigyo")
	end if	
		
	'店舗検索
	if Request("selTenpo")="NOSELECT" then
		agintTenpoCd = ""
	else
		agintTenpoCd = Request("selTenpo")
	end if	
		
	'発注分類検索
	if Request("txtFrom")="" then
		aglngHattyuBunruiFrom = 0
	else
		aglngHattyuBunruiFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngHattyuBunruiTo = 9999
	else
		aglngHattyuBunruiTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrHattyuBunrui = ""
	else
		agstrHattyuBunrui = Request("txtKana")
	end if
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	if ((agintTenpoKbn = "1") and Request("hidJyokenKbn") <> "2") or (Request("hidJyokenKbn") = "1") then
		'業態検索
		agintJyokenKbn = 1
		'SQL文
		if agintComType = CON_SIIRE then '【仕入先】
			xStr = "Select M_業態発注分類.業態CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,M_業態.業態名称,M_企業.企業CD,M_企業.企業略称" 
			xStr = xStr & " from M_業態発注分類 inner join M_業態 on M_業態.業態CD=M_業態発注分類.業態CD and M_業態.企業CD=M_業態発注分類.企業CD"
			xStr = xStr & " inner join M_企業 on M_企業.企業CD=M_業態発注分類.企業CD inner join M_企業仕入先 on M_企業仕入先.企業CD=M_業態発注分類.企業CD"
			xStr = xStr & " where M_企業仕入先.仕入先CD = " & aglngKigyoCd
			if aglngSelKigyoCd <> "" then
				xStr = xStr & " AND M_業態発注分類.企業CD = " &  aglngSelKigyoCd
			end if	
		else
			xStr = "Select M_業態発注分類.業態CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,M_業態.業態名称,M_企業.企業CD,M_企業.企業略称" 
			xStr = xStr & " from M_業態発注分類 inner join M_業態 on M_業態.業態CD=M_業態発注分類.業態CD and M_業態.企業CD=M_業態発注分類.企業CD"
			xStr = xStr & " inner join M_企業 on M_企業.企業CD=M_業態発注分類.企業CD "
			xStr = xStr & " where M_業態発注分類.企業CD = " & aglngKigyoCd
		end if
		if agintTenpoCd <> "" then
			xStr = xStr & " AND M_業態.業態CD = " & agintTenpoCd
		end if
		xStr = xStr & " AND M_業態発注分類.発注分類CD >= " & aglngHattyuBunruiFrom & " and M_業態発注分類.発注分類CD <= " & aglngHattyuBunruiTo 
		if agstrHattyuBunrui <> "" then
			xStr = xStr & " AND M_業態発注分類.発注分類名称 like '%" & agstrHattyuBunrui & "%'" 
		end if
		xStr = xStr & " order by M_業態発注分類.企業CD,M_業態発注分類.業態CD,M_業態発注分類.発注分類CD"
	
		'検索データの取得
		agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHattyuBunruiKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	else
		'店舗検索
		agintJyokenKbn = 2
		'Where条件文作成
		xWhere = ""
		if (agintTenpoKbn="1") then
		'本部
			if agintTenpoCd <> "" then
				xWhere = " M_店舗.店舗CD = " & agintTenpoCd
			end if
		else
		'店舗
			xWhere = " M_店舗.店舗CD = " & agintJTenpoCd
		end if
	
		if xWhere <> "" then
			xWhere = xWhere & " AND M_発注分類.発注分類CD >= " & aglngHattyuBunruiFrom & " and M_発注分類.発注分類CD <= " & aglngHattyuBunruiTo
		else
			xWhere = " 発注分類CD >= " & aglngHattyuBunruiFrom & " and M_発注分類.発注分類CD <= " & aglngHattyuBunruiTo
		end if  
		if agstrHattyuBunrui <> "" then
			xWhere = xWhere & " AND M_発注分類.発注分類名称 like '%" & agstrHattyuBunrui & "%'" 
		end if
		
'○--- よくわかんないけど使ってなさそうなのでとりあえずコメントに。。おおたに -------------------------------○

'	'検索結果表示用名称設定
'	'店舗名称
'	if agintTenpoCd <> "" then
'		'指定した店舗CDより名称を取得
'		xStr = "Select 店舗名称 from M_店舗 "
'		xStr = xStr & "where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintTenpoCd
'		
'		agstrResultFlg = cfGetSearchData(xStr,agstrTenpoKensakuNm,true)
'		
'		if agstrResultFlg <> SQL_SUCCESS then
'			agstrTenpoKensakuNm = "無し"
'		end if		
'	else
'		agstrTenpoKensakuNm = "無し"
'	end if
'	
'	'発注分類名称
'	if agstrHattyuBunrui <> "" then
'		agstrHattyuBunruiKensakuNm = "＊" & agstrHattyuBunrui & "＊"
'	else
'		agstrHattyuBunruiKensakuNm = "無し"
'	end if
'
'○----------------------------------------------------------------------------------------------------------○
		if agintComType = CON_SIIRE then '【仕入先】
			xStr = "Select M_発注分類.店舗CD,M_発注分類.発注分類CD,M_発注分類.発注分類名称,M_店舗.店舗名称,M_企業.企業CD,M_企業.企業略称" 
			xStr = xStr & " from M_発注分類 inner join M_店舗 on M_店舗.店舗CD=M_発注分類.店舗CD and M_店舗.企業CD=M_発注分類.企業CD"
			xStr = xStr & " inner join M_企業 on M_企業.企業CD=M_発注分類.企業CD inner join M_企業仕入先 on M_企業仕入先.企業CD=M_発注分類.企業CD"
			xStr = xStr & " where M_企業仕入先.仕入先CD = " & aglngKigyoCd & " and"
			if aglngSelKigyoCd <> "" then
				xStr = xStr & " M_発注分類.企業CD = " & aglngSelKigyoCd & " and"
			end if
		else
		'SQL文
			xStr = "Select M_発注分類.店舗CD,M_発注分類.発注分類CD,M_発注分類.発注分類名称,M_店舗.店舗名称,M_企業.企業CD,M_企業.企業略称" 
			xStr = xStr & " from M_発注分類 inner join M_店舗 on M_店舗.店舗CD=M_発注分類.店舗CD and M_店舗.企業CD=M_発注分類.企業CD"
			xStr = xStr & " inner join M_企業 on M_企業.企業CD=M_発注分類.企業CD "
			xStr = xStr & " where M_発注分類.企業CD = " & aglngKigyoCd & " and"
		end if
		xStr = xStr & xWhere & " order by M_発注分類.企業CD,M_発注分類.店舗CD,M_発注分類.発注分類CD"
	
		'検索データの取得
		agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHattyuBunruiKensu),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	end if
	
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		aglngHattyuBunruiTotal = 0
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		aglngHattyuBunruiTotal = 0
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		'検索データ総数設定
		aglngHattyuBunruiTotal = 0
		call asErrorHTML
	case else
	'HTML文作成
		'検索データ総数設定
		aglngHattyuBunruiTotal = aglngTotalData
		call asEditHTML
	end select
		
end sub
%> 

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 002
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
		'検索結果データ表示
		call asKekkaTbl
		%>
		</body>
		</html>
		<%
	case BUTTON_BACK
	'最後のページのときの処理
		%>
		<table width=100% align=center border=0 cellspacing=0 cellpadding=0>
			<tr>
				<td nowrap align=center height=27px valign=top>
					<input type="button" value="前のデータ" id="button1" name="button1" onclick="frmBeforedata.submit();">
				</td>
				<td nowrap align=center height=27px valign=top>
					<input type="button" value="次のデータ" id="button1" name="button1" disabled>
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=2>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHattyuBunruiKensu %>>
		<input type="hidden" name="selKigyo" value=<% = aglngSelKigyoCd %>>
		<input type="hidden" name="selTenpo" value=<% = agintTenpoCd %>>
		<input type="hidden" name="txtFrom" value=<% = aglngHattyuBunruiFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngHattyuBunruiTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrHattyuBunrui %>>
		<input type="hidden" name="hidJyokenKbn" value="<% = agintJyokenKbn %>">
		</form>
		</body>
		</html>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<table width=100% align=center border=0 cellspacing=0 cellpadding=0>
			<tr>
				<td nowrap align=center height=27px valign=top>
					<input type="button" value="前のデータ" id="button1" name="button1"onclick=frmBeforedata.submit();>
				</td>
				<td nowrap align=center height=27px valign=top>
					<input type="button" value="次のデータ" id="button1" name="button1" onclick=frmNextdata.submit();>
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="list.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=2>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHattyuBunruiKensu %>>
		<input type="hidden" name="selKigyo" value=<% = aglngSelKigyoCd %>>
		<input type="hidden" name="selTenpo" value=<% = agintTenpoCd %>>
		<input type="hidden" name="txtFrom" value=<% = aglngHattyuBunruiFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngHattyuBunruiTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrHattyuBunrui %>>
		<input type="hidden" name="hidJyokenKbn" value="<% = agintJyokenKbn %>">
		</form>
		<!--次ボタン用フォーム-->
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=1>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHattyuBunruiKensu %>>
		<input type="hidden" name="selKigyo" value=<% = aglngSelKigyoCd %>>
		<input type="hidden" name="selTenpo" value=<% = agintTenpoCd %>>
		<input type="hidden" name="txtFrom" value=<% = aglngHattyuBunruiFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngHattyuBunruiTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrHattyuBunrui %>>
		<input type="hidden" name="hidJyokenKbn" value="<% = agintJyokenKbn %>">
		</form>
		</body>
		</html>
		<%
	case BUTTON_NEXT
		%>
		<table width=100% align=center border=0 cellspacing=0 cellpadding=0>
			<tr>
				<td nowrap align=center height=27px valign=top>
					<input type="button" value="前のデータ" id="button1" name="button1" disabled>
				</td>
				<td nowrap align=center height=27px valign=top>
					<input type="button" value="次のデータ" id="button1" name="button1" onclick="frmNextdata.submit();">
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--次ボタン用フォーム-->
		<form action="list.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value=1>
		<input type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHattyuBunruiKensu %>>
		<input type="hidden" name="selKigyo" value=<% = aglngSelKigyoCd %>>
		<input type="hidden" name="selTenpo" value=<% = agintTenpoCd %>>
		<input type="hidden" name="txtFrom" value=<% = aglngHattyuBunruiFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngHattyuBunruiTo %>>
		<input type="hidden" name="txtKana" value=<% = agstrHattyuBunrui %>>
		<input type="hidden" name="hidJyokenKbn" value="<% = agintJyokenKbn %>">
		</form>
		</body>
		</html>
		<%
	end select
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 002
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	Dim apintIndx		'ループカウンタ 
	Dim apintTenpoCd	'店舗CD
	Dim apintKigyoCd	'企業CD
	
	'HTML文作成
	%>
	<table width="240px" height=20px align="center" border="1" cellspacing="1" cellpadding="2" 
		bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr align="center">
		<td nowrap bgcolor=<% = MASTER_TABLE_TITLE %>>
		<font color=white>件数：</font>
		<font color=white><strong><% = aglngHattyuBunruiTotal %></strong></font>
		<font color=white>
		件（<% = aglngRcdNum/CInt(agintHattyuBunruiKensu)+1%> / <% = (aglngHattyuBunruiTotal+CInt(agintHattyuBunruiKensu)-1)\CInt(agintHattyuBunruiKensu) %>ページ）
		</font>
		</td>
	</tr>
	</table>
	
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table width="240px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<tr>
	<td width=45px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>コード</font></td>
	<td width=185px height=15px align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>発注分類名称</font></td>
	</tr>
	<%
		apintIndx = 0
		apintKigyoCd=999999999
		apintTenpoCd=99999
		
		Do until apintIndx > ubound(agstrTblData,2)
			if agintComType = CON_SIIRE then '【仕入先】
				if clng(apintKigyoCd) <> clng(agstrTblData(4,apintIndx)) then
					apintKigyoCd=clng(agstrTblData(4,apintIndx))
					%>
					<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
						<td colspan=2><b><%=agstrTblData(5,apintIndx)%></b></td>
					</tr>
				<%end if
			end if
			if clng(apintTenpoCd) <> clng(agstrTblData(0,apintIndx)) then
				apintTenpoCd=clng(agstrTblData(0,apintIndx))
				%>
				<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
					<td colspan=2><%=agstrTblData(3,apintIndx)%></td>
				</tr>
			<% else %>	
				<tr bgcolor=<% = MASTER_TABLE_FIELD %>>
					<!--発注分類CD-->
					<td width=45px align=right>
						<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx) %>,<% = agstrTblData(1,apintIndx) %>,<% = agintJyokenKbn %>,<% = agstrTblData(4,apintIndx) %>);frmMeisai.submit();"><% = agstrTblData(1,apintIndx) %></a></td>
					<!--発注分類名称-->
					<td width=185px>
						<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx) %>,<% = agstrTblData(1,apintIndx) %>,<% = agintJyokenKbn %>,<% = agstrTblData(4,apintIndx) %>);frmMeisai.submit();"><% = agstrTblData(2,apintIndx) %></a></td>
				</tr>
				<%
				apintIndx = apintIndx + 1
			end if
		Loop
	%>
	<!--明細表示-->
	<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidTenpoCd">		   
		<input type="hidden" name="hidHattyuBunruiCd">			   
		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">			   
		<input type="hidden" name="hidJTenpoCd" value="<% = agintJTenpoCd %>">
		<input type="hidden" name="hidJyokenKbn" value="<% = agintJyokenKbn %>">
		<input type="hidden" name="hidKigyoCd" value="<%=aglngSelKigyoCd%>">
	</form>

	</table>
	<%
end sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 002
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	<input type="hidden" name="selHyoujiKensuList" value=<% = agintHattyuBunruiKensu %>>
	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">			   
	<input type="hidden" name="hidJTenpoCd" value="<% = agintJTenpoCd %>">		
	<input type="hidden" name="hidJyokenKbn" value="<% = agintJyokenKbn %>">
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>"> 
	</form>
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
'*  版数　　　: 002
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
	
	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています<br>
	検索をやり直してください</font></strong>
	<p>
	<FORM action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<INPUT type="submit" value="検索画面に戻る" id=button1 name=subBack>
	<input type="hidden" name="selHyoujiKensuList" value=<% = agintHattyuBunruiKensu %>>
	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">			   
	<input type="hidden" name="hidJTenpoCd" value="<% = agintJTenpoCd %>">
	<input type="hidden" name="hidJyokenKbn" value="<% = agintJyokenKbn %>">
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	</FORM>	
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 002
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー<br>
	(管理者に問い合わせてください)</font></strong>
	<p>
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" >
	<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
	<input type="hidden" name="selHyoujiKensuList" value=<% = agintHattyuBunruiKensu %>>
	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">			   
	<input type="hidden" name="hidJTenpoCd" value="<% = agintJTenpoCd %>">
	<input type="hidden" name="hidJyokenKbn" value="<% = agintJyokenKbn %>">
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">	   
	</form>
	</center>
	</body>
	</html>
	<%
end sub
%>
	
<%
Sub asEditHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_TenpoM() 
'*  機能概要　: 店舗CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*  　　　　　: 2002/01/21 Ver 003 企業の"選択なし"を不可に  by 高松
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************	
	Dim apintIdx	'ループカウンタ
	
	if agintComType = CON_SIIRE then '【仕入先】
		cgstrSecondValueNm	= "valGyotai"									'業態リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtGyotai"										'業態リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntGyotai"									'業態リスト企業毎カウント JAVA格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)							'配列セット(企業)
		call csMoveArray(agstrGyotaiData,cgintSecond)						'配列セット(業態)
		call csMakeSecondArray(agblnResultFlg,aglngKigyoCnt,0,2,0,1)		'Java配列セット
		call csChgSecondListValue
	
		cgstrSecondValueNm	= "valTenpo"									'店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"										'店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"									'店舗リスト企業毎カウント JAVA格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)							'配列セット(企業)
		call csMoveArray(agstrTenpoData,cgintSecond)						'配列セット(店舗)
		call csMakeSecondArray(agblnResultFlg,aglngKigyoCnt,0,2,0,1)		'Java配列セット
		call csChgSecondListValue
	end if
	
	'検索結果データ表示
	%>
	<center>
	<body onload="document.frmMeisai.selHyoujiKensuList.focus();afInnerHTML();CommandRedrawOK();">
	<form action="list.asp" method="post" name="frmMeisai" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
	<td align="center"><font color="white">発注分類検索</font></td>
	</tr>
	</table>	
	
	<table width="240px" height="20px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
			</td>
			<td nowrap width="140px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
				<%
					for apintIdx=5 to 25 step 5
						if apintIdx=cint(agintHattyuBunruiKensu) then%>
							<option value="<%=apintIdx%>" selected><%=apintIdx%></option><%
						else
							%><option value="<%=apintIdx%>"><%=apintIdx%></option><%
						end if
					next
				%>
				</select>件
			</td>
		</tr>
		<%if agintComType = CON_SIIRE then '【仕入先】%>
		<tr>
			<td width="65px" bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap><font color="white">企業</font>
			</td>
			<td width="*" bgcolor="<%=MASTER_TABLE_FIELD%>">
				<select size="1" name="selKigyo" style="width:160px" onchange="afChangeKigyo();">
				<%call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)%>
			</td>
		</tr>
		<%else%>
			<input type="hidden" name="selKigyo" value="<%=agstrKigyoData(0,0)%>">
		<%end if%>
		<%if agintTenpoKbn = "1" then%>
			<tr>
			<td width="65px" bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap><font color="white">検索条件</font>
			</td>
			<%if cLng(aglngGyotaiCnt) > 0 then%>
				<td width="*" bgcolor="<%=MASTER_TABLE_FIELD%>">
				<%if agintComType = CON_SIIRE then '【仕入先】%>
					<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(1);" checked>業態
					<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(2);">店舗
				<%else%>
					<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(3);" checked>業態
					<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(4);">店舗
				<%end if%>
				</td>
				</tr>
				<tr>
				<td width="65px" bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap><font color="white" id="idTenpoNm">業態</font>
				</td>
				<td width="*" bgcolor="<%=MASTER_TABLE_FIELD%>" id="idTenpoSel">
					<select size="10" name="selTenpo" style="WIDTH: 160px">
					</select>
				</td>
				</tr>
			<%else%>
				<td width="*" bgcolor="<%=MASTER_TABLE_FIELD%>">
				<%if agintComType = CON_SIIRE then '【仕入先】%>
					<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(1);">業態
					<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(2);" checked>店舗
				<%else%>
					<input type="radio" value="1" name="rdoJyoken" onclick="afChangeJyoken(3);">業態
					<input type="radio" value="2" name="rdoJyoken" onclick="afChangeJyoken(4);" checked>店舗
				<%end if%>
				</td>
				</tr>
				<tr>
				<td width="65px" bgcolor="<%=MASTER_TABLE_TITLE%>" nowrap><font color="white" id="idTenpoNm">店舗</font>
				</td>
				<td width="*" bgcolor="<%=MASTER_TABLE_FIELD%>" id="idTenpoSel">
					<select size="10" name="selTenpo" style="WIDTH: 160px">
					</select>
				</td>
				</tr>
			<%end if%>
		<%else%>
			<%if cLng(aglngTenpoCnt) > 0 then%>
				<input type="hidden" name="selTenpo"  value="<%=agstrTenpoData(0,0)%>">
			<%end if%>
		<%end if%>

<%
end sub
%>

<%
Sub asNullHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_TenpoM() 
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************	
	
	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function afTenpoM_NONE_HTML()
	{
		var apintError = <%=agintError%>
		
		switch (apintError){
		case 0:parent.location.href="tenpomdata_none.asp?xMsg=店舗マスタに該当データがありませんでした";break;
		case 1:parent.location.href="tenpomdata_none.asp?xMsg=企業仕入先マスタに該当データがありませんでした";break;
		case 2:parent.location.href="tenpomdata_none.asp?xMsg=店舗マスタ・業態マスタに該当データがありませんでした";break;
		}
	}
	-->
	</script>
	<body onload="afTenpoM_NONE_HTML();CommandRedrawOK();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_TenpoM() 
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 田中
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function afTenpoM_ERROR_HTML()
	{
		parent.location.href="tenpomdata_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="afTenpoM_ERROR_HTML();CommandRedrawOK();">
	</body>
	</html>
<%	
end sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 002
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/11/14 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'************************************************************************
Dim apstrSql

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & agintJTenpoCd & ""
			 
	select case cfGetSearchData(apstrSql,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		 call asErrorHTML_TenpoM
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 0
		call asNullHTML_TenpoM
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>

<%
function afGetKigyoCd()
'************************************************************************
'*  関数名　　: function afGetKigyoCd() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/14 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apstrSql

	afGetKigyoCd = false
	
	if agintComType = CON_SIIRE then '【仕入先】
	
		'企業仕入先マスタからデータ取得
		apstrSql = "SELECT M_企業仕入先.企業CD,M_企業.企業略称 " _
				 & "FROM M_企業仕入先,M_企業 " _
				 & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " AND " _
				 & "M_企業仕入先.企業CD = M_企業.企業CD " _
				 & "ORDER BY M_企業仕入先.企業CD"
	
		select case cfMkArraySearchData(apstrSql,aglngKigyoCnt,agstrKigyoData,True)
		case SQL_NG
		'エラー
			call asErrorHTML_TenpoM
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintError = 1
			call asNullHTML_TenpoM
			exit function
		end select
	
	else
		aglngKigyoCnt = 1
		redim agstrKigyoData(1,0)
		agstrKigyoData(0,0) = aglngKigyoCd
		agstrKigyoData(1,0) = Session("wk_ComName")
	end if
	
	afGetKigyoCd = true
	
End function
%>

<%
function afGetTenpoCd()
'************************************************************************
'*  関数名　　: function afGetTenpoCd() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/14 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apstrSql

	afGetTenpoCd = false
	
	aglngTenpoCnt = 0
	
	'本部の場合、又は、仕入先の場合、店舗選択のリストボックスを表示
	if (agintTenpoKbn="1") or (agintComType = CON_SIIRE) then
		if agintComType = CON_SIIRE then '【仕入先】
			'SQL文
			apstrSql = "Select 店舗CD,店舗名称,企業CD from M_店舗"
			apstrSql = apstrSql & " order by 企業CD,店舗CD"
		else
			'SQL文
			apstrSql = "Select 店舗CD,店舗名称,企業CD from M_店舗 where 企業CD = " & aglngKigyoCd
			apstrSql = apstrSql & " order by 店舗CD"
		end if
	else
		'SQL文
		apstrSql = "Select 店舗CD,店舗名称,企業CD from M_店舗 where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & agintJTenpoCd
		apstrSql = apstrSql & " order by 店舗CD"
	end if
				
	'検索データの取得
	select case cfMkArraySearchData(apstrSql,aglngTenpoCnt,agstrTenpoData,True)
	case SQL_NG
	'エラー
		call asErrorHTML_TenpoM
		exit function
	end select
	
	afGetTenpoCd = true
	
End function
%>

<%
function afGetGyotaiCd()
'************************************************************************
'*  関数名　　: function afGetGyotaiCd() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/14 Ver 001 版数を001とする  by 高松
'************************************************************************
Dim apstrSql

	afGetGyotaiCd = false
	
	aglngGyotaiCnt = 0
	
	if agintComType = CON_SIIRE then '【仕入先】
		'SQL文
		apstrSql = "Select 業態CD,業態名称,企業CD from M_業態 "
		apstrSql = apstrSql & " order by 企業CD,業態CD"
	else
		'SQL文
		apstrSql = "Select 業態CD,業態名称,企業CD from M_業態 where 企業CD = " & aglngKigyoCd
		apstrSql = apstrSql & " order by 業態CD"
	end if
				
	'検索データの取得
	select case cfMkArraySearchData(apstrSql,aglngGyotaiCnt,agstrGyotaiData,True)
	case SQL_NG
	'エラー
		call asErrorHTML_TenpoM
		exit function
	end select
	
	afGetGyotaiCd = true
	
End function
%>

<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/14 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
dim apIdx               '添字
dim apIdy               '添字
dim apstrData           '

%>
<script Language="JavaScript">
<!--

var xIdx;										//添字
var xWkData;									//ＷＫ領域
var xStr;										//文字格納領域
var xTenpoKbn = <%=agintTenpoKbn%>;				//店舗区分
var xGyotaiCnt = <%=aglngGyotaiCnt%>;			//業態件数
var xTenpoCnt = <%=aglngTenpoCnt%>;				//店舗件数
var xaryGyotaiData = new Array(xGyotaiCnt);		//業態テーブル
var xaryTenpoData = new Array(xTenpoCnt);		//店舗テーブル
var xComType = <%=agintComType%>;				//利用者区分

	//業態テーブル確保
	for (xIdx = 0; xIdx<=xGyotaiCnt; xIdx++){
		xaryGyotaiData[xIdx] = new Array(1);
	}
	<%
	for apIdx = 0 to 1 step 1
		for apIdy = 0 to aglngGyotaiCnt - 1 step 1
			apstrData = agstrGyotaiData(apIdx,apIdy)
			%>
				xaryGyotaiData[<%=apIdx%>][<%=apIdy%>] = "<%=apstrData%>";
			<%
		next
	next
	%>
	
	//店舗テーブル確保
	for (xIdx = 0; xIdx<=xTenpoCnt ; xIdx++){
		xaryTenpoData[xIdx] = new Array(1);
	}
	<%
	for apIdx = 0 to 1 step 1
		for apIdy = 0 to aglngTenpoCnt - 1 step 1
			apstrData = agstrTenpoData(apIdx,apIdy)
			%>
				xaryTenpoData[<%=apIdx%>][<%=apIdy%>] = "<%=apstrData%>";
			<%
		next
	next
	%>

//初期処理
function afInnerHTML()
{
	if (xComType == "2"){
		if (xTenpoKbn == "1"){
			if (Number(xGyotaiCnt) > 0){
				afChangeJyoken(1);
			}else{
				afChangeJyoken(2);
			}
		}else{
			afChangeJyoken(5);
		}
	}else{
		if (xTenpoKbn == "1"){
			if (Number(xGyotaiCnt) > 0){
				afChangeJyoken(3);
			}else{
				afChangeJyoken(4);
			}
		}else{
			afChangeJyoken(5);
		}
	}
}

//検索条件変更
function afChangeJyoken(apintFlg)
{
	switch(Number(apintFlg)){
	case 1:
		csChgSecondListValue(frmMeisai.selTenpo,frmMeisai.selKigyo.selectedIndex,null,false,true,valGyotai,txtGyotai,cntGyotai,null,true);
		frmMeisai.hidJyokenKbn.value = "1";
		idTenpoNm.innerHTML="業態";
		break;
	case 2:
		csChgSecondListValue(frmMeisai.selTenpo,frmMeisai.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo,null,true);
		frmMeisai.hidJyokenKbn.value = "2";
		idTenpoNm.innerHTML="店舗";
		break;
	case 3:
		frmMeisai.hidJyokenKbn.value = "1";
		frmMeisai.selTenpo.length = 0;
		frmMeisai.selTenpo.length = Number(xGyotaiCnt) + 1;
		frmMeisai.selTenpo[0].value = '<%=cgstrNoselectValue%>';
		frmMeisai.selTenpo[0].text = '<%=cgstrNoselecttext%>';
		if (Number(xGyotaiCnt) > 0){
			for (xIdx=1;xIdx<=Number(xGyotaiCnt);xIdx++){
				frmMeisai.selTenpo[xIdx].value = xaryGyotaiData[0][xIdx - 1];
				frmMeisai.selTenpo[xIdx].text = xaryGyotaiData[1][xIdx - 1];
			}
		}
		idTenpoNm.innerHTML="業態";
		break;
	case 4:
		frmMeisai.hidJyokenKbn.value = "2";
		frmMeisai.selTenpo.length = 0;
		frmMeisai.selTenpo.length = Number(xTenpoCnt) + 1;
		frmMeisai.selTenpo[0].value = '<%=cgstrNoselectValue%>';
		frmMeisai.selTenpo[0].text = '<%=cgstrNoselecttext%>';
		if (Number(xTenpoCnt) > 0){
			for (xIdx=1;xIdx<=Number(xTenpoCnt);xIdx++){
				frmMeisai.selTenpo[xIdx].value = xaryTenpoData[0][xIdx - 1];
				frmMeisai.selTenpo[xIdx].text = xaryTenpoData[1][xIdx - 1];
			}
		}
		idTenpoNm.innerHTML="店舗";
		break;
	case 5:
		frmMeisai.hidJyokenKbn.value = "2";
	}
}

//企業変更
function afChangeKigyo()
{
	frmMeisai.hidKigyoCd.value = frmMeisai.selKigyo.value;
	
	if (xComType == "2"){
		switch (frmMeisai.hidJyokenKbn.value){
		case "1":
			afChangeJyoken(1);
			break;
		case "2":
			afChangeJyoken(2);
			break;
		}
	}
}

//-->
</script>
<%
End Sub
%>