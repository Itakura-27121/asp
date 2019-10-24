<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名	: list.asp
'*  版数		: 001
'*  機能概要	: 経費実績入力支援マスタからリストを作成
'*  備考		:
'*  更新履歴	: 2006/02/21 Rev 6.2.23 新規作成 by Abe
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

//検索範囲From＆Toのチェック
function afChkFromTo()
{	
	//全角から半角へ変更(From)
	<% csToHankaku "document.frmTenpoList.txtFrom" %>
	//数値チェック(From)
	<% csIsCode "document.frmTenpoList.txtFrom" %>
	//全角から半角へ変更(To)
	<% csToHankaku "document.frmTenpoList.txtTo" %>
	//数値チェック(To)
	<% csIsCode "document.frmTenpoList.txtTo" %>
	//大小比較チェック
	<% csNumcompare "document.frmTenpoList.txtFrom","document.frmTenpoList.txtTo" %>
	//名称検索SQLチェック
	<% csChkSQL "document.frmTenpoList.txtKana" %>
	return true;
}

//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmTenpoList.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//-->
</script>

<%
	call csSetCookie
	
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg		'検索結果フラグ
	Dim aglngCnt			'カウンタ
	Dim agintHyoujiKensu	'表示件数
	Dim agstrTiku			'地区CD保持
	Dim aglngFrom			'店舗コード開始値
	Dim aglngTo				'店舗コード終了値
	Dim agstrKana			'名称
	Dim agintHyojiJyotai	'表示状態
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub	

	If Request("selHyoujiKensuList") = "" Then
		agintHyoujiKensu = 15
	Else
		agintHyoujiKensu = Request("selHyoujiKensuList")
	End If

	aglngRcdNum = Request("hidRcdNumber")

	If Request("txtFrom") <> "" Then
		aglngFrom = Request("txtFrom")
	Else
		aglngFrom = 0
	End If
	If Request("txtTo") <> "" Then
		aglngTo = Request("txtTo")
	Else
		aglngTo = 9999
	End If
	agstrKana = Request("txtKana")
	If Request("rdoHyoji") <> "" Then
		agintHyojiJyotai = Request("rdoHyoji")
	Else
		agintHyojiJyotai = 0
	End If

	If Request("hidKensakuHoukou") = "9" Then
		Call asCreateSearchHTML
	Else
		'SQL文
		xStr = " select distinct "
		xStr = xStr & " 	M_地区.地区CD, M_地区.地区名称, "
		If CLng(agintHyojiJyotai) = 1 Then
			' 地区設定の場合は店舗情報はいらない
			xStr = xStr & "		0 as 店舗CD, '' as 店舗名称, "
		Else
			xStr = xStr & " 	M_店舗.店舗CD as 店舗CD, M_店舗.店舗名称 as 店舗名称, "
		End If
		xStr = xStr & " 	case when 企業設定.企業件数 is null then '　' else '有' end as 企業設定, "
		xStr = xStr & " 	case when 地区設定.地区件数 is null then '　' else '有' end as 地区設定, "
		If CLng(agintHyojiJyotai) = 1 Then
			' 地区設定の場合は店舗情報はいらない
			xStr = xStr & "		'　' as 店舗設定 "
		Else
			xStr = xStr & " 	case when 店舗設定.店舗件数 is null then '　' else '有' end as 店舗設定 "
		End If
		xStr = xStr & " from M_地区 left join M_店舗 on "
		xStr = xStr & " 	M_地区.企業CD = M_店舗.企業CD and  "
		xStr = xStr & " 	M_地区.地区CD = M_店舗.地区CD "
''		If CLng(agintHyojiJyotai) = 1 Then
''			' 地区設定の場合は店舗情報はいらない
''			xStr = xStr & "		'　' as 店舗設定 "
''			xStr = xStr & " from M_地区 "
''		Else
''			xStr = xStr & " 	case when 店舗設定.店舗件数 is null then '　' else '有' end as 店舗設定 "
''			xStr = xStr & " from M_地区 left join M_店舗 on "
''			xStr = xStr & " 	M_地区.企業CD = M_店舗.企業CD and  "
''			xStr = xStr & " 	M_地区.地区CD = M_店舗.地区CD "
''		End If
		xStr = xStr & " left outer join ( "
		xStr = xStr & " 	select count(企業CD) as 企業件数, 企業CD from M_経費実績入力支援 "
		xStr = xStr & " 	where 地区CD = 0 and 店舗CD = 0 "
		xStr = xStr & " 	group by 企業CD "
		xStr = xStr & " ) as 企業設定 on "
		xStr = xStr & " 	M_地区.企業CD = 企業設定.企業CD "
		xStr = xStr & " left outer join ( "
		xStr = xStr & " 	select count(企業CD) as 地区件数, 企業CD, 地区CD from M_経費実績入力支援 "
		xStr = xStr & " 	where 地区CD <> 0 and 店舗CD = 0 "
		xStr = xStr & " 	group by 企業CD, 地区CD "
		xStr = xStr & " ) as 地区設定 on "
		xStr = xStr & " 	M_地区.企業CD = 地区設定.企業CD and "
		xStr = xStr & " 	M_地区.地区CD = 地区設定.地区CD "
		If CLng(agintHyojiJyotai) <> 1 Then
			' 地区設定以外の場合
			xStr = xStr & " left outer join ( "
			xStr = xStr & " 	select count(企業CD) as 店舗件数, 企業CD, 店舗CD from M_経費実績入力支援 "
			xStr = xStr & " 	where 店舗CD <> 0 "
			xStr = xStr & " 	group by 企業CD, 店舗CD "
			xStr = xStr & " ) as 店舗設定 on "
			xStr = xStr & " 	M_店舗.企業CD = 店舗設定.企業CD and "
			xStr = xStr & " 	M_店舗.店舗CD = 店舗設定.店舗CD "
		End If
		xStr = xStr & " where M_地区.企業CD = " & Session("wk_ComCd")

		If InStr(Trim(Request("selTikuList")), "NOSELECT") = 0 And Request("selTikuList") <> "" Then
			' 地区選択で地区を選択している場合は絞り込む
			xStr = xStr & " and M_地区.地区CD in (" & Replace(Request("selTikuList"), "NOSELECT", 0) & ") "
		End If
''		If CLng(agintHyojiJyotai) <> 1 Then
			' 地区設定以外の場合
			xStr = xStr & " and (M_店舗.店舗CD >= " & aglngFrom & " and M_店舗.店舗CD <= " & aglngTo & ") "
			If agstrKana <> "" Then
				xStr = xStr & " and M_店舗.店舗名称 like '%" & Trim(agstrKana) & "%' "
			End If
''		End If

		xStr = xStr & " order by "
		If CStr(agintHyojiJyotai) <> "2" Then
			xStr = xStr & " M_地区.地区CD, "
		End If
		xStr = xStr & " 店舗CD, 地区名称, 店舗名称, 企業設定, 地区設定, 店舗設定 "
''		xStr = xStr & " order by M_地区.企業CD "
''		If CStr(agintHyojiJyotai) <> "2" Then
''			' 店舗順の場合以外
''			xStr = xStr & " , M_地区.地区CD "
''		End If
''		If CLng(agintHyojiJyotai) <> 1 Then
''			' 地区設定以外の場合
''			xStr = xStr & " , M_店舗.店舗CD "
''		End If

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
				call asErrorHTML
			case else
				'HTML文作成
				call asEdithtml
		end select
	End If
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名		: Sub asEdithtml() 
'*  版数		: 001
'*  機能概要	: 検索データ表示HTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2006/02/21 Rev 6.2.23 新規作成 by Abe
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
			<tr height="27px">
				<td NOWRAP align="center" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></td>
				<td NOWRAP align="center" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<form action="list.asp" method="post" name="frmChgPage" target="fraTenpoList">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="selTikuList" value="<%=Request("selTikuList")%>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKana %>">
		<input type="hidden" name="rdoHyoji" value="<% = agintHyojiJyotai %>">
	</form>
	
</body>
</html>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名		: Sub asKekkaTbl() 
'*  版数		: 001
'*  機能概要	: 検索結果のテーブルHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2006/02/21 Rev 6.2.23 新規作成 by Abe
'************************************************************************
Dim xHrefS
Dim xHrefE
	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
		bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr ALIGN="center" height="15px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngTotalData %></strong></font>
				<font color="white">
				件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)
				</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="15px">
			<td width="40px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td width="165px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">店舗名称</font></td>
			<td width="35px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">設定</font></td></tr>
		<tr bgcolor="<%=MASTER_TABLE_FIELD%>">
			<!--企業CD-->
			<td align="left" colspan="2">&nbsp;<a href="javascript:frmKamokuList.hidTikuCd.value='0';frmKamokuList.hidTenpoCd.value='0';frmKamokuList.hidSelectName.value='企業基本設定';frmKamokuList.submit();">企業基本設定</a></td>
			<!--設定-->
			<td align="center"><% = agstrTblData(4,aglngCnt) %></td></tr>
<%			agstrTiku=0
			aglngCnt = 0
			Do until aglngCnt > ubound(agstrTblData,2) 
				' 店舗リンク用
				xHrefS="<a href=""javascript:frmKamokuList.hidTikuCd.value='" & agstrTblData(0,aglngCnt)
				xHrefS= xHrefS & "';frmKamokuList.hidTenpoCd.value='" & agstrTblData(2,aglngCnt)
				xHrefS= xHrefS & "';frmKamokuList.hidSelectName.value='" & agstrTblData(3,aglngCnt)
				xHrefS= xHrefS & "';frmKamokuList.submit();"">"
				xHrefE="</a>"
				if clng(agstrTiku)<>clng(agstrTblData(0,aglngcnt)) then
%>
<%					If CLng(agintHyojiJyotai) <> 2 Then %>
				<tr bgcolor="<% = MASTER_TABLE_SUBFIELD %>">
					<!--地区CD-->
					<td align="left" colspan="2">&nbsp;<a href="javascript:frmKamokuList.hidTikuCd.value='<%=agstrTblData(0,aglngCnt)%>';frmKamokuList.hidTenpoCd.value='0';frmKamokuList.hidSelectName.value='<%=agstrTblData(1,aglngCnt)%>';frmKamokuList.submit();"><% = agstrTblData(1,aglngCnt) %></a></td>
					<!--設定-->
					<td align="center"><% = agstrTblData(5,aglngCnt) %></td></tr>
<%					End If %>
<%				end if %>
<%					If CLng(agintHyojiJyotai) <> 1 Then %>
				<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
					<!--店舗CD-->
					<td align="right"><%=xHrefS%><% = agstrTblData(2,aglngCnt) %><%=xHrefE%></td>
					<!--店舗名称-->
					<td align="Left"><%=xHrefS%><% = agstrTblData(3,aglngCnt) %><%=xHrefE%></td>
					<!--設定-->
					<td align="center"><% = agstrTblData(6,aglngCnt) %></td></tr>
<%					End If %>
<%				agstrTiku=agstrTblData(0,aglngCnt)
				aglngCnt = aglngCnt + 1
			Loop
		%>
		<form action="list2.asp" method="POST" name="frmKamokuList" target="fraKamokuList" onsubmit="return false">
			<input type="hidden" name="hidTikuCd">
			<input type="hidden" name="hidTenpoCd">
			<input type="hidden" name="hidSelectName">
		</form>
		<form action="list.asp" method="POST" name="frmTenpoList" target="_self" onsubmit="return false"></form>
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">検索データはありませんでした</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmTenpoList" target="fraTenpoList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="hidKensakuHoukou" value="9">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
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
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">ユーザによりデータが削除されています。<br>
		検索をやり直してください。</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmTenpoList" target="fraTenpoList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="hidKensakuHoukou" value="9">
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
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="list.asp" method="post" name="frmTenpoList" target="fraTenpoList">
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="hidKensakuHoukou" value="9">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asCreateSearchHTML()
'************************************************************************
'*  関数名　　: Sub asCreateSearchHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索条件設定画面HTML文を作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/21 Rev 6.2.23 新規作成 by Abe
'************************************************************************
	Dim aglngCnt_i
	Dim xSql
	Dim xChecked()

	' 地区セレクトボックス用データを取得
	xSql = " select 地区CD, 地区名称 from M_地区 "
	xSql = xSql & " where 企業CD = " & Session("wk_ComCd")
	xSql = xSql & " order by 地区CD "

	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xSql,aglngTotalData,agstrTblData,True)
	Select Case agstrResultFlg
		Case SQL_NG
			Call asErrorHTML
			Exit Sub
		Case SQL_DATA_NONE, SQL_DATA_DEL
			Call asNullHTML
			Exit Sub
	End Select
%>
<body><center>
	<form action="list.asp" method="post" name="frmTenpoList" target="fraTenpoList">
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
	<table width="240px" height="20px" align="center" border="1" cellspacing="1" cellpadding="2"
		bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
		bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
			<td align="center"><font color="white">検索条件</font></td>
		</tr>
	</table>

	<table width="240px" height="20px" border="1" cellspacing="1" cellpadding="2"
		bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
				<font color="white">表示件数</font>
			</td>
			<td nowrap width="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px">
<%			For aglngCnt_i=5 to 25 step 5
				If aglngCnt_i=cint(agintHyoujiKensu) Then %>
					<option value="<%=aglngCnt_i%>" selected><%=aglngCnt_i%></option>
<%				Else %>
					<option value="<%=aglngCnt_i%>"><%=aglngCnt_i%></option>
<%				End If
			Next %>
				</select>件</td>
		</tr>
		<tr>
			<td nowrap width="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" ><font color="white">地区名称</font></td>
			<td nowrap align="center" width="140px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
				<select size="10" id="TikuCodeList" name="selTikuList" style="WIDTH:160px" align="center" multiple>
<%					Call csMakeList(agstrTblData,0,1,"NOSELECT",True,aglngTotalData) %>
				</select>
			</td>
		</tr>

		<tr>
			<td nowrap width=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>店舗コード</font>
			</td>
			<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 65px" maxlength="4" style="text-align:right">
			</td>
		</tr>
		<tr>
			<td nowrap width=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>店舗名称</font>
			</td>
			<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
			</td>
		</tr>
		<tr>
			<td nowrap width=65px bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color=white>表示条件</font>
			</td>
<%			Redim xChecked(3)
			xChecked(agintHyojiJyotai) = "checked"
%>
			<td nowrap width="160px" bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="radio" name="rdoHyoji" value="0" <%= xChecked(0) %>>地区/店舗<br>
				<input type="radio" name="rdoHyoji" value="1" <%= xChecked(1) %>>地区<br>
				<input type="radio" name="rdoHyoji" value="2" <%= xChecked(2) %>>店舗
			</td>
		</tr>
	</table>
	<p>
		<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
		 onclick=" if (afChkFromTo()){asSetCookie(frmTenpoList.selHyoujiKensuList.value);
		 	frmTenpoList.hidKensakuHoukou.value=0;frmTenpoList.submit();}" id="button1" name="btnSearch">
		<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
	</form>
</center></body>
</html>
<%
End Sub
%>
