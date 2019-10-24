<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : poplist.asp
'*  版数　　　　　: 001
'*  機能概要　　　: マスタの一覧を作成
'*  備考　　　　　:
'*  更新履歴　	  : 2004/12/27 Ver 001 版数を001とする  by 元野
'*  更新履歴　　　: 2009/04/21 Rev 9.4.21 メーカー請求、複合請求対応 by 片平
'*　更新履歴　　　: 2010/11/02 Rev 10.11.2 ユーザー項目変更申請対応　by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_StyleSheet %>">
</head>
<%
	Dim agintpopPhase
	Dim agintKigyoCD
	Dim agintrdoKbn
	
	agintpopPhase = Request("hidPopPhase")		'フェイズ設定				
	agintKigyoCD = Request("hidKigyoCd")							
	agintrdoKbn = Request("hidrdoKbn")

%>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
	call csSetCookie
	
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt			'カウンタ
	Dim agintHyoujiKensu	'表示件数
	Dim agstrKigyoData(4)
	
	'メイン
	call asMain

Sub asMain()

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if

'' del-sta 2006/01/30 by Abe
''	' 企業/仕入先名称を取得
''	If CLng(agintpopPhase) > 2 Then
''		Call afGetKigyoName
''	End If
'' del-end 2006/01/30 by Abe

	agintHyoujiKensu=15
%>
	<body>
		<center>
		<form action="poplist.asp" method="post" name="frmPop" target="fraPopList">
			<input type="hidden" name="hidKigyoCd" value="<%=agintKigyoCD%>">
			<input type="hidden" name="hidPopPhase" value="<%=agintpopPhase%>">
			<input type="hidden" name="hidrdoKbn" value="<%=agintrdoKbn%>">
			<input type="hidden" name="hidKensakuHoukou" value="0">
			<input type="hidden" name="hidRcdNumber" value="0">
		</form></center>
	</body>
	</html>
<%
	
	select case agintpopPhase
	case 0		'SQL文(企業-店舗Ver)
		xStr = " SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称,"
'chg sta Rev 10.11.2
		xStr = xStr & " CASE WHEN 企業設定.企業件数 Is Not Null"
		xStr = xStr & " THEN CASE WHEN 申請.反映済ﾌﾗｸﾞ = 0 THEN '申請' ELSE '有' END"
		xStr = xStr & " ELSE '　' END"
'		xStr = xStr & " Case WHEN 企業設定.企業件数 is null THEN '　' ELSE '有' END"
'chg end Rev 10.11.2
		xStr = xStr & " FROM M_店舗"
		xStr = xStr & " LEFT JOIN D_請求個別 ON M_店舗.企業CD = D_請求個別.企業CD"
		xStr = xStr & " AND M_店舗.店舗CD = D_請求個別.店舗CD"
'2009/04/21:ADD-start by katahira
		xStr = xStr & " AND D_請求個別.企業区分 = 3" 
'2009/04/21:ADD-end by katahira
		xStr = xStr & " LEFT JOIN (SELECT COUNT(企業CD) AS 企業件数,企業CD,店舗CD"
		xStr = xStr & " FROM D_請求個別"
		xStr = xStr & " GROUP BY 企業CD,店舗CD) 企業設定"
		xStr = xStr & " ON M_店舗.企業CD = 企業設定.企業CD"
		xStr = xStr & " AND M_店舗.店舗CD = 企業設定.店舗CD"
'add sta Rev 10.11.2
		xStr = xStr & " LEFT JOIN (SELECT 企業区分,企業CD,店舗CD,Min(反映済ﾌﾗｸﾞ) AS 反映済ﾌﾗｸﾞ"
		xStr = xStr &			 " FROM D_請求_申請 GROUP BY 企業区分,企業CD,店舗CD) 申請"
		xStr = xStr & " ON  申請.企業区分 = 3"
		xStr = xStr & " AND 申請.企業CD = M_店舗.企業CD"
		xStr = xStr & " AND 申請.店舗CD = M_店舗.店舗CD"
'add end Rev 10.11.2
		xStr = xStr & " WHERE M_店舗.企業CD =" & agintKigyoCD 
		xStr = xStr & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
	case 1		'SQL文(仕入先-営業所Ver)
'' del-sta 2006/01/18 by Abe
''		if not(Datachk(0)) then exit sub 	'企業設定されているかチェック
'' del-end 2006/01/18 by Abe
		xStr = " SELECT M_仕入先営業所.仕入先CD,M_仕入先営業所.営業所CD,M_仕入先営業所.営業所名称,"
'chg sta Rev 10.11.2
		xStr = xStr & " CASE WHEN 企業設定.企業件数 Is Not Null"
		xStr = xStr & " THEN CASE WHEN 申請.反映済ﾌﾗｸﾞ = 0 THEN '申請' ELSE '有' END"
		xStr = xStr & " ELSE '　' END"
'		xStr = xStr & " Case WHEN 企業設定.企業件数 is null THEN '　' ELSE '有' END "
'chg end Rev 10.11.2
		xStr = xStr & " FROM M_仕入先営業所"
		xStr = xStr & " LEFT JOIN D_請求個別 ON M_仕入先営業所.仕入先CD = D_請求個別.企業CD"
		xStr = xStr & " AND M_仕入先営業所.営業所CD = D_請求個別.店舗CD"
'2009/04/21:ADD-start by katahira
		xStr = xStr & " AND D_請求個別.企業区分 = 2" 
'2009/04/21:ADD-end by katahira		
		xStr = xStr & " LEFT JOIN (SELECT COUNT(企業CD) AS 企業件数,企業CD,店舗CD"
		xStr = xStr & " FROM D_請求個別"
		xStr = xStr & " GROUP BY 企業CD,店舗CD) 企業設定"
		xStr = xStr & " ON M_仕入先営業所.仕入先CD = 企業設定.企業CD"
		xStr = xStr & " AND M_仕入先営業所.営業所CD = 企業設定.店舗CD"
'add sta Rev 10.11.2
		xStr = xStr & " LEFT JOIN (SELECT 企業区分,企業CD,店舗CD,Min(反映済ﾌﾗｸﾞ) AS 反映済ﾌﾗｸﾞ"
		xStr = xStr &			 " FROM D_請求_申請 GROUP BY 企業区分,企業CD,店舗CD) 申請"
		xStr = xStr & " ON  申請.企業区分 = 2"
		xStr = xStr & " AND 申請.企業CD = M_仕入先営業所.仕入先CD"
		xStr = xStr & " AND 申請.店舗CD = M_仕入先営業所.営業所CD"
'add end Rev 10.11.2
		xStr = xStr & " WHERE M_仕入先営業所.仕入先CD =" & agintKigyoCD 
		xStr = xStr & " ORDER BY M_仕入先営業所.仕入先CD,M_仕入先営業所.営業所CD" 
	case 2		'SQL文(仕入先-企業Ver)
'' del-sta 2006/01/18 by Abe
''		if not(Datachk(1)) then exit sub 	'営業所設定されているかチェック
'' del-end 2006/01/18 by Abe
		xStr = " SELECT M_企業選択.仕入先CD,M_企業選択.企業CD,M_企業.企業名称,"
		xStr = xStr & " Case WHEN 企業設定.企業件数 is null THEN '　' ELSE '有' END "
		xStr = xStr & " FROM M_企業選択"
		xStr = xStr & " LEFT JOIN(SELECT COUNT(企業区分) AS 企業件数,企業CD,業者企業CD" 
		xStr = xStr & " FROM D_請求個別" 
		xStr = xStr & " WHERE 企業CD =" & agintKigyoCD
		xStr = xStr & " AND D_請求個別.企業区分 = 2" 
		xStr = xStr & " AND D_請求個別.設定区分 = 1" 
		xStr = xStr & " GROUP BY 企業CD,業者企業CD) 企業設定" 
		xStr = xStr & " ON M_企業選択.仕入先CD = 企業設定.企業CD" 
		xStr = xStr & " AND M_企業選択.企業CD = 企業設定.業者企業CD" 
		xStr = xStr & " LEFT JOIN M_企業 ON M_企業.企業CD = M_企業選択.企業CD" 
		xStr = xStr & " LEFT JOIN M_仕入先 ON M_企業選択.仕入先CD = M_仕入先.仕入先CD"
		xStr = xStr & " WHERE M_企業選択.仕入先CD =" & agintKigyoCD 
		xStr = xStr & " ORDER BY M_企業選択.仕入先CD,M_企業選択.企業CD" 
'' add-sta 2006/01/20 by Abe
	case 3
		xStr = "select M_店舗.企業CD, M_店舗.店舗CD, M_店舗.店舗名称 "
		xStr = xStr & ", case when 企業設定.企業件数 is null then '　' else '有' end "
		xStr = xStr & " from M_店舗 left join "
		xStr = xStr & " (select count(集約企業CD) as 企業件数, 企業CD, 店舗CD "
		xStr = xStr & " from D_請求集約 where 企業区分 = 3 "
		xStr = xStr & " group by 企業CD, 店舗CD) 企業設定 on "
		xStr = xStr & " M_店舗.企業CD = 企業設定.企業CD "
		xStr = xStr & " and M_店舗.店舗CD = 企業設定.店舗CD "
		xStr = xStr & " inner join D_請求個別 on "
		xStr = xStr & " M_店舗.企業CD = D_請求個別.企業CD "
		xStr = xStr & " and M_店舗.店舗CD = D_請求個別.店舗CD "
		xStr = xStr & " and D_請求個別.企業区分 = 3 and D_請求個別.請求書発行区分 = 1 "
		xStr = xStr & " where M_店舗.企業CD = " & agintKigyoCD
		xStr = xStr & " union select M_企業.企業CD, 0 as 店舗CD, M_企業.企業名称 "
		xStr = xStr & " , case when 企業設定.企業件数 is null then '　' else '有' end "
		xStr = xStr & "  from M_企業 left join "
		xStr = xStr & " (select count(集約企業CD) as 企業件数, 企業CD "
		xStr = xStr & " from D_請求集約 where 店舗CD = 0 and 企業区分 = 3 group by 企業CD) 企業設定 on "
		xStr = xStr & " M_企業.企業CD = 企業設定.企業CD "
		xStr = xStr & " where M_企業.企業CD = " & agintKigyoCD
		xStr = xStr & " order by M_店舗.企業CD, M_店舗.店舗CD "
	case 4
		xStr = "select M_仕入先営業所.仕入先CD, M_仕入先営業所.営業所CD, M_仕入先営業所.営業所名称 "
		xStr = xStr & " , case when 企業設定.企業件数 is null then '　' else '有' end "
		xStr = xStr & " from M_仕入先営業所 "
		xStr = xStr & " left join (select count(集約企業CD) as 企業件数, 企業CD, 店舗CD "
		xStr = xStr & " from D_請求集約 where 企業区分 = 2 "
		xStr = xStr & " group by 企業CD, 店舗CD) 企業設定 on "
		xStr = xStr & " M_仕入先営業所.仕入先CD = 企業設定.企業CD "
		xStr = xStr & " and M_仕入先営業所.営業所CD = 企業設定.店舗CD "
		xStr = xStr & " inner join D_請求個別 on "
		xStr = xStr & " M_仕入先営業所.仕入先CD = D_請求個別.企業CD "
		xStr = xStr & " and M_仕入先営業所.営業所CD = D_請求個別.店舗CD "
		xStr = xStr & " and D_請求個別.企業区分 = 2 and D_請求個別.請求書発行区分 = 1 "
		xStr = xStr & " where M_仕入先営業所.仕入先CD = " & agintKigyoCD
		xStr = xStr & " union select M_仕入先.仕入先CD, 0 as 営業所CD, M_仕入先.仕入先名称 "
		xStr = xStr & " , case when 企業設定.企業件数 is null then '　' else '有' end "
		xStr = xStr & "  from M_仕入先 left join "
		xStr = xStr & " (select count(集約企業CD) as 企業件数, 企業CD "
		xStr = xStr & " from D_請求集約 where 店舗CD = 0 and 企業区分 = 2 group by 企業CD) 企業設定 on "
		xStr = xStr & " M_仕入先.仕入先CD = 企業設定.企業CD "
		xStr = xStr & " where M_仕入先.仕入先CD = " & agintKigyoCD
		xStr = xStr & " order by M_仕入先営業所.仕入先CD, M_仕入先営業所.営業所CD "
'' add-end 2006/01/20 by Abe
	end select

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(1)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDisplayMsg(2)
	case SQL_NG
	'エラー時の処理
		call asDisplayMsg(99)
	case else
	'HTML文作成
		If CLng(agintpopPhase) > 2 Then
			' 企業/仕入先単位での設定であるならば
			If CLng(agstrTblData(1, 0)) = 0 Then
				' この設定を保存
				agstrKigyoData(0) = agstrTblData(0, 0)
				agstrKigyoData(1) = agstrTblData(1, 0)
				agstrKigyoData(2) = agstrTblData(2, 0)
				agstrKigyoData(3) = agstrTblData(3, 0)
			End If
		End If
		call asEdithtml
	end select
	
end sub
%>

<%
Function afGetKigyoName()
'************************************************************************
'*  ファイル名　  : Function afGetKigyoName
'*  版数　　　　　: 001
'*  機能概要　　　: 処理対象企業/仕入先名称を取得
'*  備考　　　　　:
'*  更新履歴      : 2006/01/23 Rev 5.1.20 新規作成 by 安倍
'************************************************************************
	Dim xSql
	Dim xResult

	afGetKigyoName = False

	Select Case agintpopPhase
		Case 3
			' 企業名を取得
			xSql = "select 企業名称 from M_企業 where 企業CD = " & agintKigyoCD
		Case 4
			' 仕入先名称を取得
			xSql = "select 仕入先名称 from M_仕入先 where 仕入先CD = " & agintKigyoCD
	End Select

	xResult = cfGetSearchData(xSql, agstrKigyoName, False)
	Select Case xResult
		Case SQL_NG, SQL_DATA_NONE
			asDisplayMsg(99)
	End Select

	afGetKigyoName = True
End Function
%>

<%
function Datachk(xKbn)

Dim xStrSql
Dim xMsg

	Datachk=false

	if xKbn = 0 then	'企業設定有無のﾁｪｯｸ
		xMsg=4
		xStrSql = " SELECT 企業CD FROM D_請求個別"
		xStrSql = xStrSql & " WHERE 企業CD =" & agintKigyoCD
		xStrSql = xStrSql & " AND 企業区分 = 2" 
		xStrSql = xStrSql & " AND 設定区分 = 1" 
	else		'営業所設定有無のﾁｪｯｸ
		xMsg=3
		xStrSql = " SELECT 企業CD FROM D_請求個別"
		xStrSql = xStrSql & " WHERE 企業CD =" & agintKigyoCD
		xStrSql = xStrSql & " AND D_請求個別.企業区分 = 2" 
		xStrSql = xStrSql & " AND D_請求個別.設定区分 = 2" 
	end if
		
	objRS.Open xStrSql,objConn
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end if
	
	if objRS.EOF then
	else
		call asDisplayMsg(xMsg)	
		exit function
	end if	
	objRS.close
	
	call cfCloseDatabase
	
	Datachk=true

end function
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名	 : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値	 : 無し
'*  備考		 :
'*  更新履歴	 : 2004/07/02 Ver 001 版数を001とする  by 山村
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
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmBeforedata.submit();"></td>
				<td NOWRAP align="center" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmNextdata.submit();"></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<form action="poplist.asp" method="post" name="frmBeforedata" target="_self">
		<input type="hidden" name="hidKigyoCd" value="<%=agintKigyoCD%>">
		<input type="hidden" name="hidPopPhase" value="<%=agintpopPhase%>">
		<input type="hidden" name="hidrdoKbn" value="<%=agintrdoKbn%>">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form>
	<!--次ボタン用フォーム-->
	<form action="poplist.asp" method="post" name="frmNextdata" target="_self">
		<input type="hidden" name="hidKigyoCd" value="<%=agintKigyoCD%>">
		<input type="hidden" name="hidPopPhase" value="<%=agintpopPhase%>">
		<input type="hidden" name="hidrdoKbn" value="<%=agintrdoKbn%>">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form>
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
'*  更新履歴	 : 2004/07/02 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xHrefS
Dim xHrefE
	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
		<tr ALIGN="center" height="15px">
			<td NOWRAP bgcolor="<% = GD_TABLE_TITLE %>">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngTotalData %></strong></font>
				<font color="white">
				件（<% = aglngRcdNum/CInt(agintHyoujiKensu)+1%> / <%= (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ)</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
		<tr height="15px">
			<td width="40px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td width="165px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">名称</font></td>
			<td width="35px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">設定</font></td></tr>
<!-- add-sta 2006/01/30 by Abe -->
<%	If CLng(agintpopPhase) > 2 Then %>
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<!-- 企業/仕入先名称 -->
			<td align="left" colspan="2">
				<a href="javascript:frmMeisai.hidTenpoCd.value='0';frmMeisai.submit();"><%=agstrKigyoData(2)%></a>
			</td>
			<!-- 設定 -->
			<td align="center"><%=agstrKigyoData(3)%></td>
		</tr>
<%		aglngCnt = 1 %>
<%	Else %>
<%		aglngCnt = 0 %>
<%	End If %>
<!-- add-end 2006/01/30 by Abe -->
		<% Do until aglngCnt > ubound(agstrTblData,2) %>
		<%
				xHrefS="<a href=""javascript:frmMeisai.hidTenpoCd.value='" & agstrTblData(1,aglngCnt) & "';frmMeisai.submit();"">"
				xHrefE="</a>"
		%>
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<!--店舗CD-->
			<td align="right"><%=xHrefS%><% = agstrTblData(1,aglngCnt) %><%=xHrefE%></td>
			<!--店舗名称-->
			<td align="Left"><%=xHrefS%><% = agstrTblData(2,aglngCnt) %><%=xHrefE%></td>
			<!--設定-->
<!--chg sta Rev 10.11.2-->
		<%If agstrTblData(3,aglngCnt) = "申請" Then%>
			<td align="center"><font color="red"><% = agstrTblData(3,aglngCnt) %></font></td>
		<%Else%>
			<td align="center"><% = agstrTblData(3,aglngCnt) %></td>
		<%End If%>
<!--chg end Rev 10.11.2-->
		</tr>
		<%
				aglngCnt = aglngCnt + 1
			Loop
		%>
<!-- chg-sta 2006/01/20 by Abe -->
<%		If CLng(agintpopPhase) < 3 Then %>
		<form action="popmeisai.asp" method="POST" name="frmMeisai" target="fraPopMeisai" onsubmit="return false">
<%		Else	%>
		<form action="pop_sel_meisai.asp" method="POST" name="frmMeisai" target="fraPopMeisai" onsubmit="return false">
<%		End If %>
<!-- chg-end 2006/01/20 by Abe -->
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidpopPhase" value="<%=agintpopPhase%>">
			<input type="hidden" name="hidrdoKbn" value="<%=agintrdoKbn%>">
			<input type="hidden" name="hidTenpoCd">
			<input type="hidden" name="hidKigyoCd" value="<%=agintKigyoCD%>"></form>
		<form action="poplist.asp" method="POST" name="frmList" target="_self" onsubmit="return false"></form>
	</table>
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
'*  更新履歴　: 2004/12/16 Ver 001 版数を001とする  by Motono
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 3
		apstrMsg = "既に営業所設定されています。"
	case 4
		apstrMsg = "既に企業設定されています。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	

%>
<body>
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
		<form action="poplist.asp" method="post" name="frmMeisai" target="fraPopList">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
</body>
</html>
<%
	
end sub
%>

