<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  改修時の変更ファイル検出用
'*
'*  更新履歴    : Rev 21.10.20 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title></title>
<link rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">
</head>

<%
	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintTotalData		'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agintIndex			'カウンタ

	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>

<%
Sub asEditDefault()
%>
	<body>
	</body>
	</html>
<%
End Sub
%>
<%
Sub asEditTable()
	dim apintSyokuzai_From		'検索条件(食材CDFROM)
	dim apintSyokuzai_To		'検索条件(食材CDTO)
	dim apstrSyokuzai_Nm		'検索条件(食材名称)
	dim apstrSQL				'SQL文格納変数
	Dim agintIndx				'ループカウンタ
	Dim apintProcID				'プログラムID

	if Request("txtFrom")="" then
		apintSyokuzai_From = ""
	else
		apintSyokuzai_From = Request("txtFrom")
	end if

'	if Request("txtTo")="" then
'		apintSyokuzai_To = ""
'	else
'		apintSyokuzai_To = Request("txtTo")
'	end if
	
'	if Request("txtKana")="" then
'		apstrSyokuzai_Nm = ""
'	else
'		apstrSyokuzai_Nm = Request("txtKana")
'	end if
	
	apintProcID = trim(Request("apintProcID"))

	'**************************************************
	'	変更
	'		業者食材部分全部を抽出し、
	'		表示するように変更(SUBMITしない。)
	'**************************************************	

	if (apintProcID = "GMF220") or (apintProcID = "GMF480") then

		apstrSQL = " SELECT" & _
				   " M_業者企業食材.業者食材CD" & _
				   ",M_業者企業食材.業者食材名称" & _
				   ",M_業者企業食材.新単価開始日" & _
				   ",M_業者企業食材.業者新単価開始日" & _
				   ",M_業者企業食材.本部旧売価" & _
				   ",M_業者企業食材.業者本部旧売価" & _
				   ",M_業者企業食材.本部新売価" & _
				   ",M_業者企業食材.業者本部新売価" & _
				   ",M_業者企業食材.店舗旧売価" & _
				   ",M_業者企業食材.業者店舗旧売価" & _
				   ",M_業者企業食材.店舗新売価" & _
				   ",M_業者企業食材.業者店舗新売価" & _
				   ",M_業者企業食材.前回新単価開始日" & _
				   ",M_業者企業食材.業者前回新単価開始日" & _
				   ",M_業者企業食材.前回本部旧売価" & _
				   ",M_業者企業食材.業者前回本部旧売価" & _
				   ",M_業者企業食材.前回本部新売価" & _
				   ",M_業者企業食材.業者前回本部新売価" & _
				   ",M_業者企業食材.前回店舗旧売価" & _
				   ",M_業者企業食材.業者前回店舗旧売価" & _
				   ",M_業者企業食材.前回店舗新売価" & _
				   ",M_業者企業食材.業者前回店舗新売価"
	
	else
	
		apstrSQL = " SELECT" & _
				   " M_業者企業食材.業者食材CD" & _
				   ",M_業者企業食材.業者食材名称" & _
				   ",M_業者企業食材.業者新単価開始日" & _
				   ",M_業者企業食材.業者新単価開始日" & _
				   ",M_業者企業食材.業者本部旧売価" & _
				   ",M_業者企業食材.業者本部旧売価" & _
				   ",M_業者企業食材.業者本部新売価" & _
				   ",M_業者企業食材.業者本部新売価" & _
				   ",M_業者企業食材.業者店舗旧売価" & _
				   ",M_業者企業食材.業者店舗旧売価" & _
				   ",M_業者企業食材.業者店舗新売価" & _
				   ",M_業者企業食材.業者店舗新売価" & _
				   ",M_業者企業食材.業者前回新単価開始日" & _
				   ",M_業者企業食材.業者前回新単価開始日" & _
				   ",M_業者企業食材.業者前回本部旧売価" & _
				   ",M_業者企業食材.業者前回本部旧売価" & _
				   ",M_業者企業食材.業者前回本部新売価" & _
				   ",M_業者企業食材.業者前回本部新売価" & _
				   ",M_業者企業食材.業者前回店舗旧売価" & _
				   ",M_業者企業食材.業者前回店舗旧売価" & _
				   ",M_業者企業食材.業者前回店舗新売価" & _
				   ",M_業者企業食材.業者前回店舗新売価"

	end if

	apstrSQL = apstrSQL & _
				   ",M_業者企業食材.業者単価単位" & _
				   ",M_業者企業食材.業者発注単位" & _
				   ",M_業者企業食材.業者発注入数" & _
				   ",M_業者企業食材.業者消費税区分" & _
				   ",VM_企業仕入先.仕入先略称" & _
				   ",M_業者企業食材.食材ID" & _
				   ",M_業者企業食材.諸口区分" & _ 
				   ",M_業者企業食材.相場品区分" & _
				   ",VM_企業仕入先.相場品使用区分" & _
				   ",M_業者企業食材.業者相場品区分" 

'*** Rev START 2002/03/14 業者＊＊対応 By J.Yamaguchi ***
	apstrSQL = apstrSQL & _
				   ",M_業者企業食材.単価単位" & _
				   ",M_業者企業食材.発注単位" & _
				   ",M_業者企業食材.発注入数" & _
				   ",M_業者企業食材.消費税区分" & _
				   ",M_業者企業食材.企業食材名称" & _
				   ",M_業者企業食材.企業食材ｶﾅ名称" & _
				   ",M_大分類.大分類名称" & _
				   ",M_業者企業食材.大分類CD" & _
				   ",M_中分類.中分類名称" & _
				   ",M_業者企業食材.中分類CD"

'*** Rev END ***


'		apstrSQL = " SELECT" & _
'				   " M_業者企業食材.業者食材CD" & _
'				   ",M_業者企業食材.業者食材名称" & _
'				   ",M_業者企業食材.新単価開始日" & _
'				   ",M_業者企業食材.業者新単価開始日" & _
'				   ",M_業者企業食材.本部旧売価" & _
'				   ",M_業者企業食材.業者本部旧売価" & _
'				   ",M_業者企業食材.本部新売価" & _
'				   ",M_業者企業食材.業者本部新売価" & _
'				   ",M_業者企業食材.店舗旧売価" & _
'				   ",M_業者企業食材.業者店舗旧売価" & _
'				   ",M_業者企業食材.店舗新売価" & _
'				   ",M_業者企業食材.業者店舗新売価" & _
'				   ",M_業者企業食材.前回新単価開始日" & _
'				   ",M_業者企業食材.業者前回新単価開始日" & _
'				   ",M_業者企業食材.前回本部旧売価" & _
'				   ",M_業者企業食材.業者前回本部旧売価" & _
'				   ",M_業者企業食材.前回本部新売価" & _
'				   ",M_業者企業食材.業者前回本部新売価" & _
'				   ",M_業者企業食材.前回店舗旧売価" & _
'				   ",M_業者企業食材.業者前回店舗旧売価" & _
'				   ",M_業者企業食材.前回店舗新売価" & _
'				   ",M_業者企業食材.業者前回店舗新売価" & _
'				   ",M_業者企業食材.単価単位" & _
'				   ",M_業者企業食材.発注単位" & _
'				   ",M_業者企業食材.発注入数" & _
'				   ",M_業者企業食材.消費税区分" & _
'				   ",VM_企業仕入先.仕入先略称" & _
'				   ",M_業者企業食材.食材ID"

	apstrSQL = apstrSQL & _
			   " FROM M_業者企業食材 INNER JOIN VM_企業仕入先 ON" & _
			   " (M_業者企業食材.業者CD = VM_企業仕入先.仕入先CD) AND" & _
			   " (M_業者企業食材.企業CD = VM_企業仕入先.企業CD)" & _
			   " LEFT JOIN M_大分類 ON " & _
			   " M_業者企業食材.企業CD = M_大分類.企業CD " & _
			   " AND M_業者企業食材.大分類CD = M_大分類.大分類CD " & _
  			   " LEFT JOIN M_中分類 ON " & _
			   " M_業者企業食材.企業CD = M_中分類.企業CD " & _
			   " AND M_業者企業食材.大分類CD = M_中分類.大分類CD " & _
			   " AND M_業者企業食材.中分類CD = M_中分類.中分類CD "  & _
			   " WHERE (M_業者企業食材.企業CD=" & Session("wk_ComCD") & ") AND" & _
			   " (M_業者企業食材.業者CD=" & Request.QueryString("cgintSiireCd") & ") AND" & _
			   " (M_業者企業食材.企業食材CD = '" & apintSyokuzai_From & "')"
			   
'	if apintSyokuzai_To <> "" then		   
'		apstrSQL = apstrSQL & _		   
'			   " AND M_業者企業食材.業者食材CD <='" & apintSyokuzai_To & "')"
'	else			   
'		apstrSQL = apstrSQL & ")"
'	end if		   

'	if apstrSyokuzai_Nm <> "" then
'		apstrSQL = apstrSQL & " AND (M_業者企業食材.業者食材名称 LIKE '%" & apstrSyokuzai_Nm & "%')"
'	end if

	apstrSQL = apstrSQL & " ORDER BY M_業者企業食材.業者食材CD"

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)	
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asErrorHTML(SQL_DATA_DEL)	
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML(SQL_NG)	
	case else
		
		for agintIndx = 0 to ubound(agvalTblData,2)

			'******************************************************
			'	単価単位コード・発注単位コード・消費税区分を抽出する
			'******************************************************

			if afGetMeisyo(agvalTblData(22,agintIndx),agvalTblData(22,agintIndx))=false then exit sub
			if afGetMeisyo(agvalTblData(23,agintIndx),agvalTblData(23,agintIndx))=false then exit sub

			Select Case agvalTblData(25,agintIndx)
			Case "0"
				agvalTblData(25,agintIndx) = "外税"
			Case "1"
				agvalTblData(25,agintIndx) = "内税"
			Case "2"
				agvalTblData(25,agintIndx) = "非課税"
			End Select

		next	

		'HTML文作成
		call asEditHTML
	end select

End Sub
%>

<%
Function afGetMeisyo(aplngTanni,apstrKekka)
'************************************************************************
'*  関数名　　: afGetMeisyo
'*  版数　　　: 001
'*  機能概要　: 単価単位コード・発注単位コード・消費税区分を抽出する
'*  引数　　　: aplngTanni(IN,OUT):単位コード
'*  戻り値　　: aplngTanni→単位名称
'*  備考　　　:
'*  更新履歴　: 2001/03/02 Ver 001 版数を001とする  by 林田
'************************************************************************
	dim apstrSQL				'SQL文格納変数

	afGetMeisyo = false
	
		if (aplngTanni = "") or isnull(aplngTanni)=true then
			aplngTanni = 0
		end if

		apstrSQL = " SELECT 単位名称" & _
				   " FROM M_単位" & _
				   " WHERE 単位CD=" & aplngTanni
	
		if cfGetSearchData(apstrSQL,apstrKekka,true) <> SQL_SUCCESS then 
			apstrKekka = null
		end if
	
	afGetMeisyo = true

End function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
	'HTML作成
	%>
	<body>
	
	<% 
	'ページ判定処理
	select case agintResultFlg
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
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" disabled>
				</td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		</form>
		</body>
		</html>
		<%
	case BUTTON_BOTH
	'途中のページのときの処理
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--戻るボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		</form>
		<!--次ボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		</form>
		</body>
		</html>
		<%
	case BUTTON_NEXT
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="前のデータ" id="button1" name="button1" disabled>
				</td>
				<td NOWRAP align="center" height="27px" valign="top">
				<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
			</tr>
		</table>
		<%
		'検索結果データ表示
		call asKekkaTbl
		%>
		<!--次ボタン用フォーム-->
		<form action="body.asp?selSyokuzai=<%=Request.QueryString("selSyokuzai")%>&amp;cgintSiireCd=<%=Request.QueryString("cgintSiireCd")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="cgstrProc" value="<% = Request("cgstrProc") %>">		<!--INS	HAYASHIDA-->
		</form>
		</body>
		</html>
		<%
	end select %>
<script language="JavaScript">
<!--
function fncSetValue(apstrSyoCd,apstrSyoNm,
					apstrKKaishiD,apstrGKaishiD,
					apstrKKHonbuB,apstrGKHonbuB,
					apstrKSHonbuB,apstrGSHonbuB,
					apstrKKTenpoB,apstrGKTenpoB,
					apstrKSTenpoB,apstrGSTenpoB,
					apstrZKKaishiD,apstrZGKaishiD,
					apstrZKKHonbuB,apstrZGKHonbuB,
					apstrZKSHonbuB,apstrZGSHonbuB,
					apstrZKKTenpoB,apstrZGKTenpoB,
					apstrZKSTenpoB,apstrZGSTenpoB,
					apstrTanka,
					apstrHattyu,
					apstrIrisu,
					apstrSyohizei,
					apstrShiiresaki,
					aplngID,
					apstrSyokuti,
					apstrSoubahin,
					apstrGSoubahin,
					apstrKTanka,
					apstrKHattyu,
					apstrKIrisu,
					apstrKSyohizei,
					apstrKSyokuzaiNm,
					apstrKSyokuzaiKanaNm,
					apstrDaibunruiNm,
					aplngDaibunruiCd,
					apstrChubunruiNm,
					aplngChubunruiCd){
	parent.close();
	<%=Request("cgstrProc") %>
}
//-->
</script>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
Dim apintIndex

	%>
	<table WIDTH="300px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = agintTotalData %></strong></font>
		<font color="white">
		件（<% = agintRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (agintTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
		</font>
		</td>
	</tr>
	</table>

	<table WIDTH="300px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<td width="100px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">コード</font></td>
	<td width="200px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">業者食材名称</font></td>
	</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		'相場品使用区分=不可 相場品区分=相場品 諸口区分="" はリンクはずす
		'2001/12/13		miyagi
		if agvalTblData(30,apintIndex) = "0" and agvalTblData(29,apintIndex) = "2" and agvalTblData(28,apintIndex) = "0" then
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--食材CD-->
			<td width="100px" align="right">
				<font><%= agvalTblData(0,apintIndex) %></font></td>
			<!--食材名称-->
			<td width="200px">
				<font><%=cfSetSpace(agvalTblData(1,apintIndex)) %></font></td>
		</tr>
		<%	
		else
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--食材CD-->
			<td width="100px" align="right">
				<a href="JavaScript:
					fncSetValue('<%= agvalTblData(0,apintIndex) %>',
								'<%=cfSetSpace(agvalTblData(1,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(2,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(3,apintIndex)) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(4,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(5,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(6,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(7,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(8,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(9,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(10,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(11,apintIndex)),2,-1,0,0) %>',
								'<%=cfSetSpace(agvalTblData(12,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(13,apintIndex)) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(14,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(15,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(16,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(17,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(18,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(19,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(20,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(21,apintIndex)),2,-1,0,0) %>',
								'<%=cfSetSpace(agvalTblData(22,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(23,apintIndex)) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(24,apintIndex)),3,-1,0,0) %>',
								'<%=cfSetSpace(agvalTblData(25,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(26,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(27,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(28,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(29,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(31,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(32,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(33,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(34,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(35,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(36,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(37,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(38,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(39,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(40,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(41,apintIndex)) %>'
								)"><%= agvalTblData(0,apintIndex) %></a></td>
			<!--食材名称-->
			<td width="200px">
				<a href="JavaScript:
					fncSetValue('<%= agvalTblData(0,apintIndex) %>',
								'<%=cfSetSpace(agvalTblData(1,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(2,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(3,apintIndex)) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(4,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(5,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(6,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(7,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(8,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(9,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(10,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(11,apintIndex)),2,-1,0,0) %>',
								'<%=cfSetSpace(agvalTblData(12,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(13,apintIndex)) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(14,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(15,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(16,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(17,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(18,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(19,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(20,apintIndex)),2,-1,0,0) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(21,apintIndex)),2,-1,0,0) %>',
								'<%=cfSetSpace(agvalTblData(22,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(23,apintIndex)) %>',
								'<%=FormatNumber(cfSetZero(agvalTblData(24,apintIndex)),3,-1,0,0) %>',
								'<%=cfSetSpace(agvalTblData(25,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(26,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(27,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(28,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(29,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(31,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(32,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(33,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(34,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(35,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(36,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(37,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(38,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(39,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(40,apintIndex)) %>',
								'<%=cfSetSpace(agvalTblData(41,apintIndex)) %>'
								)"><%=cfSetSpace(agvalTblData(1,apintIndex)) %></a></td>
		</tr>
		<%
		end if
		apintIndex = apintIndex + 1
	Loop
	%>
	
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">検索データはありませんでした</font></strong>
	<p>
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
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">ユーザによりデータが削除されています。<br>
	検索をやり直してください。</font></strong>
	<p>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintError(IN):エラー
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************
	Dim apstrMsg

	'HTML作成
	Select Case apintError
	Case SQL_DATA_NONE
		apstrMsg="検索データはありませんでした"
	Case SQL_DATA_DEL
		apstrMsg="ユーザによりデータが削除されています。<br>検索をやり直してください。"
	Case SQL_NG
		apstrMsg="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
%>
	<body>
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
	</center>
	</body>
	</html>
<%
end sub
%>
