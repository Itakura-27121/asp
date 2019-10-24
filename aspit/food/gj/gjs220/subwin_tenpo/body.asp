<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../../common/ss_subwin.css">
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
	dim apintTenpo_From		'検索条件(店舗FROM)
	dim apintTenpo_To		'検索条件(店舗TO)
	dim apstrTenpo_Nm		'検索条件(店舗名称)
	dim apstrSQL			'SQL文格納変数

	if Request("txtFrom")="" then
		apintTenpo_From = 0
	else
		apintTenpo_From = cint(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintTenpo_To = 9999
	else
		apintTenpo_To = cint(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrTenpo_Nm = ""
	else
		apstrTenpo_Nm = Request("txtKana")
	end if
	
	
	'SQL文
	apstrSQL = "select M_店舗.店舗CD,店舗名称,"
	apstrSQL = apstrSQL & " right('0000000' + convert(varchar,M_店舗.企業CD),8)"
	apstrSQL = apstrSQL & " + right('000' + convert(varchar,M_店舗.店舗CD),4)"
	apstrSQL = apstrSQL & " + right('00' + convert(varchar,IsNull(M_仕入先営業所設定.営業所CD,0)),3)"
	apstrSQL = apstrSQL & " from M_店舗"
	apstrSQL = apstrSQL & " Inner join (Select * from M_店舗仕入先選択 where 仕入先CD=" & Session("WK_ComCd") & ") M_店舗仕入先選択"
	apstrSQL = apstrSQL & "    On M_店舗.企業CD=M_店舗仕入先選択.企業CD"
	apstrSQL = apstrSQL & "   And M_店舗.店舗CD=M_店舗仕入先選択.店舗CD"
	apstrSQL = apstrSQL & " Left join (Select * from M_仕入先営業所設定 where 仕入先CD=" & Session("WK_ComCd") & ") M_仕入先営業所設定"
	apstrSQL = apstrSQL & "   On M_店舗仕入先選択.企業CD=M_仕入先営業所設定.企業CD"
	apstrSQL = apstrSQL & "  And M_店舗仕入先選択.店舗CD=M_仕入先営業所設定.店舗CD"
	apstrSQL = apstrSQL & "  And M_店舗仕入先選択.仕入先CD=M_仕入先営業所設定.仕入先CD"
	apstrSQL = apstrSQL & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSQL = apstrSQL & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	
	apstrSQL = apstrSQL & " WHERE (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSQL = apstrSQL & " ELSE '9999/99/99' END)>='" & format(Request.QueryString("apstrBaseDate"),"yyyy/mm/dd") & "'"

	if Request.QueryString("apstrKigyo") <> "NOSELECT" then
		apstrSQL = apstrSQL & " and M_店舗.企業CD = " & Request.QueryString("apstrKigyo")
	end if
	if Request.QueryString("apstrEigyo") <> "NOSELECT" then
		apstrSQL = apstrSQL & " and ISNULL(M_仕入先営業所設定.営業所CD,0) = " & Request.QueryString("apstrEigyo")
	end if
	apstrSQL = apstrSQL & " and  M_店舗.店舗CD >= " & apintTenpo_From & " and M_店舗.店舗CD <= " & apintTenpo_To
	if apstrTenpo_Nm <> "" then
		apstrSQL = apstrSQL & " and 店舗名称 like '%" & apstrTenpo_Nm & "%'"
	end if
	apstrSQL = apstrSQL & " order by M_店舗.企業CD,M_店舗.店舗CD"	

	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agintResultFlg = cfMkSearchTbl(apstrSQL,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),agintRcdNum,agintTotalData,agvalTblData,true)

	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'DBエラー時の処理
		call asErrorHTML
		call csOutputLogTxt(err.number, "asEditTable(body.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gjs220")			
	case else
	'HTML文作成
		call asEditHTML
	end select
End Sub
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
		Call asKekkaTbl

		Call asEditBack
		%>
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
		Call asKekkaTbl
		Call asEditBack
		Call asEditNext
		%>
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
		Call asKekkaTbl
		Call asEditNext
		%>
		</body>
		</html>
		<%
	end select %>

<script language="JavaScript">
<!--
function fncSetValue(iTenpoCd,iTenpoNm){
	var intTenpoCd		//店舗コード
	var strTenpoNm		//店舗名称
	var blnMutchFlg		//マッチフラグ
	var intIdx			//繰り返し処理用添え字
		
	blnMutchFlg = false;
	intTenpoCd = iTenpoCd;
	strTenpoNm = iTenpoNm;
		
<%
	'選択店舗コードと等しい店舗コードをリストボックスの範囲より検索し
	'一致した行を選択行とする
%>	
	
	for (intIdx=0; intIdx<parent.opener.document.<%= Request.QueryString("selTenpo") %>.length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if (intTenpoCd == parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].value) {
			parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].selected = true
			blnMutchFlg = true
			break
		} 	
	}

<%
	'もしリストボックスに無いときは最終行に追加し、
	'一致した行を選択行とする
%>				
	if (blnMutchFlg == false){
		parent.opener.document.<%= Request.QueryString("selTenpo") %>.length = intIdx + 1;
	    parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].value = intTenpoCd;
	    parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].text = strTenpoNm;
		parent.opener.document.<%= Request.QueryString("selTenpo") %>[intIdx].selected = true
	}
	//parent.opener.document.<%= Request.QueryString("selTenpo") %>.focus();
	//parent.close();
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
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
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
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<td width="55px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">コード</font></td>
	<td width="200px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
	</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--店舗CD-->
			<td width="55px" align="right"><a href="JavaScript:fncSetValue('<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>')"><% = agvalTblData(0,apintIndex) %></a></td>
			<!--店舗名称-->
			<td width="200px"><a href="JavaScript:fncSetValue('<%= agvalTblData(2,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>')"><% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></td>
		</tr>
		<%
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
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/18 Ver 001 版数を001とする  by Yama。
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">データベースエラー(管理者に問い合わせてください)</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asEditBack()
%>
		<form action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&amp;apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&amp;apstrEigyo=<%=Request.QueryString("apstrEigyo")%>&amp;apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		</form>
<%
End Sub
%>

<%
Sub asEditNext()
%>
		<form action="body.asp?selTenpo=<%=Request.QueryString("selTenpo")%>&amp;apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&amp;apstrEigyo=<%=Request.QueryString("apstrEigyo")%>&amp;apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		</form>
<%
End Sub
%>
