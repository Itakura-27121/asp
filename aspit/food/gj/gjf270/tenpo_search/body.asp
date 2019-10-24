<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp" -->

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
	dim apintTenpo_From		'検索条件(店舗FROM)
	dim apintTenpo_To		'検索条件(店舗TO)
	dim apstrTenpo_Nm		'検索条件(店舗名称)
	dim apstrSQL			'SQL文格納変数

	apintTenpo_From = Request("txtFrom")
	apintTenpo_To = Request("txtTo")
	apstrTenpo_Nm = Request("txtKana")
	
	'SELECT
	apstrSQL = " SELECT DISTINCT"
'	apstrSQL = apstrSQL & " str(M_店舗.FC区分,1) + replace(str(M_店舗.店舗CD,4),' ',0)"
	apstrSQL = apstrSQL & " M_店舗仕入先選択.店舗CD"
	apstrSQL = apstrSQL & ",M_店舗.店舗名称"
	apstrSQL = apstrSQL & ",M_店舗仕入先選択.店舗CD"
	'FROM
	apstrSQL = apstrSQL & " FROM (SELECT * FROM M_店舗仕入先選択"
	apstrSQL = apstrSQL &       " WHERE 企業CD=" & Request("selKigyo") 
	if apintTenpo_From <>"" then
		apstrSQL = apstrSQL & " AND M_店舗仕入先選択.店舗CD>=" & apintTenpo_From
	end if
	if apintTenpo_To <>"" then
		apstrSQL = apstrSQL & " AND M_店舗仕入先選択.店舗CD<=" & apintTenpo_To
	end if
	apstrSQL = apstrSQL & " AND M_店舗仕入先選択.仕入先CD = " & Session("WK_ComCD")
	apstrSQL = apstrSQL & ") M_店舗仕入先選択" 
	
	'JOIN
	apstrSQL = apstrSQL & " LEFT JOIN M_仕入先営業所設定"
	apstrSQL = apstrSQL &   " ON M_店舗仕入先選択.企業CD = M_仕入先営業所設定.企業CD"
	apstrSQL = apstrSQL &  " AND M_店舗仕入先選択.店舗CD = M_仕入先営業所設定.店舗CD"
	apstrSQL = apstrSQL &  " AND M_店舗仕入先選択.仕入先CD = M_仕入先営業所設定.仕入先CD"
	'JOIN
	apstrSQL = apstrSQL & " INNER JOIN M_店舗"
	apstrSQL = apstrSQL &   " ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
	apstrSQL = apstrSQL &  " AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"

	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_店舗詳細"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
	apstrSQL = apstrSQL & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"

	apstrSQL = apstrSQL & "  LEFT JOIN"
	apstrSQL = apstrSQL & "       M_企業修正"
	apstrSQL = apstrSQL & "    ON M_店舗.企業CD = M_企業修正.企業CD"
	'WHERE
	apstrSQL = apstrSQL & " WHERE M_店舗仕入先選択.企業CD = " & Request("selKigyo") 
	apstrSQL = apstrSQL &   " AND M_店舗仕入先選択.仕入先CD = " & Session("WK_ComCD")
	apstrSQL = apstrSQL & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSQL = apstrSQL & "             THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.aspitデータ終了日付), 111) "
	apstrSQL = apstrSQL & "             ELSE '9999/99/99' END"
	apstrSQL = apstrSQL & "       ) >= '" & Format(Now(), "yyyy/mm/dd") & "'"
	if apstrTenpo_Nm <> "" then
		apstrSQL = apstrSQL & " and 店舗名称 like '%" & apstrTenpo_Nm & "%'"
	end if
	If CLng(Request("selEigyousho")) = 0 Then
'	If CLng(Session("Wk_BrcCd")) = 0 Then
		apstrSQL = apstrSQL & "	AND M_仕入先営業所設定.営業所CD IS NULL"
	Else
		apstrSQL = apstrSQL & " AND M_仕入先営業所設定.営業所CD = " & Request("selEigyousho")
	End If
	apstrSQL = apstrSQL & " ORDER BY M_店舗仕入先選択.店舗CD"
		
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
		call csOutputLogTxt(err.number, "asGetData(hedder.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gjf270_subtenpo")
		call asErrorHTML		
	case else
	'HTML文作成
		call asEditHTML
	end select
End Sub
%>

<%
Function afGetMasterBaseDate()
'************************************************************************
'*  関数名　　: Function afGetMasterBaseDate()
'*  機能概要　: 基点日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　:  版数を001とする by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xData()
Dim xSysDate
Dim xMonth
Dim xStart
Dim xEnd

	afGetMasterBaseDate = False
	
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & Session("wk_ComCD")
	Select Case cfMkArraySearchData(xSql,xCnt,xData,true)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMasterBaseDate(hedder_main.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			Call asErrorHTML
			Exit Function
	End Select

	'システム日付取得(yyyy/mm/dd)
	xSysDate = Left(cfSetDatetime(),10)

	Call csGetGetudo(xSysDate,xData(0,0),xData(1,0),xMonth)	'月度取得
	Call csGetGetudoDate(xMonth,xData(0,0),xData(1,0),xStart,xEnd) '月度開始日取得

	afGetMasterBaseDate = xStart

End Function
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
'*  　　　　　: 2007/07/12 Rev 7.7.12 版数を002とする  by 田村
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
		<form action="body.asp?selTenpo=<%=Request("selTenpo")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="selKigyo" value="<% = Request("selKigyo") %>">
		<input type="hidden" name="selEigyousho" value="<% = Request("selEigyousho") %>">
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
		<form action="body.asp?selTenpo=<%=Request("selTenpo")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="selKigyo" value="<% = Request("selKigyo") %>">
		<input type="hidden" name="selEigyousho" value="<% = Request("selEigyousho") %>">
		</form>
		<!--次ボタン用フォーム-->
		<form action="body.asp?selTenpo=<%=Request("selTenpo")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="selKigyo" value="<% = Request("selKigyo") %>">
		<input type="hidden" name="selEigyousho" value="<% = Request("selEigyousho") %>">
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
		<form action="body.asp?selTenpo=<%=Request("selTenpo")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
		<input type="hidden" name="selKigyo" value="<% = Request("selKigyo") %>">
		<input type="hidden" name="selEigyousho" value="<% = Request("selEigyousho") %>">
		</form>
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
	for (intIdx=0; intIdx<parent.opener.document.getElementById("<%= Request("selTenpo") %>").length ;intIdx++){
		//選択CDが引数である場合その行を選択状態とする。
		if (intTenpoCd == parent.opener.document.getElementById("<%= Request("selTenpo") %>").options[intIdx].value.substring(0,5)) {
			parent.opener.document.getElementById("<%= Request("selTenpo") %>").selectedIndex = intIdx;
			parent.opener.document.getElementById("<%= Request("selTenpo") %>").selected = true;
            parent.opener.document.getElementById("<%= Request("selTenpo") %>").click();

			//IE6だと店EselectU未選択になってしまぁE?E
			parent.opener.document.getElementById("<%= Request("selTenpo") %>").selectedIndex = intIdx;
			parent.opener.document.getElementById("<%= Request("selTenpo") %>").selected = true;

			blnMutchFlg = true;
			break;
		}
	}

<%
	'もしリストボックスに無いときは最終行に追加し、
	'一致した行を選択行とする
%>				
	parent.opener.document.getElementById("btnTenpoSearch").focus();
	parent.opener.document.getElementById("<%= Request("selTenpo") %>").focus();
	parent.close();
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
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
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
	<table WIDTH="100%" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
	<td width="50px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">コード</font></td>
	<td  height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
	</tr>
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			<!--店舗CD-->
			<td width="50px" align="right">
			<a href="javascript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>');"><% = clng(right(agvalTblData(0,apintIndex),4)) %></a></td>
			<!--店舗名称-->
			<td >
			<a href="javascript:fncSetValue('<%= agvalTblData(0,apintIndex) %>','<%= agvalTblData(1,apintIndex) %>');"><% = cfSetSpace(agvalTblData(1,apintIndex)) %></a></td>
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
	<strong><font color="red">処理がタイムアウトになりました<BR>時間をおいて再度実行してください</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>
