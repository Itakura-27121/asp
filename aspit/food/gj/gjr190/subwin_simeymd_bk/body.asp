<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp"-->
<%
'************************************************************************
'*	ファイル名	: body.asp
'*	機能概要	: 締日時検索画面の本体を表示
'*	備考		:
'*	更新履歴	: Rev 12.8.10 バックアップセンター対応 by 吉村
'************************************************************************
%>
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
	dim apstrSQL			'SQL文格納変数


	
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


dim xFromYMD
dim xToYMD

	if Request("subTaishoFrom_Year")="" then
		exit sub
	end if

	xFromYMD = request("subTaishoFrom_Year") & "/" & request("subTaishoFrom_Month") & "/" & request("subTaishoFrom_Day")
	xToYMD =  request("subTaishoTo_Year") & "/" & request("subTaishoTo_Month") & "/" & request("subTaishoTo_Day")
	
	xFromYMD = format(xFromYMD,"yyyy/mm/dd")
	xToYMD =  format(xToYMD,"yyyy/mm/dd")
	
	dim apintTenpo_From		'検索条件(店舗FROM)
	dim apintTenpo_To		'検索条件(店舗TO)
	dim apstrTenpo_Nm		'検索条件(店舗名称)

		'SQL文
		apstrSQL = "SELECT DISTINCT"
		apstrSQL = apstrSQL & " (CASE WHEN right(left(H_締準備F.締時間,5),2)< '30'"
		apstrSQL = apstrSQL & "  THEN H_締準備F.発注日 + ' ' + left(H_締準備F.締時間,3) + '00'"
		apstrSQL = apstrSQL & "  ELSE H_締準備F.発注日 + ' ' + left(H_締準備F.締時間,3) + '30'"
		apstrSQL = apstrSQL & "  END)"
		apstrSQL = apstrSQL & " FROM H_締準備F"
		apstrSQL = apstrSQL & " WHERE H_締準備F.仕入先CD= " & Request("agintKegyoCd")
		apstrSQL = apstrSQL & " AND 発注日>='" & xFromYMD & "'"
		apstrSQL = apstrSQL & " AND 発注日<='" & xToYMD & "'"
		if cstr(Session("Wk_BrcCd"))<>"0" then
			apstrSQL = apstrSQL & " AND EXISTS "
			apstrSQL = apstrSQL & "(SELECT * FROM M_仕入先営業所設定"
			apstrSQL = apstrSQL & " WHERE M_仕入先営業所設定.企業CD = H_締準備F.企業CD"
			apstrSQL = apstrSQL & " AND M_仕入先営業所設定.店舗CD = H_締準備F.店舗CD"
			apstrSQL = apstrSQL & " AND M_仕入先営業所設定.仕入先CD = H_締準備F.仕入先CD"
			apstrSQL = apstrSQL & " AND M_仕入先営業所設定.営業所CD=" & cstr(Session("Wk_BrcCd"))
			apstrSQL = apstrSQL & ") "
		end if
		apstrSQL = apstrSQL & " order by 1 desc"
		If (Request.ServerVariables("SERVER_NAME") = "cos100") Then	'デバッグログ
			Call csOutputLogTxt(err.number, "subwin_simeymd(body.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", SESSION("PROCID"))
		End If
		
		'検索データの取得
		agintResultFlg = cfMkArraySearchData(apstrSQL,agintTotalData,agvalTblData,true)
		
	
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
		call csOutputLogTxt(err.number, "subwin_simeymd(body.asp):err.Description【SQL】(" & apstrSQL & ") ", "Error","GJR190")
	case else
	'HTML文作成
		call asKekkaTbl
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
	<body>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = agintTotalData %></strong></font>
		<font color="white">
		件
		</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<%
	apintIndex = 0
	Do until apintIndex> ubound(agvalTblData,2) 
		%>
		<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
			
			<td width="200px" ALIGN="center">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<A href="JavaScript:fncSetValue('<%= cfSetSpace(agvalTblData(0,apintIndex)) %>')">
										<% = cfSetSpace(agvalTblData(0,apintIndex)) %></a></TD>
		</tr>
		<%
		apintIndex = apintIndex + 1
	Loop
	%>
	</table>
	
	
<script language="JavaScript">
<!--
function fncSetValue(iSimesentaku){
	var intSimeCd		//店舗コード

	intSimeCd = iSimesentaku;
	parent.opener.document.frmKensaku.TxtstrWk.value = intSimeCd; 
	parent.opener.idSentakuSime.innerHTML = intSimeCd;
	parent.close();
}

//-->
</script>
	
	
	
	</body>
	</html>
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
		<form action="body.asp?amp;apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&amp;apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = request("subTaishoFrom_Year")  %>">
		<input type="hidden" name="txtTo" value="<% = request("subTaishoFrom_Year")  %>">
		</form>
<%
End Sub
%>

<%
Sub asEditNext()
%>
		<form action="body.asp?selTenpo=amp;apstrKigyo=<%=Request.QueryString("apstrKigyo")%>&amp;apstrBaseDate=<%=Request.QueryString("apstrBaseDate")%>" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom" value="<% = request("subTaishoFrom_Year")  %>">
		<input type="hidden" name="txtTo" value="<% = request("subTaishoFrom_Year")  %>">
		</form>
<%
End Sub
%>
