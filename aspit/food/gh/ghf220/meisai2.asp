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
'*  ファイル名　  : meisai2.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/10/07 Ver 001 版数を001とする  by toho大森
'************************************************************************

	Dim agintRcdNum					'レコードナンバー
	Dim agintHyoujiKensu			'検索結果の1ページ表示件数
	Dim agintKensakuHoukou			'検索方向

	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agstrYuzaID					'ユーザID
	Dim aglngKigyo					'企業コード
	Dim aglngTenpo					'店舗コード
	Dim agintSort					'ソート順
	Dim agintMeisai					'明細区分
	Dim aglngKensuu					'表示件数
	Dim agstrSql					'SQL文字列

	Dim agstrSESSIONID				'SESSIONID
	Dim agstrFileNM					'ULﾌｧｲﾙ名
	Dim agstrUser					'ULﾕｰｻﾞID
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
	document.frmKousin.hidKensakuHoukou.value = 1;
	document.frmKousin.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.frmKousin.submit();
}

-->
</script>
<%
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'変数にセット
	call asDataSet

	select case Request("hidUpFlg")
	'前／次ページボタン押下時
	case "1"
		call asMeisaiHTML
	'初期表示、前／次ページボタン押下時
	case else
		'明細表示
		call asMeisaiHTML	
	end select

End sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/07 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xSql 

	'変数にセット
	
	'表示件数
	if Request("hidKensuu") <> "" then
		agintHyoujiKensu = Request("hidKensuu")
	else
		agintHyoujiKensu = Request("hidHyoujiKensu")
	end if

	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		agintKensakuHoukou = 0
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	'トータルデータ
	aglngTotalData	 = Request("hidTotalData")	

	'ユーザID
	agstrYuzaID = Session("LogonID")

	'企業コード
	aglngKigyo = Session("wk_ComCD")

	'店舗コード
	aglngTenpo = Session("wk_BrcCD")

	'ソート順
	agintSort = Request("hidSort")

	'明細区分
	agintMeisai = Request("hidMeisai")

	'SESSIONID
	agstrSESSIONID = Request("hidSESSIONID")

	'ULﾌｧｲﾙ名
	agstrFileNM = Request("hidFileNM")

	'ULﾕｰｻﾞID
	agstrUser = Request("hidUser")

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/07 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrSql 
	Dim apstrWhere

	'SQL作成
	apstrSql = "SELECT 企業CD,店舗CD,店舗名称,仕入先CD,仕入先略称,行番号,ﾒｯｾｰｼﾞ,0 AS K "
	apstrSql = apstrSql & "FROM L_CSVULﾛｸﾞF "
	apstrSql = apstrSql & "WHERE SESSIONID = '" & agstrSESSIONID & "' "
	apstrSql = apstrSql & "AND   ULﾌｧｲﾙ名 = '" & agstrFileNM & "' "
	apstrSql = apstrSql & "AND   ﾕｰｻﾞID = '" & agstrUser & "' "
	if cint(agintMeisai) = 1 then
		apstrSql = apstrSql & "AND   ﾒｯｾｰｼﾞ NOT LIKE '【処理終了】%' "
	else
		apstrSql = apstrSql & "AND   ﾒｯｾｰｼﾞ LIKE 'ｴﾗｰﾒｯｾｰｼﾞ%' "
	end if
	if cint(agintMeisai) = 1 then
		apstrSql = apstrSql & "UNION SELECT 企業CD,店舗CD,店舗名称,仕入先CD,仕入先略称,行番号,ﾒｯｾｰｼﾞ,1 AS K "
		apstrSql = apstrSql & "FROM L_CSVULﾛｸﾞF "
		apstrSql = apstrSql & "WHERE SESSIONID = '" & agstrSESSIONID & "' "
		apstrSql = apstrSql & "AND   ULﾌｧｲﾙ名 = '" & agstrFileNM & "' "
		apstrSql = apstrSql & "AND   ﾕｰｻﾞID = '" & agstrUser & "' "
		apstrSql = apstrSql & "AND   ﾒｯｾｰｼﾞ LIKE '【処理終了】%' "
	end if
	if cint(agintSort) = 1 then
		apstrSql = apstrSql & "ORDER BY K,店舗CD,仕入先CD,行番号 "
	else
		apstrSql = apstrSql & "ORDER BY K,行番号 "
	end if
	
	'検索結果を配列に格納
	agblnResultFlg = cfMkSearchTbl(apstrSql,agintKensakuHoukou, _
									Cint(agintHyoujiKensu),agintRcdNum, _
									aglngTotalData,agstrTblData,True)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	case else
	'HTML文作成
		'明細作成
		call asEditHTML
	end select	

End sub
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
'*  更新履歴　: 2005/10/07 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apintCounter	'ループカウンタ
	Dim apstrMode		'モード			
	Dim apChkFlg		'選択可能フラグ
	Dim apstrChk		'「Disabled」か、またはクリック時の関数呼び出し文
	Dim apstrUNChk		'「Disabled」か、またはクリック時の関数呼び出し文
	Dim apKoushinBtn
	Dim apintIdx

	'HTML作成
	
	%>
	
	<BODY>

	<FORM action="meisai2.asp" method="post" name="frmKousin" target="fraMeisai">

	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
		<TR><TD align=left>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1"  width=750px>
				<TR><td width=20%>
					<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
						<tr><td width=45% ALIGN="Right">
							</td>
							<td width=10%></td>
							<td width=45% ALIGN="Left">
							</td></tr>
					</table>
					</td>
	<%
	'ページ判定処理
	select case agblnResultFlg
	
	'初回検索時,残りデータ無し・最初のページのときの処理
	case BUTTON_NONE,BUTTON_NEXT
	%>
		<TD width=15% align=right>　
		</TD>
	<%
	'途中のページ・最後のページのときの処理
	case BUTTON_BACK,BUTTON_BOTH
	%>
		<TD width=15% align=right>　
			<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px"
				onclick="frmKousin.hidKensakuHoukou.value=2;
					     frmKousin.hidUpFlg.value=1;
						 frmKousin.hidKeusu.value=<%=ubound(agstrTblData,2)+1%>;
 						 frmKousin.submit();">
		</TD>
	<%	
	end select
	%>

	<TD width=30% align=center>
		<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0"
			   bordercolor		=<% = ORDER_TABLE_BORDERCOLOR %> 
			   bordercolordark	=<% = ORDER_TABLE_BORDERCOLORDARK %> 
			   bordercolorlight	=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>
				<TR>		
				<TD NOWRAP ALIGN="center" bgcolor=<% = ORDER_TABLE_TITLE %> height=21px>
					<FONT color=white>件数：</FONT>
					<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
					<FONT color=white>件</font>
					<select name="selPage" onChange="afMovePage(<%=agintHyoujiKensu%>,this.value);">
				<%	For apintIdx = 1 To CLng((CLng(aglngTotalData) + agintHyoujiKensu - 1) \ agintHyoujiKensu) 
						If apintIdx = CLng(agintRcdNum / agintHyoujiKensu + 1) Then	
				%>			<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
				<%		Else %>
							<option value="<%=apintIdx%>"><%=apintIdx%></option>
				<%		End If %>
				<%	Next %>
					</select>
					<FONT color=white>（<% = agintRcdNum/agintHyoujiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ）</FONT>
				</TD>
				</TR>	
		</TABLE>	
	</TD>
						
	<%
	if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then
	%>
		<TD width=15% align=left>
			<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px"
			onclick="frmKousin.hidKensakuHoukou.value=1;
				     frmKousin.hidUpFlg.value=1;
					 frmKousin.hidKeusu.value=<%=ubound(agstrTblData,2)+1%>;
 					 frmKousin.submit();">
		</TD>
	<%
	else	
	%>
		<TD width=15% align=left></TD>
	<%
	end if	
	%>
		</TR>
	</TABLE>			

	<%
	call asKekkaTbl	
	%>

	</TD>
	</TR>
	</table>		

	</BODY>
	</HTML>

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
'*  更新履歴　: 2005/10/07 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apintCounter	'ループカウンタ
	Dim xColor
	Dim xKigyoCD
	Dim xTenpoCD
	Dim xSiireCD

	%>
    <center>
	<TABLE WIDTH="100%" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0"
		   bordercolor=<% = ORDER_TABLE_BORDERCOLOR %> bordercolordark=<% = ORDER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>
		<tr height="20px">
			<td width="10%" bgcolor=<% = ORDER_TABLE_TITLE %> 
				ALIGN="center"><font color="white">企業CD</font></td>
			<td width="10%" bgcolor=<% = ORDER_TABLE_TITLE %> 
				ALIGN="center"><font color="white">店舗CD</font></td>
			<td width="35%" bgcolor="<%= ORDER_TABLE_TITLE%>"
				ALIGN="center"><font color="white">店舗名</font></td>
			<td width="10%" bgcolor=<% = ORDER_TABLE_TITLE %> 
				ALIGN="center"><font color="white">仕入先CD</font></td>
			<td width="35%" bgcolor="<%= ORDER_TABLE_TITLE%>"
				ALIGN="center"><font color="white">仕入先名</font></td>
		</tr>
		<tr height="20px">
			<td width="10%" bgcolor=<% = ORDER_TABLE_TITLE %> 
				ALIGN="center"><font color="white">行番号</font></td>
			<td width="90%" colspan=5 bgcolor=<% = ORDER_TABLE_TITLE %> 
				ALIGN="center"><font color="white">メッセージ</font></td>
		</tr>
	</TABLE>

<%
		xKigyoCD = 99999
		xTenpoCD = 99999
		xSiireCD = 99999
		xColor = ORDER_TABLE_FIELD		'項目背景色の初期化
%>
	<TABLE WIDTH="100%" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		   bordercolor=<% = ORDER_TABLE_BORDERCOLOR %> bordercolordark=<% = ORDER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>

<% 
		for apintCounter = 0 to ubound(agstrTblData,2)
			'明細行毎に項目背景色を切替
			if xColor = ORDER_TABLE_FIELD then
				xColor = PURCHASE_TABLE_SYUKKA
			else
				xColor = ORDER_TABLE_FIELD
			end if

			'企業CD・店舗CD・仕入先CDがブレイクしたら行表示
			if cstr(cfSetSpace(agstrTblData(0,apintCounter))) <> cstr(cfSetSpace(xKigyoCD)) or _
			   cstr(cfSetSpace(agstrTblData(1,apintCounter))) <> cstr(cfSetSpace(xTenpoCD)) or _
			   cstr(cfSetSpace(agstrTblData(3,apintCounter))) <> cstr(cfSetSpace(xSiireCD)) then 
				xKigyoCD = agstrTblData(0,apintCounter)
				xTenpoCD = agstrTblData(1,apintCounter)
				xSiireCD = agstrTblData(3,apintCounter)
				if left(agstrTblData(6,apintCounter),6) <> "【処理終了】" then
					if cfSetSpace(agstrTblData(0,apintCounter)) <> "　" then
%>
			<tr height="20px">
				<!--企業CD-->
				<td width="10%" ALIGN="right" bgcolor=<% = REFER_TABLE_BORDERCOLORLIGHT %>>
					<%= cfSetSpace(agstrTblData(0,apintCounter)) %></td>
				<!--店舗CD-->
				<td width="10%" ALIGN="right" bgcolor=<% = REFER_TABLE_BORDERCOLORLIGHT %>>
					<%= cfSetSpace(agstrTblData(1,apintCounter)) %></td>
				<!--店舗名-->
				<td width="35%" ALIGN="left" bgcolor=<% = REFER_TABLE_BORDERCOLORLIGHT %>>
					<%= cfSetSpace(agstrTblData(2,apintCounter)) %></td>
				<!--仕入先CD-->
				<td width="10%" ALIGN="right" bgcolor=<% = REFER_TABLE_BORDERCOLORLIGHT %>>
					<%= cfSetSpace(agstrTblData(3,apintCounter)) %></td>
				<!--仕入先名-->
				<td width="35%" ALIGN="left" bgcolor=<% = REFER_TABLE_BORDERCOLORLIGHT %>>
					<%= cfSetSpace(agstrTblData(4,apintCounter)) %></td>
			</tr>
<%
					end if
				end if
			end if
%>
		<tr height="18px">
			<!--行番号-->
			<td width="10%" ALIGN="right" bgcolor=<% = xColor %>>
				<% if left(agstrTblData(6,apintCounter),6) = "【処理終了】" then %>
					<% = cfSetSpace("") %></td>
				<% else %>
					<% = cfSetSpace(agstrTblData(5,apintCounter)) %></td>
				<% end if %>
			<!--メッセージ-->
			<td width="90%" colspan=5 ALIGN="left" bgcolor=<% = xColor %>>
				<%= cfSetSpace(agstrTblData(6,apintCounter)) %></td>
		</tr>
<%
		next
%>
	</TABLE>
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
		<INPUT type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
		<INPUT type="hidden" name="hidUpFlg">
		<INPUT type="hidden" name="hidKeusu">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidSESSIONID" value="<% = agstrSESSIONID %>">
		<INPUT type="hidden" name="hidFileNM" value="<% = agstrFileNM %>">
		<INPUT type="hidden" name="hidUser" value="<% = agstrUser %>">
		<INPUT type="hidden" name="hidSort" value="<% = agintSort %>">
		<INPUT type="hidden" name="hidMeisai" value="<% = agintMeisai %>">
	</center>
	</FORM>
<%
end sub
%>

<%
Sub asErrorHTML_DATA(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/10/07 Ver 001 版数を001とする  by toho大森
'************************************************************************

	'HTML作成
%>
	<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	if apintErrorNumber = SQL_DATA_NONE then%>	
		<font color="red"><strong>検索データはありませんでした</strong></font>
<%	else%>	
		<font color="red"><strong>処理がタイムアウトになりました<BR>時間をおいて再度実行してください</strong></font>	
<%	end if%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>
