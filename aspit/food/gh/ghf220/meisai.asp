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
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2005/10/07 Ver 001 版数を001とする  by toho大森
'*          　　　: Rev 12.5.17 明細にファイル名表示項目追加　by 土井
'*          　　　: Rev 15.4.15 レイアウト調整(処理ファイル名が空の場合に半角空白を挿入) by tamura
'************************************************************************

	Dim agintRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintHyoujiKensu			'検索結果の1ページ表示件数
	Dim agintHyoujiKensu2			'明細画面の1ページ表示件数
	Dim agintSort					'明細画面のソート順
	Dim agintMeisai					'明細画面の明細区分
	Dim agintKensakuHoukou			'検索方向
	Dim agstrYuzaID					'ユーザID
	Dim aglngKigyo					'企業コード
	Dim aglngTenpo					'店舗コード
	Dim aglngTenKbn					'店舗区分
	Dim agstrFrom					'日付FROM
	Dim agstrTo						'日付To
	Dim agstrSql					'SQL文字列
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

//*********検索実行後のコマンド画面の変更処理(検索データ有り)*************
function CommandRedrawOK(){
	parent.fraCommand.location.href="command.asp";
}

var SubWin

//ウインドウを開く・データセット
function asOpenWin(apstrMoji1,apstrMoji2,apstrMoji3,apstrMoji4,apstrMoji5,apstrMoji6){
    SubWin = window.open("default2.asp?hidUser=" + apstrMoji1 + 
                                     "&hidSESSIONID=" + apstrMoji2 + 
                                     "&hidFileNM=" + apstrMoji3 + 
                                     "&hidKensuu=" + apstrMoji4 + 
                                     "&hidSort=" + apstrMoji5 + 
                                     "&hidMeisai=" + apstrMoji6
    ,"SubWin2"
    ,",width=789,height=545,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
}

//ウインドウを閉じる
function asWindowChk(){
	if (SubWin==null){
		return true;
	}
	if (SubWin.closed){
		return true;
	}else{
		SubWin.close();
	}
}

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
	if Request("selHyoujiKensuList") <> "" then
		agintHyoujiKensu = Request("selHyoujiKensuList")
	else
		agintHyoujiKensu = Request("hidHyoujiKensu")
	end if
	
	'トータルデータ
	aglngTotalData	 = Request("hidTotalData")	

	'ユーザID
	agstrYuzaID = Session("LogonID")

	'企業コード
	aglngKigyo = Session("wk_ComCD")

	'店舗コード
	aglngTenpo = Session("wk_BrcCD")

	'SQL作成
	xSql = "SELECT 店舗区分 FROM M_店舗 "
	xSql = xSql & " WHERE 企業CD = " & aglngKigyo
	xSql = xSql & " AND   店舗CD = " & aglngTenpo

	select case cfGetSearchData(xSql,aglngTenKbn,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	end select

	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		agintKensakuHoukou = 0
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'日付
	if Request("hidFrom") = "" then
		agstrFrom   = Request("TaishoFrom_Year") _
						   & "/" & Right("00" & Request("TaishoFrom_Month"),2) _
						   & "/" & Right("00" & Request("TaishoFrom_Day"),2) _
						   & " 00:00:00"
	else
		agstrFrom   = Request("hidFrom")
	end if

	if Request("hidTo") = "" then
		agstrTo   = Request("TaishoTo_Year") _
						   & "/" & Right("00" & Request("TaishoTo_Month"),2) _
						   & "/" & Right("00" & Request("TaishoTo_Day"),2) _
						   & " 23:59:59"
	else
		agstrTo   = Request("hidTo")
	end if
	
	'明細画面表示件数
	if Request("selHyoujiKensuList2") <> "" then
		agintHyoujiKensu2 = Request("selHyoujiKensuList2")
	else
		agintHyoujiKensu2 = Request("hidHyoujiKensu2")
	end if

	'明細画面ソート順
	agintSort = Request("hidSort")

	'明細画面明細区分
	agintMeisai = Request("hidMeisai")
	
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
	Dim aplngMinGyo

	'行番号のMIN取得
	'SQL作成
	apstrSql = "SELECT MIN(行番号) FROM L_CSVULﾛｸﾞF "
	apstrSql = apstrSql & "WHERE 発生日時 BETWEEN '" & agstrFrom & "' "
	apstrSql = apstrSql & "                  AND '" & agstrTo & "' "
	'店舗ログインの場合、当該店舗ユーザのみとする
	if cint(aglngTenKbn) <> 1 then	'本部以外
		if cint(Session("ComType")) = CON_TENPO then
			apstrSql = apstrSql & "AND ﾕｰｻﾞID IN ( "
			apstrSql = apstrSql & "               SELECT ﾕｰｻﾞID FROM M_ユーザ "
			apstrSql = apstrSql & "               WHERE 企業CD = " & aglngKigyo & " "
			apstrSql = apstrSql & "               AND   店舗CD = " & aglngTenpo & " "
			apstrSql = apstrSql & "              ) "
		else
			apstrSql = apstrSql & "AND L企業CD = " & aglngKigyo & " "
			apstrSql = apstrSql & "AND L店舗CD = " & aglngTenpo & " "
		end if
	else							'本部は企業全体
		apstrSql = apstrSql & "AND L企業CD = " & aglngKigyo & " "
	end if

	select case cfGetSearchData(apstrSql,aplngMinGyo,True)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	end select

	if aplngMinGyo = "" or ISNULL(aplngMinGyo) then
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	end if

	'一覧明細行取得：最終行(処理終了行)のメッセージと先頭行の日時を取得する
	'SQL作成
	apstrSql = "SELECT L_CSVULﾛｸﾞF.発生日時, "
	apstrSql = apstrSql & "CASE WHEN 最終行.ﾒｯｾｰｼﾞ IS NULL "
	apstrSql = apstrSql & "     THEN '発注データの取込処理中です' "
	apstrSql = apstrSql & "     ELSE 最終行.ﾒｯｾｰｼﾞ END AS ﾒｯｾｰｼﾞ, "
	apstrSql = apstrSql & "L_CSVULﾛｸﾞF.ﾕｰｻﾞID,L_CSVULﾛｸﾞF.SESSIONID,L_CSVULﾛｸﾞF.ULﾌｧｲﾙ名, "
	apstrSql = apstrSql & "CASE WHEN 最終行.ﾒｯｾｰｼﾞ IS NULL "
	apstrSql = apstrSql & "     THEN 0 ELSE 1 END AS 終了ﾌﾗｸﾞ "
	apstrSql = apstrSql & "FROM L_CSVULﾛｸﾞF "

	apstrSql = apstrSql & "LEFT JOIN ( "
	apstrSql = apstrSql & "  SELECT * FROM L_CSVULﾛｸﾞF "
	apstrSql = apstrSql & "  WHERE ﾒｯｾｰｼﾞ LIKE ('【処理終了】%') "
'	apstrSql = apstrSql & "  AND 発生日時 BETWEEN '" & agstrFrom & "' "
'	apstrSql = apstrSql & "                   AND '" & agstrTo & "' "
	'店舗ログインの場合、当該店舗ユーザのみとする
	if cint(aglngTenKbn) <> 1 then	'本部以外
		if cint(Session("ComType")) = cint(CON_TENPO) then
			apstrSql = apstrSql & "AND ﾕｰｻﾞID IN ( "
			apstrSql = apstrSql & "               SELECT ﾕｰｻﾞID FROM M_ユーザ "
			apstrSql = apstrSql & "               WHERE 企業CD = " & aglngKigyo & " "
			apstrSql = apstrSql & "               AND   店舗CD = " & aglngTenpo & " "
			apstrSql = apstrSql & "              ) "
		else
			apstrSql = apstrSql & "AND L企業CD = " & aglngKigyo & " "
			apstrSql = apstrSql & "AND L店舗CD = " & aglngTenpo & " "
		end if
	else							'本部は企業全体
		apstrSql = apstrSql & "AND L企業CD = " & aglngKigyo & " "
	end if
	apstrSql = apstrSql & "          ) AS 最終行 "
	apstrSql = apstrSql & "ON  L_CSVULﾛｸﾞF.SESSIONID = 最終行.SESSIONID "
	apstrSql = apstrSql & "AND L_CSVULﾛｸﾞF.ULﾌｧｲﾙ名 = 最終行.ULﾌｧｲﾙ名 "

	apstrSql = apstrSql & "WHERE L_CSVULﾛｸﾞF.行番号 = " & aplngMinGyo & " "
	apstrSql = apstrSql & "AND   L_CSVULﾛｸﾞF.発生日時 BETWEEN '" & agstrFrom & "' "
	apstrSql = apstrSql & "                              AND '" & agstrTo & "' "
	'店舗ログインの場合、当該店舗ユーザのみとする
	if cint(aglngTenKbn) <> 1 then	'本部以外
		if cint(Session("ComType")) = cint(CON_TENPO) then
			apstrSql = apstrSql & "AND L_CSVULﾛｸﾞF.ﾕｰｻﾞID IN ( "
			apstrSql = apstrSql & "               SELECT ﾕｰｻﾞID FROM M_ユーザ "
			apstrSql = apstrSql & "               WHERE 企業CD = " & aglngKigyo & " "
			apstrSql = apstrSql & "               AND   店舗CD = " & aglngTenpo & " "
			apstrSql = apstrSql & "              ) "
		else
			apstrSql = apstrSql & "AND L_CSVULﾛｸﾞF.L企業CD = " & aglngKigyo & " "
			apstrSql = apstrSql & "AND L_CSVULﾛｸﾞF.L店舗CD = " & aglngTenpo & " "
		end if
	else							'本部は企業全体
		apstrSql = apstrSql & "AND L_CSVULﾛｸﾞF.L企業CD = " & aglngKigyo & " "
	end if

	apstrSql = apstrSql & "ORDER BY L_CSVULﾛｸﾞF.発生日時,L_CSVULﾛｸﾞF.ULﾌｧｲﾙ名 "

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
	
	<BODY onUnload="asWindowChk();" onload="CommandRedrawOK();">

	<FORM action="meisai.asp" method="post" name="frmKousin" target="fraMeisai">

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
'*  　　　　　: Rev 15.4.15 レイアウト調整(処理ファイル名が空の場合に半角空白を挿入) by tamura
'************************************************************************
	Dim apintCounter	'ループカウンタ

	%>
    <center>
	<TABLE WIDTH="1100px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"
		   bordercolor		=<% = ORDER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = ORDER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>

		<tr height="20px">
			<td width="100px" bgcolor="<% = ORDER_TABLE_TITLE %>"
								ALIGN="center"><font color="white">処理開始日時</font></td>
			<td width="300px" bgcolor="<% = ORDER_TABLE_TITLE %>"
								ALIGN="center"><font color="white">処理ファイル名</font></td>
			<td width="600px" bgcolor="<% = ORDER_TABLE_TITLE %>"
								ALIGN="center"><font color="white">メッセージ</font></td>
			<td width="100px" bgcolor="<%= ORDER_TABLE_TITLE%>"
								align="center"><font color="white">ユーザID</font></td>
		</tr>

<%
		for apintCounter = 0 to ubound(agstrTblData,2)
%>

		<tr height="20px">
			<!--日付-->
			<td width="100px" ALIGN="left" bgcolor=<% = ORDER_TABLE_FIELD %>>
<%
				'処理終了の場合のみ明細画面へリンクを張る
				if agstrTblData(5,apintCounter) = 1 then 
%>
				<a href="JavaScript:asOpenWin('<%=agstrTblData(2,apintCounter)%>',
				                              '<%=agstrTblData(3,apintCounter)%>',
				                              '<%=agstrTblData(4,apintCounter)%>',
				                              '<%=agintHyoujiKensu2%>',
				                              '<%=agintSort%>',
				                              '<%=agintMeisai%>');">
				<%= agstrTblData(0,apintCounter) %></a></td>
<%
				else
%>
				<%= agstrTblData(0,apintCounter) %></td>
<%
				end if
%>
			<!--ファイル名-->
			<td width="300px" ALIGN="left" bgcolor=<% = ORDER_TABLE_FIELD %>>
				<%if cstr(agstrTblData(4,apintCounter)) <> "" then%>
					<%= cstr(agstrTblData(4,apintCounter))%>
				<%else%>
					&nbsp;
				<%end if%>
			</td>
			<!--メッセージ-->
			<td width="600px" ALIGN="left" bgcolor=<% = ORDER_TABLE_FIELD %>>
				<%= agstrTblData(1,apintCounter) %></td>
			<!--ユーザID-->
			<td width="100px" ALIGN="left" bgcolor=<% = ORDER_TABLE_FIELD %>>
				<%= agstrTblData(2,apintCounter) %></td>
		</tr>
<%
		next
%>
	</TABLE>
	</center>
		<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
		<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
		<INPUT type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
		<INPUT type="hidden" name="hidFrom" value="<% = agstrFrom %>">
		<INPUT type="hidden" name="hidTo" value="<% = agstrTo %>">
		<INPUT type="hidden" name="hidUpFlg">
		<INPUT type="hidden" name="hidKeusu">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidHyoujiKensu2" value="<% = agintHyoujiKensu2 %>">
		<INPUT type="hidden" name="hidSort" value="<% = agintSort %>">
		<INPUT type="hidden" name="hidMeisai" value="<% = agintMeisai %>">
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
	<body onload="CommandRedrawOK();" onunload="asWindowChk();">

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
