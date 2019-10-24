<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/06 Ver 001 版数を001とする  by 林田
'*				 : 2001/04/02 Ver 002 画面レイアウト変更、ソート順変更　by 山村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim agintRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintHyoujiKensu			'検索結果の1ページ表示件数
	Dim agintKensakuHoukou			'検索方向
	Dim aglngKigyo					'企業コード
	Dim agstrTiku					'地区コード
	Dim agstrHattyubi				'発注日
	Dim agstrYuzaID					'ユーザID
	Dim	agstrSakuseiYMD				'ワークテーブルデータ作成日時
	
'追加 Rev 1.1.1 2001/11/26 by yamamura ---s 
	Dim agintDateKbn				'指定日付区分(0:発注日,1:納品日)
'追加 Rev 1.1.1 2001/11/26 by yamamura ---e 

	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<%
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'変数にセット
	call asDataSet

	'明細表示
	call asMeisaiHTML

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
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 林田
'************************************************************************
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
	
	'地区コード
	if Request("hidTiku") = ""  then
		if Request("selTikuList") = "NOSELECT" then
			agstrTiku = "NOSELECT"
		else
			agstrTiku = Clng(Request("selTikuList"))
		end if
	else
		agstrTiku = Request("hidTiku")
	end if

	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		agintKensakuHoukou = 0
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")

	'発注日
	if Request("hidHattyubi") = "" then
		agstrHattyubi   = Request("Hattyu_Year") _
						   & "/" & Right("00" & Request("Hattyu_Month"),2) _
						   & "/" & Right("00" & Request("Hattyu_Day"),2)
	else
		agstrHattyubi   = Request("hidHattyubi")
	end if

'追加 Rev 1.1.1 2001/11/26 by yamamura ---s 
	agintDateKbn = Request("hidShitei")
'追加 Rev 1.1.1 2001/11/26 by yamamura ---e 
	
End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*  更新履歴　: 2001/03/22 Ver 002 by 林田 SESSIONID,作成日時追加
'*  更新履歴　: 2001/03/23 Ver 003 by 林田 ストアドの使い方変更
'************************************************************************
	Dim apstrSql			'SQL文字列
	Dim apstrWhere			'WHERE文字列
	Dim apstrSession		'セッションID

	Dim apobjCommand		'コマンド
	
	apstrSession    = SESSION.SessionID
	if Request("hidWorkTime") = "" then
		agstrSakuseiYMD = cfSetDatetime()
	else
		agstrSakuseiYMD = Request("hidWorkTime")
	end if

	'SQL作成
	if agstrTiku = "NOSELECT" then
		apstrWhere = "M_企業.企業CD=" & Clng(aglngKigyo) 
	else
		apstrWhere = "M_企業.企業CD=" & Clng(aglngKigyo) & " AND " & _
				   "M_地区.地区CD=" & Clng(agstrTiku) 
	end if

	'apstrSql = "execute PH_発注状況照会 '" & SESSION.SessionID & "','" & apstrSakuseiYMD & "'," & _
	'		   "'" & agstrHattyubi & "','" & apstrWhere & "'"


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'DB接続
	call cfConnectDatabase
	
	if agintRcdNum = "" then
		
		'ｵﾌﾞｼﾞｪｸﾄ生成
		Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
		'WK_発注状況照会更新
		With apobjCommand
			'ｺﾈｸﾄ
			Set .ActiveConnection = objConn
			'TimeOut時間の設定
			.CommandTimeout = SQL_TIMEOUT
			'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
			.CommandType = 4
			'ｽﾄｱﾄﾞ名設定	
			.CommandText = "PH_発注状況照会"
			'ﾊﾟﾗﾒｰﾀ設定
			.Parameters.Append .CreateParameter("Return_Value",3,4)						'結果戻り値
			.Parameters.Append .CreateParameter("SessionID",200,1,20,apstrSession)		'SESSION ID
			.Parameters.Append .CreateParameter("SakuseiYMD",200,1,19,agstrSakuseiYMD)	'作成日付
			.Parameters.Append .CreateParameter("Hattyubi",200,1,10,agstrHattyubi)		'発注日
			.Parameters.Append .CreateParameter("Where",200,1,225,apstrWhere)			'WHERE文
	'追加 Rev 1.1.1 2001/11/26 by yamamura ---s 
			.Parameters.Append .CreateParameter("DateKbn",3,1,,agintDateKbn)			'日付指定区分
	'追加 Rev 1.1.1 2001/11/26 by yamamura ---e 
			
			'実行
			.Execute

		End With
		'エラーｺｰﾄﾞｾｯﾄ
		agblnResultFlg = apobjCommand.Parameters("Return_Value").value
		'エラーチェック
		if agblnResultFlg=0 and agblnResultFlg<>"" then
			agblnResultFlg = SQL_SUCCESS
		else
			agblnResultFlg = SQL_NG
		end if
	else
		agblnResultFlg = SQL_SUCCESS
	end if

	'正常のときのみ処理を行う
	if 	agblnResultFlg = SQL_SUCCESS then
	
		apstrSql = " SELECT" & _
				   " 地区CD" & _
				   ",地区名" & _
				   ",店舗CD" & _
				   ",店舗名" & _
				   ",発注状況" & _
				   ",最終発注時間" & _
				   ",発注件数" & _
				   ",発注金額" & _
				   " FROM WH_発注状況照会" & _
				   " WHERE" & _
				   " ((SESSIONID ='" &  apstrSession & "') AND" & _
				   " (作成日時    ='" &  agstrSakuseiYMD & "'))" 
	'追加　by 山村 2001/04/02-----s
		apstrSql = apstrSql & " ORDER BY 地区CD,店舗CD"
	'追加　by 山村 2001/04/02-----e

		'検索結果を配列に格納
		agblnResultFlg = cfMkSearchTbl(apstrSql,agintKensakuHoukou,Cint(agintHyoujiKensu),agintRcdNum,aglngTotalData,agstrTblData,True)
	end if

	'戻り値
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		'call asErrorHTML_DATA(SQL_NG)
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
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田 
'************************************************************************
	'HTML作成
	
	%>
	
	<BODY>

	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=740>
		<TR>

			<TD width=20% >　</TD>
			<TD width=60% align=center>

	<%
	'ページ判定処理
	select case agblnResultFlg
	
	'初回検索時,残りデータ無しの処理
	case BUTTON_NONE
	%>
	
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD width=25%>　
					<LABEL style="WIDTH: 75px" width=75>
					</LABEL>			
				</TD>

	<%
	'最後のページのときの処理
	case BUTTON_BACK
	%>

		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD  width=25% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="frmBeforedata.submit();">

				</TD>

	<%
	'途中のページのときの処理
	case BUTTON_BOTH
	%>

		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD  width=25% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="frmBeforedata.submit();">

				</TD>

	<%	
	'最初のページのときの処理
	case BUTTON_NEXT
	%>
	
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<TR>
				<TD width=25% align=right>　
					<LABEL style="WIDTH: 75px" width=75>
					</LABEL>
				</TD>
			
	<%
	end select
	%>

	<TD width=50% align=center>
		<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
			   bordercolor		=<% = ORDER_TABLE_BORDERCOLOR %> 
			   bordercolordark	=<% = ORDER_TABLE_BORDERCOLORDARK %> 
			   bordercolorlight	=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>
				<TR>		
				<TD NOWRAP ALIGN="center" bgcolor=<% = ORDER_TABLE_TITLE %> height=21px>
					<FONT color=white>件数：</FONT>
					<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
					<FONT color=white>件（<% = agintRcdNum/agintHyoujiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ）
					</FONT>
				</TD>
				</TR>	
		</TABLE>	
	</TD>
						
	<TD width=25% align=left>

	<%
	if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then
	%>
				<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
				onclick="frmNextdata.submit();">
				</TD>
			</TR>
		</TABLE>			
	<%
	else
	%>

				</TD>
			</TR>
		</TABLE>			
	
	<%	
	end if	

	call asKekkaTbl	
	
	%>

	</TD>
	</TR>
	</table>		

		<!--戻るボタン用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmBeforedata" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoukou" value=2>
			<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
			<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
			<INPUT type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
			<INPUT type="hidden" name="hidTiku" value="<% = agstrTiku %>">
			<INPUT type="hidden" name="hidHattyubi" value="<% = agstrHattyubi %>">
			<INPUT type="hidden" name="hidWorkTime" value="<% = agstrSakuseiYMD %>">
		</FORM>
		
		<!--次ボタン用フォーム-->
		<FORM action="meisai.asp" method="post" name="frmNextdata" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoukou" value=1>
			<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
			<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
			<INPUT type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
			<INPUT type="hidden" name="hidTiku" value="<% = agstrTiku %>">
			<INPUT type="hidden" name="hidHattyubi" value="<% = agstrHattyubi %>">
			<INPUT type="hidden" name="hidWorkTime" value="<% = agstrSakuseiYMD %>">
		</FORM>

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
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintCounter	'ループカウンタ
	Dim apstrJyokyo		'発注状況ワーク
	Dim apstrKensu		'件数
	Dim apstrKingaku	'金額
	
	%>

<center>
	<TABLE WIDTH="760px" height="24px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2"
		   bordercolor		=<% = ORDER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = ORDER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = ORDER_TABLE_BORDERCOLORLIGHT %>>

		<tr>
			<td noWrap width="40px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">地区<br>コード</font>
			<!--<td noWrap width="60px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">地区<br>コード</font>-->
			</td>
			<td noWrap width="180px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">地区名</font>
			</td>
			<td noWrap width="40px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">店舗<br>コード</font>
			<!--<td noWrap width="60px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">店舗<br>コード</font>-->
			</td>
			<td noWrap width="180px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">店舗名</font>
			</td>
			<td noWrap width="40px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">発注<br>状況</font>
			</td>
			<td noWrap width="130px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">最終発注時間</font>
			</td>
			<td noWrap width="60px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">発注件数</font>
			</td>
			<td noWrap width="70px" height="26px" bgcolor=<% = ORDER_TABLE_TITLE %> 
								ALIGN="center"><font color="white">発注金額</font>
			</td>
		</tr>
<%

		for apintCounter = 0 to ubound(agstrTblData,2)
			
			'発注件数(H_発注F・H_発注確定管理FにデータがないときはNullで表示する)
			if not(isnull(agstrTblData(6,apintCounter))) then
				apstrKensu = FormatNumber(cfSetZero(agstrTblData(6,apintCounter)),0)
			else
				apstrKensu = cfSetSpace(agstrTblData(6,apintCounter))
			end if

			'発注金額(H_発注F・H_発注確定管理FにデータがないときはNullで表示する)
			if not(isnull(agstrTblData(7,apintCounter))) then
				apstrKingaku = FormatNumber(cfSetZero(agstrTblData(7,apintCounter)),0)
			else
				apstrKingaku = cfSetSpace(agstrTblData(7,apintCounter))
			end if

%>
		<tr>
			<!--地区コード-->
			<td noWrap width="40px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="right">
				<%= cfSetSpace(agstrTblData(0,apintCounter)) %></td>
			<!--地区名-->
			<td noWrap width="180px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="left">
				<%= cfSetSpace(agstrTblData(1,apintCounter)) %></td>
			<!--店舗コード-->
			<td noWrap width="40px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="right">
				<%= cfSetSpace(agstrTblData(2,apintCounter)) %></td>
			<!--店舗名-->
			<td noWrap width="180px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="left">
				<%= cfSetSpace(agstrTblData(3,apintCounter)) %>
			<!--発注状況-->
			<td noWrap width="40px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="center">
				<%= cfSetSpace(agstrTblData(4,apintCounter))  %></td>
			<!--最終発注時間-->
			<td noWrap width="130px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="left">
				<%= cfSetSpace(agstrTblData(5,apintCounter)) %></td>
			<!--発注件数-->
			<td noWrap width="60px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="right">
				<%= apstrKensu %></td>
			<!--発注金額-->
			<td noWrap width="70px" height="23px" bgcolor=<% = ORDER_TABLE_FIELD %> ALIGN="right">
				<%= apstrKingaku %></td>
		</tr>
<%
		next

%>
	</TABLE></center>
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
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
%>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	if apintErrorNumber = SQL_DATA_NONE then%>	
		<font color="red" size="4"><strong>検索データはありませんでした</strong></font>
<%	else%>	
		<font color="red" size="4"><strong>データベースエラー(管理者に問い合わせてください)</strong></font>	
<%	end if%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>
