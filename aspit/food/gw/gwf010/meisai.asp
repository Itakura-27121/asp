<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: データ送受信管理の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/07 Ver 001 版数を001とする  by 白石
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>

<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = DATA_STYLESHEET %>">
</HEAD>

<%
	const MEISAIKENSU = 30	'明細表示件数

	Dim agvalTblData()		'検索結果データ
	Dim agintRcdNum			'レコードナンバー
	Dim agintRcdCnt			'検索データ総数
	Dim agintResultFlg      '検索結果フラグ
	Dim agstrKensakuNm		'検索条件名称
	Dim agstrSQL			'SQL文
	Dim agintKensakuHoko	'検索方向
	Dim agstrMeisaiData		'明細データ
	Dim agstrSysDate		'システム日付
	
    Dim agstrFromDate		'抽出条件：日付ＦＲＯＭ
    Dim agstrToDate			'抽出条件：日付ＴＯ
    Dim agstrSiire			'抽出条件：仕入先ＣＤ
    Dim agstrBunrui			'抽出条件：処理分類
    Dim agstrErrSel			'抽出条件：エラーのみ？
	
	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/03/07 Ver 001 版数を001とする  by 白石
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'システム日付取得
	agstrSysDate=cfSetDatetime()
	
    agstrFromDate = Request("hidFromNen") & "/" & right("00" & Request("hidFromTuki"),2) & "/" & right("00" & Request("hidFromHi"),2)
    agstrToDate = Request("hidToNen") & "/" & right("00" & Request("hidToTuki"),2) & "/" & right("00" & Request("hidToHi"),2) & " 99:99:99"
    agstrSiire = Request("hidSiireSaki")
    agstrBunrui = Request("hidBunrui")
    agstrErrSel = Request("hidErrSel")
	
	'明細表示
	call afGetData
	
end sub
%>

<%
sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: L_ﾃﾞｰﾀ送受信よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/03/07 Ver 001 版数を001とする  by 白石
'************************************************************************


	'検索開始レコード位置設定 
	agintRcdNum = Request("hidRcdNumber")
	agintKensakuHoko = Request("hidKensakuHoukou")
	agintRcdCnt = 0


	'SQL文作成
	agstrSQL = "SELECT * FROM L_ﾃﾞｰﾀ送受信 WHERE 処理時間 > '" & agstrFromDate & "' AND 処理時間 < '" & agstrToDate & "'"
	IF agstrSiire <> "NOSELECT" THEN
		agstrSQL = agstrSQL & " AND 仕入先CD = " & agstrSiire
	END IF
	IF agstrBunrui <> "NOSELECT" THEN
		IF agstrBunrui <> 4 THEN
			agstrSQL = agstrSQL & " AND 処理区分 = " & agstrBunrui
		ELSE
			agstrSQL = agstrSQL & " AND 処理区分 >  9 AND 処理区分 < 15" 
		END IF
	END IF
	IF agstrErrSel = 1 THEN
		agstrSQL = agstrSQL & " AND 処理ｽﾃｰﾀｽ != 0"
	END IF
	agstrSQL = agstrSQL & " ORDER BY 処理時間 DESC"
'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,MEISAIKENSU,agintRcdNum,agintRcdCnt,agvalTblData,true)
	
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asNullHTML
	
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asDelHTML
	
	'HTML文作成
	case else
		call asEditHTML
	end select
	
end sub
%>


<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/07 Ver 001 版数を001とする  by 白石
'************************************************************************
Dim apintI

	'HTML作成
	%>
	<BODY>

	<CENTER>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=900>
		<TR>

			<TD width=20% >　</TD>
			<TD width=60% align=center>

<% 
		select case agintResultFlg
		'ボタン表示なし
		case BUTTON_NONE
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD width=25%>　
						<LABEL style="WIDTH: 75px" width=75>
						</LABEL>			
					</TD>

					<TD width=50%>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = DATA_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = DATA_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = DATA_TABLE_BORDERCOLORLIGHT %>>
								
								<TD NOWRAP ALIGN="center" bgcolor=<% =DATA_TABLE_TITLE %>>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(MEISAIKENSU) + 1%> / <% = (agintRcdCnt + cint(MEISAIKENSU) - 1) \ cint(MEISAIKENSU) %>ページ）
									</FONT>
								</TD>

						</TABLE>	
					</TD>
					<TD width=25%>　</TD>
					</TR>
				</TABLE>			


<%
		'最後のページのときの処理
		case BUTTON_BACK
%>		
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD  width=25% align=right>　
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
						onclick="frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();">

					</TD>

					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = DATA_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = DATA_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = DATA_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = DATA_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(MEISAIKENSU) + 1%> / <% = (agintRcdCnt + cint(MEISAIKENSU) - 1) \ cint(MEISAIKENSU) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left>　
					</TD>
					</TR>
				</TABLE>			

<%		
		'途中のページのときの処理
		case BUTTON_BOTH
%>	
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD width=25% align=right>　
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					  		onclick="frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();">

					</TD>

					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = DATA_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = DATA_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = DATA_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = DATA_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(MEISAIKENSU) + 1%> / <% = (agintRcdCnt + cint(MEISAIKENSU) - 1) \ cint(MEISAIKENSU) %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();">
					</TD>
					</TR>
				</TABLE>			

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

					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = DATA_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = DATA_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = DATA_TABLE_BORDERCOLORLIGHT %>>
								<TR>			
								<TD NOWRAP ALIGN="center" bgcolor=<% = DATA_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = agintRcdNum / cint(MEISAIKENSU) + 1%> / <% = (agintRcdCnt + cint(MEISAIKENSU) - 1) \ cint(MEISAIKENSU) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();">
					</TD>
					</TR>
				</TABLE>			
<%	
		end select
%>

			</TD>
			<TD width=20% >　</TD>
		</TR>
	
	</TABLE>


	
	<!--見出し・明細部-->
	<TABLE WIDTH="900px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = DATA_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = DATA_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = DATA_TABLE_BORDERCOLORLIGHT %>>
		<TR>
			<TD width=150px height=14px align=center bgcolor=<% = DATA_TABLE_TITLE %>>
				<FONT color=white>処理日時</FONT>
			</TD>
			<TD width=150px height=14px align=center bgcolor=<% = DATA_TABLE_TITLE %>>
				<FONT color=white>仕入先名称</FONT>
			</TD>
			<TD width=170px height=14px align=center bgcolor=<% = DATA_TABLE_TITLE %>>
				<FONT color=white>処理名称</FONT>
			</TD>
			<TD width=500px height=14px align=center bgcolor=<% = DATA_TABLE_TITLE %>>
				<FONT color=white>処理結果</FONT>
			</TD>
			<TD width=70px height=14px align=center bgcolor=<% = DATA_TABLE_TITLE %>>
				<FONT color=white>ﾚｺｰﾄﾞ件数</FONT>
			</TD>
		</TR>
		
		<%
		apintI = 0
		Do until apintI > ubound(agvalTblData,2)
			%>
			<TR height=10px bgcolor=<% = DATA_TABLE_FIELD %>>
				<!--処理日時-->
				<TD width=150px height=10px><% = agvalTblData(3,apintI) %></TD>
				<!--仕入先名称-->
				<TD width=150px height=10px><% = asGetSiireNm(agvalTblData(0,apintI),agvalTblData(1,apintI)) %></TD>
				<!--処理名称-->
				<TD width=170px height=10px><% = asGetSyoriMei(agvalTblData(2,apintI)) %></TD>
				<!--処理結果-->
				<TD width=500px height=10px>
<%				If cint(agvalTblData(4,apintI)) <> 0 then %>
					<font color="ff0000"><% = agvalTblData(5,apintI) %></font></TD>
<%				Else %>
					<% = agvalTblData(5,apintI) %></TD>
<%				End If %>
				<!--ﾚｺｰﾄﾞ件数-->
				<TD width=70px height=10px align=right><% = agvalTblData(6,apintI) %></TD>
			</TR>
				
			<%
							  
			apintI = apintI + 1
		Loop
		%>
	</TABLE>

	<INPUT type="hidden" name="hidKensakuHoukou">
	<INPUT type="hidden" name="hidRcdNumber" value=<%= agintRcdNum %>>
	<INPUT type="hidden" name="hidMeisaiCnt" value=<%= ubound(agvalTblData,2) %>>
	<input type="hidden" name="hidFromNen" value=<%= Request("hidFromNen") %>>
    <input type="hidden" name="hidFromTuki" value=<%= Request("hidFromTuki") %>>
    <input type="hidden" name="hidFromHi" value=<%= Request("hidFromHi") %>>
    <input type="hidden" name="hidToNen" value=<%= Request("hidToNen") %>>
    <input type="hidden" name="hidToTuki" value=<%= Request("hidToTuki") %>>
    <input type="hidden" name="hidToHi" value=<%= Request("hidToHi") %>>
    <input type="hidden" name="hidSiireSaki" value=<%= Request("hidSiireSaki") %>>
    <input type="hidden" name="hidBunrui" value=<%= Request("hidBunrui") %>>
    <input type="hidden" name="hidErrSel" value=<%= Request("hidErrSel") %>>		
	
	
	</form>
	</CENTER>
	</BODY>
	</HTML>
	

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
'*  更新履歴　: 2001/03/07 Ver 001 版数を001とする  by 白石
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong>検索データはありませんでした
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
<%
end sub
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/07 Ver 001 版数を001とする  by 白石
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong>ユーザによりデータが削除されています。<BR>
						検索をやり直してください。
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
<%
end sub
function asGetSyoriMei(pCode)
'************************************************************************
'*  関数名　　: function asGetSyoriMei() 
'*  版数　　　: 001
'*  機能概要　: 処理分類名称取得
'*  引数　　　: 無し
'*  戻り値　　: 処理分類名称
'*  備考　　　:
'*  更新履歴　: 2001/03/07 Ver 001 版数を001とする  by 白石
'************************************************************************
	
	select case pCode
		case "1"
			asGetSyoriMei = "企業食材データ受信"
		case "2"
			asGetSyoriMei = "出荷データ受信"
		case "3"
			asGetSyoriMei = "支払データ送信"
		case "10"
			asGetSyoriMei = "受注データ送信（最新）"
		case "11"
			asGetSyoriMei = "受注データ送信（２）"
		case "12"
			asGetSyoriMei = "受注データ送信（３）"
		case "13"
			asGetSyoriMei = "受注データ送信（４）"
		case "14"
			asGetSyoriMei = "受注データ送信（５）"
		case else
			asGetSyoriMei = "　"
	end select
end function
function asGetSiireNm(pCode,pUser)
'************************************************************************
'*  関数名　　: function asGetSiireNm() 
'*  版数　　　: 001
'*  機能概要　:仕入先名称取得
'*  引数　　　: 無し
'*  戻り値　　: 処理分類名称
'*  備考　　　:
'*  更新履歴　: 2001/03/07 Ver 001 版数を001とする  by 白石
'************************************************************************
	Dim Kigyo

	'データベース接続
	call cfConnectDatabase
	'SQL文作成
	xStr ="select 仕入先略称 from M_仕入先" 
	xStr = xStr & " where 仕入先CD = " & pCode 
	objRS.Open xStr,objConn
	if objRS.EOF then
		asGetSiireNm = "　"
	else
		asGetSiireNm = objRS("仕入先略称")
	end if
	objRS.Close

	call cfCloseDatabase
'	ログ出力	2001/3/23 白石
	call csInsLog(0,xStr,1,ERR.NUMBER,ERR.DESCRIPTION,True)

end function
%>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>

