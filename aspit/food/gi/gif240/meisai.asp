<%@ Language=VBScript %>
<% option explicit %>
<%
Response.Buffer = TRUE 
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: デシル分析照会の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　	 :  2002/01/07 Ver 001 版数を001とする  by 宮城
'*                : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
	<script language="javascript">
	<!--
	//ブラウザの戻るボタンを無効化
		history.forward();
		var Win;
		//ｳｲﾝﾄﾞｳを閉じる
		function asWindowChk()
		{
			if (Win==null){
				return true;
			}
			if (Win.closed){
				return true;
			}else{
				Win.close();
			}
		}
	-->
	</script>
<%		
Dim agintError			'エラーコード
Dim aglngKigyoCD		'企業CD
Dim aglngTenpo			'店舗CD
Dim agintSort			'出力順
Dim agintRank			'ランク
Dim agstrSQL			'SQL
Dim agarrMeisai()		'検索結果格納配列
Dim agTemp				
Dim agintPhase			'フェイズ
Dim agintResultFlg		'検索結果
Dim agbooPrint
Dim agstrSessionID		'セッションID
Dim agstrSysDate		'作成日時
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintKensakuHoko	'検索方向
Dim agintHyojiKensu		'表示件数
Dim agMidashi
Dim agDeshiru()			'ﾃﾞｼﾙ計
Dim Fromdate
Dim Todate

	call asMain
	
Sub asMain()
'************************************************************
'ファイル名	 ：sub asmain
'版数		 ：001
'機能概要	 ：メイン処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'            : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*************************************************************
Dim apintidx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCD = Session("wk_ComCD")								'企業Cd
	aglngTenpo = Request("hidTenpo")								'店舗CD
	agintSort = Request("hidSort")									'出力順
	agintRank = Request("hidRank")									'ﾗﾝｸ
	agintPhase		= Request("hidPhase")							'フェイズ(0:遷移 2:改ページ 3:DM発行時画面情報更新)
	agintKensakuHoko = Request("hidKensakuHoukou")					'検索方向
	agintRcdNum		= cint(Request("hidRcdNumber"))					'検索開始位置
	'agintHyojiKensu = request("selKensu")							'表示件数
	agintHyojiKensu = 8
	agstrSessionID	= Request("hidSessionID")						'セッションID
	agstrSysDate	= Request("hidSysDate")							'作成日付
	agintError = 0
	
	Fromdate = left(request("hidDate"),10)
	Todate = mid(request("hidDate"),15,10)
	
    If agintPhase = 0 Then
        'データ取得時アクセスログの出力
        Call csWriteAccessLog("デシル分析詳細")
    End If

	if agintPhase = 0 then
		agintHyojiKensu = 8
		agintKensakuHoko = 0
		agintRcdNum = 0
	end if
	for apintidx = 0 to 6
		select case apintidx
		case 0
			if agintPhase = 0 then call afSerchData()
		case 1
			if agintPhase = 0 then call afInsData()
		case 2
			if agintPhase <> 0 then call afUpdData()
		case 3
			call afGetData()
		case 4
			call afGetSumData()
		case 5
			call asSetHTML
		case 6 
			'if agintPhase = 3 then afDMHakkou
		end select	
		if agintError <> 0 then
			call asErrorHTML
			exit sub
		end if
	next
	
    If agintPhase = 0 Then
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("デシル分析詳細")
    End If

end sub

function afSerchData
'************************************************************
'ファイル名	 ：sub afSerchData
'版数		 ：001
'機能概要	 ：検索処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************
Dim apTemp()
Dim apSelect
Dim apWhere
	afSerchData = false
	agstrSessionID = session.SessionID
	agstrSysDate = cfSetdatetime()				'作成日付
	
	select case agintSort
	case 0
		'if aglngTenpo <> "NOSELECT" then
		'	apSelect = "I_顧客実績.ﾃﾞｼﾙ店舗金額順位"
		'	apWhere = "I_顧客実績.ﾃﾞｼﾙ店舗金額ﾗﾝｸ"
		'else
			apSelect = "I_顧客実績.ﾃﾞｼﾙ金額順位"
			apWhere = "I_顧客実績.ﾃﾞｼﾙ金額ﾗﾝｸ"
		'end if
		agMidashi = "円"
	case 1
		'if aglngTenpo <> "NOSELECT" then
		'	apSelect = "I_顧客実績.ﾃﾞｼﾙ店舗客数順位"
		'	apWhere = "I_顧客実績.ﾃﾞｼﾙ店舗客数ﾗﾝｸ"
		'else
			apSelect = "I_顧客実績.ﾃﾞｼﾙ客数順位"
			apWhere = "I_顧客実績.ﾃﾞｼﾙ客数ﾗﾝｸ"
		'end if
		agMidashi = "人"
	case 2
		'if aglngTenpo <> "NOSELECT" then
		'	apSelect = "I_顧客実績.ﾃﾞｼﾙ店舗回数順位"
		'	apWhere = "I_顧客実績.ﾃﾞｼﾙ店舗回数ﾗﾝｸ"
		'else
			apSelect = "I_顧客実績.ﾃﾞｼﾙ回数順位"
			apWhere = "I_顧客実績.ﾃﾞｼﾙ回数ﾗﾝｸ"
		'end if
		agMidashi = "回"
	end select
	
	agstrSQL = "select '" & agstrSessionID & "','" & agstrSysDate & "',I_顧客実績.企業CD," & aglngTenpo & ",I_顧客実績.顧客CD,"
	agstrSQL = agstrSQL & " " & apSelect & ",I_顧客.氏名,I_顧客.会社名,I_顧客実績.金額,I_顧客実績.回数,"
	agstrSQL = agstrSQL & " I_顧客実績.来店人数累計,0 as DM区分 "
	agstrSQL = agstrSQL & " from I_顧客実績"
	agstrSQL = agstrSQL & " left join I_顧客"
	agstrSQL = agstrSQL & "  on I_顧客.企業CD = I_顧客実績.企業CD "
	agstrSQL = agstrSQL & " AND I_顧客.店舗CD = I_顧客実績.店舗CD"
	agstrSQL = agstrSQL & " AND I_顧客.顧客CD = I_顧客実績.顧客CD"
	agstrSQL = agstrSQL & " where I_顧客.企業CD = " & aglngKigyoCD 
	if aglngTenpo <> "NOSELECT" then
		agstrSQL = agstrSQL & " AND I_顧客実績.店舗CD = " & aglngTenpo
	end if
	agstrsql = agstrsql & " and I_顧客実績.来店日 >= '" & Fromdate & "'"
	agstrsql = agstrsql & " and I_顧客実績.来店日 <= '" & Todate & "'"
	agstrSQL = agstrSQL & " AND " & apWhere & " = " & agintRank & " order by " & apSelect 
	
	select case cfMkArraySearchData(agstrSQL,agTemp,apTemp,True)	
	case SQL_NG
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afSerchData(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gif240")
		exit function
	case SQL_DATA_NONE	
		agintError = SQL_DATA_NONE
		exit Function
	end select

	afSerchData = true
	
end function

function afInsData()
'************************************************************
'ファイル名	 ：sub afInsData
'版数		 ：001
'機能概要	 ：ワークテーブルに格納処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************
Dim apstrSQL 

	afInsData = false
		
	IF cfConnectDatabase = FALSE then
		agintError = SQL_NG
		EXIT FUNCTION
	END IF
	
	'一旦DELETE
	apstrSQL = "delete from WI_ﾃﾞｼﾙ分析 "
	apstrSQL = apstrSQL & "where SESSIONID='" & agstrSessionID & "'"
	apstrSQL = apstrSQL & "  and 作成日時='" & agstrSysDate & "'"
	select case cfExecSql(apstrSQL)
	case FALSE
		call cfCloseDatabase 
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afInsData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gif240")
		exit function
	end select
	
	apstrSQL = "insert into WI_ﾃﾞｼﾙ分析 "
	apstrSQL = apstrSQL & "(SESSIONID,作成日時,"
	apstrSQL = apstrSQL & "企業CD,店舗CD,顧客CD,順位,"
	apstrSQL = apstrSQL & "氏名,会社名,"
	apstrSQL = apstrSQL & "金額,回数,客数,DM区分) "
	agstrSQL = apstrSQL & agstrSQL
		
	select case cfExecSql(agstrSQL)
	case FALSE
		call cfCloseDatabase 
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afInsData(meisai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gif240")
		exit function
	case true	
		call cfCloseDatabase 
	end select
		
	afInsData = true
end function

function afUpdData
'************************************************************
'*ファイル名		：sub afUpdData
'*版数			：001
'*機能概要		：ワークテーブルのデータ更新
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/15 Ver 001 版数を001とする  by 宮城
'************************************************************
Dim apintKensu
Dim apintidx
Dim apintKokyakuCD
Dim apintPrint

	afUpdData = false 
	
	IF cfConnectDatabase = FALSE then
		agintError = SQL_NG
		EXIT FUNCTION
	END IF
	
	apintKensu = request("hidMeisaiKensu")
	
	for apintidx = 0 to apintKensu
		apintPrint = 0
		agbooPrint = request("chkPrint" & apintidx & "")
		apintKokyakuCD = request("hidKokyakuCD" & apintidx & "")
		
		if agbooPrint = "on" then
			apintPrint = 1
		end if
		
		'更新登録
		agstrSQL = "update WI_ﾃﾞｼﾙ分析 set DM区分 = " & apintPrint
		agstrSQL = agstrSQL & " where SESSIONID = '" & agstrSessionID & "'"
		agstrSQL = agstrSQL  &" and 作成日時 = '" & agstrSysDate &"' and 顧客CD = " & apintKokyakuCD
		
		select case cfExecSql(agstrSQL)
		case false
			call cfCloseDatabase 
			call csOutputLogTxt(err.number, "afUpdData(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gif240")
			agintError = SQL_NG
			exit function
		end select
	next

	call cfCloseDatabase 

	afUpdData = true
	
end function

function afGetSumData()
'************************************************************
'*ファイル名		：function afGetSumData
'*版数			：001
'*機能概要		：ﾃﾞｼﾙ分析結果からデータの取得
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************

	agstrsql = "select 金額" & agintRank & "計,回数" & agintRank & "計,客数" & agintRank & "計,"
	agstrsql = agstrsql &"金額総合計,回数総合計,客数総合計 from I_ﾃﾞｼﾙ分析結果 where 企業CD = " & aglngKigyocd
	'if aglngTenpo <> "NOSELECT" then
		agstrSQL = agstrSQL & " AND 店舗CD = " & aglngTenpo
	'else
	'	agstrSQL = agstrSQL & " AND 店舗CD = 0"
	'end if
	select case cfMkArraySearchData(agstrSQL,agTemp,agDeshiru,True)	
	case SQL_NG
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetSumData(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gif240")
		exit function
	case SQL_DATA_NONE	
		agintError = SQL_DATA_NONE
		exit Function
	end select
	
end function

function afGetData
'************************************************************
'*ファイル名		：function afGetData
'*版数			：001
'*機能概要		：ワークテーブルからデータ取得
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************

	afGetData = false
	agstrsql = " SELECT 顧客CD,順位,氏名,会社名,金額,回数,客数,DM区分 from WI_ﾃﾞｼﾙ分析 " & _
			   " WHERE SESSIONID = '" & agstrSessionID & "' and 作成日時= '" & agstrSysDate &"' " & _
			   " order by 順位" 

	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agarrMeisai,true)
	select case agintResultFlg
	case SQL_DATA_NONE			'データ無し処理
		agintError = SQL_DATA_NONE
		exit function
	case SQL_DATA_DEL			'他ユーザからのデータ削除時の処理
		agintError = SQL_DATA_DEL
		exit function
	case SQL_NG
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gif240")
		exit function
	end select

	afGetData = true
	
end function

sub asSetHTML
'************************************************************
'*ファイル名		：sub asSetHTML
'*版数			：001
'*機能概要		：検索結果HTML表示
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************
Dim apintidx
Dim apRuikei
Dim i
Dim apstrKouseihi
%>
	<%if agintPhase <> 3 then  %>
		<body onload="">
	<%else%>
		<body onload="parent.fraMeisai.document.frmMeisai.action='crw.asp';
			parent.fraMeisai.document.frmMeisai.target='RptFrame';
			Win = window.open('','RptFrame','toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes');
			parent.fraMeisai.frmMeisai.submit();
			parent.fraMeisai.document.frmMeisai.target='fraMeisai';
			parent.fraMeisai.document.frmMeisai.action='meisai.asp';">
	 <%end if%>
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp">
	<table><tr><td height="10px"></td></tr></table>
	<% 
	select case agintResultFlg
	'ボタン表示なし
	case BUTTON_NONE
%>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
				<TR><TD width=25%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
				<TD width=50%>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
									
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=22px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件（<% = agintRcdNum / cint(agintHyojiKensu) + 1%> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
					</TABLE>	
				</TD>
				<TD width=25%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
				</TR>
			</TABLE>			
<%
	'最後のページのときの処理
	case BUTTON_BACK
%>		
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
				<TR>
				<TD  width=25% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();"></TD>
				<TD width=50% align=center>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件 (</FONT>
								<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
								<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
									if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
										%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
									else
										%><OPTION value="<%=i%>"><%=i%></OPTION><%
									end if
								next%></SELECT>
								<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
							</TR>
					</TABLE>	
				</TD>
				<TD width=25% align=left><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
				</TR>
			</TABLE>			

<%		
	'途中のページのときの処理
	case BUTTON_BOTH
%>	
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
				<TR><TD width=25% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
				  		onclick="frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();"></TD>
				<TD width=50% align=center>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件 (</FONT>
								<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
								<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
									if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
										%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
									else
										%><OPTION value="<%=i%>"><%=i%></OPTION><%
									end if
								next%></SELECT>
								<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
							</TR>	
					</TABLE>	
				</TD>
				<TD width=25% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
					onclick="frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();"></TD></TR>
			</TABLE>			

<%	 
	'最初のページのときの処理
	case BUTTON_NEXT
%>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
				<TR><TD width=25% align=right><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
				<TD width=50% align=center>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
							<TR>			
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件 (</FONT>
								<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
								<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
									if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
										%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
									else
										%><OPTION value="<%=i%>"><%=i%></OPTION><%
									end if
								next%></SELECT>
								<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
							</TR>
					</TABLE>	
				</TD><TD width=25% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
					onclick="frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();"></TD>
				</TR>
			</TABLE>			
<%	
	end select
%>
	<table WIDTH="650px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="70px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">順位</font></td>
			<td width="100px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">氏名</font></td>
			<td width="100px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">会社名</font></td>
			<td width="80px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">金額</font></td>
			<td width="70px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">来店回数</font></td>
			<td width="80px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">客数</font></td>
			<td width="80px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">客単価</font></td>
			<td width="80px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">構成比</font></td>
			<td width="50px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">印刷<font></td>
		</tr>
		<%for apintidx = 0 to ubound(agarrMeisai,2)
		 apstrKouseihi = "0.00"%>
		<%select case agintSort	'構成比
		case 0	'金額
			if ccur(agarrMeisai(4,apintidx)) <> 0 and ccur(agDeshiru(3,0)) <> 0 then
				apstrKouseihi = cfRoundFormatNumber(ccur(agarrMeisai(4,apintidx)) / ccur(agDeshiru(3,0)) * 100,2)
			end if
		case 1	'客数
			if ccur(agarrMeisai(6,apintidx)) <> 0 and ccur(agDeshiru(5,0)) <> 0 then
				apstrKouseihi = cfRoundFormatNumber(ccur(agarrMeisai(6,apintidx)) / ccur(agDeshiru(5,0)) * 100,2)
			end if	
		case 2	'回数
			if ccur(agarrMeisai(5,apintidx)) <> 0 and ccur(agDeshiru(4,0)) <> 0 then
				apstrKouseihi = cfRoundFormatNumber(ccur(agarrMeisai(5,apintidx)) / ccur(agDeshiru(4,0)) * 100,2)
			end if
		end select%>
		<tr>
			<td width="70px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=agarrMeisai(1,apintidx)%></font></td>
			<td width="100px"align="left" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfSetSpace(agarrMeisai(2,apintidx))%></font></td>
			<td width="100px"align="left" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfSetSpace(agarrMeisai(3,apintidx))%></font></td>
			<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfChgKingaku(agarrMeisai(4,apintidx))%></font></td>
			<td width="70px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfChgKingaku(agarrMeisai(5,apintidx))%></font></td>
			<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfChgKingaku(agarrMeisai(6,apintidx))%></font></td>
			<%if clng(agarrMeisai(6,apintidx)) <> 0 and clng(agarrMeisai(4,apintidx)) <> 0 then%>
					<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfChgKingaku(cfRoundFormatNumber(clng(agarrMeisai(4,apintidx)) / clng(agarrMeisai(6,apintidx)),0))%></font></td>
			<%else%>
					<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black">0</font></td>
			<%end if%>
			<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=apstrKouseihi%>%</font></td>
			<td width="50px"align="center" bgcolor="<% = GI_TABLE_FIELD %>" >
			<%if agarrMeisai(7,apintidx) = "1" then%>
				<input type="checkbox" checked id=<%=apintidx%> name="chkPrint<%=apintidx%>">
			<%else%> 
				<input type="checkbox" id=<%=apintidx%> name="chkPrint<%=apintidx%>">
			<%end if%>
			</td>
		</tr>
		<%next%>
		<%
		apstrKouseihi = "0.00"
		select case agintSort	'構成比
		case 0	'金額
			if ccur(agDeshiru(0,0)) <> 0 and ccur(agDeshiru(3,0)) <> 0 then
				apstrKouseihi = cfRoundFormatNumber(ccur(agDeshiru(0,0)) / ccur(agDeshiru(3,0)) * 100,2)
			end if
		case 1	'客数
			if ccur(agDeshiru(2,0)) <> 0 and ccur(agDeshiru(5,0)) <> 0 then
				apstrKouseihi = cfRoundFormatNumber(ccur(agDeshiru(2,0)) / ccur(agDeshiru(5,0)) * 100,2)
			end if
		case 2	'回数
			if ccur(agDeshiru(1,0)) <> 0 and ccur(agDeshiru(4,0)) <> 0 then
				apstrKouseihi = cfRoundFormatNumber(ccur(agDeshiru(1,0)) / ccur(agDeshiru(4,0)) * 100,2)
			end if
		end select%>
		<tr height="20px">
			<td width="270px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap colspan="3"><font color="white">ランク計</font></td>
			<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=cfChgKingaku(agDeshiru(0,0))%></font></td>
			<td width="70px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=cfChgKingaku(agDeshiru(1,0))%></font></td>
			<td width="80px" align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=cfChgKingaku(agDeshiru(2,0))%></font></td>
			<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=cfChgKingaku(cfRoundFormatNumber(clng(agDeshiru(0,0)) / clng(agDeshiru(2,0)),0))%></font></td>
			<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=apstrKouseihi%>%</font></td>
			<td width="50px"align="center" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black">　<font></td>
		</tr>
		<tr height="20px">
			<td width="270px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap colspan="3"><font color="white">総計</font></td>
			<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=cfChgKingaku(agDeshiru(3,0))%></font></td>
			<td width="70px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=cfChgKingaku(agDeshiru(4,0))%></font></td>
			<td width="80px" align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=cfChgKingaku(agDeshiru(5,0))%></font></td>
			<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=cfChgKingaku(cfRoundFormatNumber(clng(agDeshiru(3,0)) / clng(agDeshiru(5,0)),0))%></font></td>
			<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black">　</font></td>
			<td width="50px"align="center" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black">　<font></td>
		</tr>
	</table>
	<table ALIGN="center" WIDTH="325px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
	<tr>
			<td WIDTH="150px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
				<font color="white">DMプリント開始位置</font>
			</td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" height="22px">
				<select name="selPrint">
					<option value="0">一段目左</option>
					<option value="1">一段目右</option>
					<option value="2">二段目左</option>
					<option value="3">二段目右</option>
					<option value="4">三段目左</option>
					<option value="5">三段目右</option>
					<option value="6">四段目左</option>
					<option value="7">四段目右</option>
					<option value="8">五段目左</option>
					<option value="9">五段目右</option>
					<option value="10">六段目左</option>
					<option value="11">六段目右</option>
				</select>
			</td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" height="22px">
			<input type="button" value="DM発行" bgcolor="<% = GI_TABLE_FIELD %>" style="WIDTH: 110px;align: center;" id="dm" name="btnReset" 
				onclick="if (parent.fraCommand.afUpdData()){}">
			</td>

		</tr>
	</table>		
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="hidTenpo" value="<% = aglngTenpo %>">
	<input type="hidden" name="hidRank" value="<% = agintRank %>">
	<INPUT type="hidden" name="hidPhase" value="2">
	<INPUT type="hidden" name="hidKensakuHoukou" value="<% = agintKensakuHoko%>">
	<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum%>">
	<INPUT type="hidden" name="selKensu" value="<% = agintHyojiKensu%>">
	<INPUT type="hidden" name="hidSysDate" value="<% = agstrSysDate%>">
	<INPUT type="hidden" name="hidSessionID" value="<% = agstrSessionID%>">
	<input type="hidden" name="hidMeisaiKensu" value="<%=ubound(agarrMeisai,2)%>">
	<input type="hidden" name="hidSort" value="<%=agintSort%>">
	<%for apintidx = 0 to ubound(agarrMeisai,2) %>
		<input type="hidden" name="hidKokyakuCD<%=apintidx%>" value="<%=agarrMeisai(0,apintidx)%>">
	<%next%>
	</form>
	</body>
	<script language="javascript">
	<!--
		function MovePage(xNum)
		{
			frmMeisai.hidKensakuHoukou.value=1;
			frmMeisai.hidPhase.value=1;		
			frmMeisai.hidRcdNumber.value=<%=agintHyojiKensu%> * (xNum - 2);
			frmMeisai.submit();
		}
		document.frmMeisai.selPrint.value=<%=request("selPrint")%>
	-->
	</script>
	</html>
<%
end sub

sub asErrorHTML()
'***********************************************
'*ファイル名   ：sub asErrorHTML
'*版数　　　　　:001
'*機能概要　　　:エラーメッセージ
'*戻り値　　　　:無し
'*備考　　　　　:
'*更新履歴　　　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'***********************************************
dim apstrMsg

	select case agintError
	case SQL_NG
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	case SQL_DATA_DEL
		apstrMsg = "他のユーザによってデータが削除されました"
	case SQL_DATA_NONE
		apstrMsg = "対象データが存在しません"
	end select

	%>
	<body onload="">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red"><strong><%=apstrMsg%></strong></font>
		</td>
	</tr>
	</table>
	</body>
	</html>
<%end sub%>