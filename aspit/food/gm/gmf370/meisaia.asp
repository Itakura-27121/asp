<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 大谷
'************************************************************************

	Dim aglngRcdNum				'レコードナンバー
	Dim agstrTblData()			'表示用データ
	Dim agstrData()				'検索結果データ
	Dim agintRcdCnt				'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintKensakuHoko		'検索方向
	Dim agstrSQL				'SQL文
	
	dim aglngGyoshaCd			'引継業者CD
	dim agstrUserId				'引継ﾕｰｻﾞID
	Dim agintUpFlg
	
	Dim aglngHyoujikensu		'明細部に表示件数

	Dim agstrSentaku			'地区・店舗選択ﾌﾗｸﾞ
	Dim agstrKigyoCd			'企業ｺｰﾄﾞ(M_配送基本更新の場合は0が入っている)
	

	'色定数
	Const COLOR_KIGYO = "#ffb466"
	Const COLOR_TIKU  = "#ffcd95"
	Const COLOR_HEAD  = "#cc3300"

%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg(apstrSentaku)
{
	var apintCnt;

	if (frmMeisai.hidUpFlg.value==1) {
		
		if (confirm("編集されています、更新しますか？")==false){

			frmMeisai.hidUpFlg.value=0;

		}else{
			frmMeisai.hidUpFlg.value=1;
		}

	}		

	frmMeisai.hidSentaku.value=apstrSentaku;
	afFrmInfo(0,apstrSentaku);	
	return true;
	
}

//更新ボタン押下時のメッセージ
//ｵﾌﾟｼｮﾝ選択ﾌﾗｸﾞ(apstrSentaku)
function afUpdateMsg(apstrSentaku)
{

	if (confirm("更新しますか？")==false){
		return false;
	}

	frmMeisai.hidUpFlg.value=2;
	afFrmInfo(0,apstrSentaku);	
	return true;
}


//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
	parent.fraUpdate.location.href="../null.asp";
}

function afFrmInfo(xFlg,apstrSentaku)
{
	if (xFlg == 0){
	//明細
		//ﾃﾞﾌｫﾙﾄ以外
		if ((apstrSentaku=='2')||(apstrSentaku=='3')||(apstrSentaku=='4')){
			document.frmMeisai.action = "meisaiA.asp"
		}else{	
		//ﾃﾞﾌｫﾙﾄ
			document.frmMeisai.action = "meisai.asp"
		}
		document.frmMeisai.target = "fraMeisai"
	}
	else{
	//修正
		document.frmMeisai.action = "nyuryoku.asp"
		document.frmMeisai.target = "fraUpdate"
	}
		
	
	frmMeisai.submit();

}

-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************


	'セッションチェック
	if not cfSessionChk then exit sub

	aglngGyoshaCd	 = ccur(Request("hidGyoshaCd"))	'引継業者CD
	agstrUserId		 = Request("hidUserId")			'引継ﾕｰｻﾞID
	aglngHyoujikensu = Request("selKensu")			'引継明細部表示件数
	agintUpFlg		 = Request("hidUpFlg")
	
	agstrSentaku     = Request("hidSentaku")
	agstrKigyoCd	 = Request("selKigyo")
	
	'検索開始レコード位置設定 
	aglngRcdNum = clng(Request("hidRcdNumber"))
	agintKensakuHoko = Request("hidKensakuHoukou")
	agintRcdCnt = 0

	select case agintUpFlg
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'明細表示
		call afGetData
	
	'◆前へ・次へボタンで更新あり	
	case "1"
		'①データ更新
		if (afUpdate=false) then exit sub
		'②明細表示
		call afGetData
		
	
	'◆更新ボタン
	case "2"
		'①データ更新
		if (afUpdate=false) then exit sub
		'②更新終了のHTML表示
		call asMsgHTML("更新が終了しました","")

	end select
	

End sub
%>

<%
Sub afGetData()
'************************************************************************
'*  関数名　　: Sub afGetData() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2000/04/25 Ver 002 企業絞込み追加  by 林田
'************************************************************************
	
	if agstrSentaku = "2" then
		agstrSQL = " SELECT" & _
				   " WK_全体.企業CD,WK_全体.企業略称" & _
				   ",M_配送基本.納品日1,M_配送基本.納品日2" & _
				   ",M_配送基本.納品日3,M_配送基本.納品日4" & _
				   ",M_配送基本.納品日5,M_配送基本.納品日6" & _
				   ",M_配送基本.納品日7" & _
				   ",WK_全体.地区CD,WK_全体.地区名称" & _
				   ",M_配送基本地区.納品日1,M_配送基本地区.納品日2" & _
				   ",M_配送基本地区.納品日3,M_配送基本地区.納品日4" & _
				   ",M_配送基本地区.納品日5,M_配送基本地区.納品日6" & _
				   ",M_配送基本地区.納品日7" & _
				   " FROM (" & _
				   " (SELECT" & _
				   " M_企業選択.仕入先CD" & _
				   ",M_企業.企業CD,M_企業.企業略称" & _
				   ",M_地区.地区CD,M_地区.地区名称" & _
				   " FROM (M_企業 LEFT JOIN M_地区 ON" & _
				   " M_企業.企業CD = M_地区.企業CD) RIGHT JOIN M_企業選択 ON" & _
				   " M_企業.企業CD = M_企業選択.企業CD" & _
				   " WHERE M_企業選択.仕入先CD=" & aglngGyoshaCd & _
				   " ) AS WK_全体 LEFT JOIN M_配送基本 ON" & _
				   " (WK_全体.企業CD = M_配送基本.企業CD) AND (WK_全体.仕入先CD = M_配送基本.仕入先CD))" & _
				   " LEFT JOIN M_配送基本地区 ON" & _
				   " (WK_全体.仕入先CD = M_配送基本地区.仕入先CD) AND (WK_全体.企業CD = M_配送基本地区.企業CD) AND" & _
				   " (WK_全体.地区CD = M_配送基本地区.地区CD)" & _
				   " WHERE WK_全体.仕入先CD= " & aglngGyoshaCd

		'企業が選択されているときは、選択された企業のみ表示する
		if agstrKigyoCd<>"NOSELECT" then
			agstrSQL = agstrSQL & "AND WK_全体.企業CD=" & agstrKigyoCd
		end if

		'SQL文作成
		agstrSQL = agstrSQL & " ORDER BY WK_全体.企業CD,WK_全体.地区CD"
	else
		agstrSQL = " SELECT" & _
				   " WK_全体.企業CD,WK_全体.企業略称" & _
				   ",M_配送基本.納品日1,M_配送基本.納品日2" & _
				   ",M_配送基本.納品日3,M_配送基本.納品日4" & _
				   ",M_配送基本.納品日5,M_配送基本.納品日6" & _
				   ",M_配送基本.納品日7" & _
				   ",WK_全体.地区CD,WK_全体.地区名称" & _
				   ",M_配送基本地区.納品日1,M_配送基本地区.納品日2" & _
				   ",M_配送基本地区.納品日3,M_配送基本地区.納品日4" & _
				   ",M_配送基本地区.納品日5,M_配送基本地区.納品日6" & _
				   ",M_配送基本地区.納品日7" & _
				   ",WK_全体.店舗CD,WK_全体.店舗名称" & _
				   ",M_配送基本店舗.納品日1,M_配送基本店舗.納品日2" & _
				   ",M_配送基本店舗.納品日3,M_配送基本店舗.納品日4" & _
				   ",M_配送基本店舗.納品日5,M_配送基本店舗.納品日6" & _
				   ",M_配送基本店舗.納品日7" & _
				   " FROM ((" & _
				   " (SELECT" & _
				   " M_企業選択.仕入先CD" & _
				   ",M_企業.企業CD,M_企業.企業略称" & _
				   ",M_地区.地区CD, M_地区.地区名称" & _
				   ",M_店舗.店舗CD, M_店舗.店舗名称" & _
				   " FROM ((M_企業 LEFT JOIN M_地区 ON" & _
				   " M_企業.企業CD = M_地区.企業CD) RIGHT JOIN M_企業選択 ON" & _
				   " M_企業.企業CD = M_企業選択.企業CD)" & _
				   " LEFT JOIN M_店舗 ON" & _
				   " (M_地区.地区CD = M_店舗.地区CD) AND (M_地区.企業CD = M_店舗.企業CD)" & _
				   " WHERE M_企業選択.仕入先CD=" & aglngGyoshaCd & _
				   " ) AS WK_全体 LEFT JOIN M_配送基本 ON" & _
				   " (WK_全体.仕入先CD = M_配送基本.仕入先CD) AND (WK_全体.企業CD = M_配送基本.企業CD))" & _
				   " LEFT JOIN M_配送基本地区 ON" & _
				   " (WK_全体.地区CD = M_配送基本地区.地区CD) AND (WK_全体.企業CD = M_配送基本地区.企業CD) AND" & _
				   " (WK_全体.仕入先CD = M_配送基本地区.仕入先CD))" & _
				   " LEFT JOIN M_配送基本店舗 ON" & _
				   " (WK_全体.店舗CD = M_配送基本店舗.店舗CD) AND (WK_全体.企業CD = M_配送基本店舗.企業CD) AND" & _
				   " (WK_全体.仕入先CD = M_配送基本店舗.仕入先CD)" & _
				   " WHERE WK_全体.仕入先CD= " & aglngGyoshaCd

		'企業が選択されているときは、選択された企業のみ表示する
		if agstrKigyoCd<>"NOSELECT" then
			agstrSQL = agstrSQL & " AND WK_全体.企業CD=" & agstrKigyoCd
		end if

		'SQL文作成
		agstrSQL = agstrSQL & " ORDER BY WK_全体.企業CD,WK_全体.地区CD,WK_全体.店舗CD"
	End if

	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,aglngHyoujikensu,aglngRcdNum,agintRcdCnt,agstrData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
		call asMsgHTML("企業選択マスタが登録されていません","")
		exit sub
	
	case SQL_DATA_DEL
	'データ無し処理 
		call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")
		exit sub

	case SQL_NG
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		exit sub
	
	case else
	'HTML文作成
		call asGetData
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
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 大谷
'************************************************************************

Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ


		
	'HTML作成
	%>
	
	<BODY>
	
	<CENTER>
	<form action="meisaiA.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width="720">
		<TR>

			<TD  width=20% align=right></td>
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
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=20px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = aglngRcdNum / cint(aglngHyoujikensu) + 1%> / <% = (agintRcdCnt + cint(aglngHyoujikensu) - 1) \ cint(aglngHyoujikensu) %>ページ）
									</FONT>
								</TD>
								</TR>		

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
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px;height:20px"
						onclick="{frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg(<% = agstrSentaku %>);afRedraw_fraUpdate();}">

					</TD>

					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=20px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = aglngRcdNum / cint(aglngHyoujikensu) + 1%> / <% = (agintRcdCnt + cint(aglngHyoujikensu) - 1) \ cint(aglngHyoujikensu) %>ページ）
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
					<TD  width=25% align=right>
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px;height:20px" 
					  		onclick="{frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg(<% = agstrSentaku %>);afRedraw_fraUpdate();}">

					</TD>

					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=20px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = aglngRcdNum / cint(aglngHyoujikensu) + 1%> / <% = (agintRcdCnt + cint(aglngHyoujikensu) - 1) \ cint(aglngHyoujikensu) %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px;height:20px"  
						onclick="{frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg(<% = agstrSentaku %>);afRedraw_fraUpdate();}">
					</TD>
					</TR>
				</TABLE>			

<%	 
		'最初のページのときの処理
		case BUTTON_NEXT
%>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR>
					<TD  width=25% align=right>
						<LABEL style="WIDTH: 75px" width=75>
						</LABEL>
					</TD>
					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>			
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=20px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = aglngRcdNum / cint(aglngHyoujikensu) + 1%> / <% = (agintRcdCnt + cint(aglngHyoujikensu) - 1) \ cint(aglngHyoujikensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px;height:20px" 
						onclick="{frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg(<% = agstrSentaku %>);afRedraw_fraUpdate();}">
					</TD>
					</TR>
				</TABLE>			
<%	
		end select
%>

			</TD>

			<TD width=20% align=right>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0">
					<TR>
					<TD>
						<INPUT type="button" value="更新" name=btnUp style="WIDTH: 75px ;height:20px" width=75 
						onclick="{afUpdateMsg(<%=agstrSentaku%>);afRedraw_fraUpdate();}">
					</TD>
					</TR>
				</TABLE>
					
			</TD>

		</TR>
	
	</TABLE>

	<!--見出し・明細部-->
	<TABLE WIDTH="720px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<!--全体ﾍｯﾀﾞｰ-->
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
			<TD width="38%" height=14 align="center" colspan="4">
				<FONT color=white>名称</FONT>
			</TD>
			<TD width="8%" height="14px" align="center">
				<FONT color=white>納品曜日</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>日</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>月</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>火</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>水</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>木</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>金</FONT>
			</TD>
			<TD width="7%" height="14px" align="center">
				<FONT color=white>土</FONT>
			</TD>
		</TR>

	<%'明細部作成
		call asEditSentakuMeisai
	%>
	

	<INPUT type="hidden" name="hidGyoshaCd"		value=<% = aglngGyoshaCd %>>
	<INPUT type="hidden" name="hidUserId"		value=<% = agstrUserId %>>
	<INPUT type="hidden" name="selKensu"		value=<% = aglngHyoujikensu %>>
	<INPUT type="hidden" name="hidKensakuHoukou">
	<INPUT type="hidden" name="hidRcdNumber"	value=<%= aglngRcdNum %>>
	<INPUT type="hidden" name="hidUpFlg"		value=0>
	<INPUT type="hidden" name="hidRecCnt"		value=<%= ubound(agstrTblData,2) %>>
	<INPUT type="hidden" name="hidIndex"		value=<% = apintI %>>
	<!--企業選択-->
	<INPUT type="hidden" name="selKigyo"		value=<% = Request("selKigyo") %>>
	<!--地区・店舗選択ﾌﾗｸﾞ-->
	<INPUT type="hidden" name="hidSentaku"		value=<% = agstrSentaku %>>

		
	<%
	for apintI=0 to ubound(agstrTblData,2)
	%>
		<!--更新区分(M_配送基本・M_配送基本地区・M_配送基本店舗)-->
		<INPUT type="hidden" name="hidKBN<%=apintI%>"	    value=<% = agstrTblData(0,apintI) %>>
		<INPUT type="hidden" name="hidKigyoCd<%=apintI%>"	value=<% = agstrTblData(1,apintI) %>>
		<INPUT type="hidden" name="hidKigyoNm<%=apintI%>"	value='<% = agstrTblData(2,apintI) %>'>
		<INPUT type="hidden" name="hidTikuCd<%=apintI%>"	value=<% = agstrTblData(1,apintI) %>>
		<INPUT type="hidden" name="hidTenpoCd<%=apintI%>"	value=<% = agstrTblData(1,apintI) %>>
		<INPUT type="hidden" name="hidUpdPhase<%=apintI%>"	value=0>
		<INPUT type="hidden" name="hidNohin1_<%=apintI%>"	value=<% = agstrTblData(3,apintI) %>>
		<INPUT type="hidden" name="hidNohin2_<%=apintI%>"	value=<% = agstrTblData(4,apintI) %>>
		<INPUT type="hidden" name="hidNohin3_<%=apintI%>"	value=<% = agstrTblData(5,apintI) %>>
		<INPUT type="hidden" name="hidNohin4_<%=apintI%>"	value=<% = agstrTblData(6,apintI) %>>
		<INPUT type="hidden" name="hidNohin5_<%=apintI%>"	value=<% = agstrTblData(7,apintI) %>>
		<INPUT type="hidden" name="hidNohin6_<%=apintI%>"	value=<% = agstrTblData(8,apintI) %>>
		<INPUT type="hidden" name="hidNohin7_<%=apintI%>"	value=<% = agstrTblData(9,apintI) %>>
	<%
	next
	%>
	
	</form>
	
	</CENTER>
	
	</BODY>
	

	</HTML>

<%
end sub
%>

<%
Sub asEditSentakuMeisai()
'************************************************************************
'*  関数名　　: Sub asEditSentakuMeisai() 
'*  版数　　　: 001
'*  機能概要　: 選択明細作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/04/26 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apintI	'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintColor
Dim apstrMeisyo
Dim apintRow

	

	For apintI = 0 to ubound(agstrTblData,2)

		Select Case agstrTblData(0,apintI)
		'店舗
		Case "1"
			apintColor = MASTER_TABLE_FIELD
			apintRow = agstrTblData(10,apintI)
			apstrMeisyo = "店舗"
		'地区
		Case "2"
			apintColor = COLOR_TIKU
			apintRow = agstrTblData(10,apintI)
			apstrMeisyo = "地区"
		'企業
		Case "3"
			apintColor = COLOR_KIGYO
			apintRow = agstrTblData(10,apintI)
			apstrMeisyo = "企業"
		End Select
		%>

		<TR id="trDataRow<%=apintI %>" height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>

			<% if agstrTblData(10,apintI)<>"-1" then %>

				<TD width="5%" height="10px" align="center" 
					bgcolor="<% = apintColor %>" rowspan="<%=apintRow%>">
					<FONT color="<%=COLOR_HEAD%>"><%=apstrMeisyo%></FONT>
				</TD>

			<% end if %>

			<!--企業名-->
			<TD width="38%" height=10px align=left colspan="3" bgcolor="<%=apintColor%>">
				<A href="javascript:frmMeisai.hidIndex.value= <%=apintI%>;afFrmInfo(1);"><%= agstrTblData(2,apintI) %>
				</A>
			</TD>			

			<TD width="8%" height="14px" align="center" bgcolor="<%=apintColor%>">
				<FONT color="SaddleBrown">発注曜日</FONT>
			</TD>

			<!--納品日1-->
			<TD width="7%" height="10px" align="center" bgcolor="<%=apintColor%>">
				<font id="fntNohinbi1_<%=apintI %>"><% = afSetNohinbi(agstrTblData(3,apintI)) %></font>
			</TD>
			<!--納品日2-->
			<TD width="7%" height="10px" align="center" bgcolor="<%=apintColor%>">
				<font id="fntNohinbi2_<%=apintI %>"><% = afSetNohinbi(agstrTblData(4,apintI)) %></font>
			</TD>
			<!--納品日3-->
			<TD width="7%" height="10px" align="center" bgcolor="<%=apintColor%>">
				<font id="fntNohinbi3_<%=apintI %>"><% = afSetNohinbi(agstrTblData(5,apintI)) %></font>
			</TD>
			<!--納品日4-->
			<TD width="7%" height="10px" align="center" bgcolor="<%=apintColor%>">
				<font id="fntNohinbi4_<%=apintI %>"><% = afSetNohinbi(agstrTblData(6,apintI)) %></font>
			</TD>
			<!--納品日5-->
			<TD width="7%" height="10px" align="center" bgcolor="<%=apintColor%>">
				<font id="fntNohinbi5_<%=apintI %>"><% = afSetNohinbi(agstrTblData(7,apintI)) %></font>
			</TD>
			<!--納品日6-->
			<TD width="7%" height="10px" align="center" bgcolor="<%=apintColor%>">
				<font id="fntNohinbi6_<%=apintI %>"><% = afSetNohinbi(agstrTblData(8,apintI)) %></font>
			</TD>
			<!--納品日7-->
			<TD width="7%" height="10px" align="center" bgcolor="<%=apintColor%>">
				<font id="fntNohinbi7_<%=apintI %>"><% = afSetNohinbi(agstrTblData(9,apintI)) %></font>
			</TD>
		</TR>
				
		<%

	Next

end sub
%>

<%
function afUpdate()
'******************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/04/26 Ver 002 ｽﾄｱﾄﾞの処理を別ﾌｧﾝｸｼｮﾝに出しました  by 林田
'******************************************************************************

Dim apintIndex				'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintSentaku			'選択区分
Dim apintMeisaiCnt			'明細件数
Dim apstrMeisaiDataTenpo	'更新内容(店舗)
Dim apUpdCntTenpo			'更新行数(店舗)
Dim apstrMeisaiDataTiku		'更新内容(地区)
Dim apUpdCntTiku			'更新行数(地区)
Dim apstrMeisaiDataKigyo	'更新内容(企業)
Dim apUpdCntKigyo			'更新行数(企業)

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false

	'明細件数セット
	apintMeisaiCnt = Request("hidRecCnt")
	
	apUpdCntTenpo = -1
	apUpdCntTiku  = -1
	apUpdCntKigyo = -1
	
	apstrMeisaiDataTenpo = ""
	apstrMeisaiDataTiku = ""
	apstrMeisaiDataKigyo = ""
	
	for apintIndex = 0 to apintMeisaiCnt
		'未更新行は対象としない
		if Request("hidUpdPhase" & apintIndex) <> 0 then
			Select Case Request("hidKBN" & apintIndex)
			Case "1"
				'M_配送基本店舗
				'明細ﾃﾞｰﾀｾｯﾄ（営業所CD・納品日１～７・更新ﾌｪｲｽﾞ）
				apstrMeisaiDataTenpo = apstrMeisaiDataTenpo & right("0000" & Request("hidTenpoCd" & apintIndex),4) & cfSetZero(Request("hidNohin1_" & apintIndex)) & cfSetZero(Request("hidNohin2_" & apintIndex)) & cfSetZero(Request("hidNohin3_" & apintIndex)) & cfSetZero(Request("hidNohin4_" & apintIndex)) & cfSetZero(Request("hidNohin5_" & apintIndex)) & cfSetZero(Request("hidNohin6_" & apintIndex)) & cfSetZero(Request("hidNohin7_" & apintIndex)) & Request("hidUpdPhase" & apintIndex)
				apUpdCntTenpo = apUpdCntTenpo + 1
			Case "2"
				'M_配送基本地区
				'明細ﾃﾞｰﾀｾｯﾄ（営業所CD・納品日１～７・更新ﾌｪｲｽﾞ）
				apstrMeisaiDataTiku = apstrMeisaiDataTiku & right("0000" & Request("hidTikuCd" & apintIndex),4) & cfSetZero(Request("hidNohin1_" & apintIndex)) & cfSetZero(Request("hidNohin2_" & apintIndex)) & cfSetZero(Request("hidNohin3_" & apintIndex)) & cfSetZero(Request("hidNohin4_" & apintIndex)) & cfSetZero(Request("hidNohin5_" & apintIndex)) & cfSetZero(Request("hidNohin6_" & apintIndex)) & cfSetZero(Request("hidNohin7_" & apintIndex)) & Request("hidUpdPhase" & apintIndex)
				apUpdCntTiku = apUpdCntTiku + 1
			Case "3"
				'M_配送基本
				'明細ﾃﾞｰﾀｾｯﾄ（営業所CD・納品日１～７・更新ﾌｪｲｽﾞ）
				apstrMeisaiDataKigyo = apstrMeisaiDataKigyo & right("00000000" & Request("hidKigyoCd" & apintIndex),8) & cfSetZero(Request("hidNohin1_" & apintIndex)) & cfSetZero(Request("hidNohin2_" & apintIndex)) & cfSetZero(Request("hidNohin3_" & apintIndex)) & cfSetZero(Request("hidNohin4_" & apintIndex)) & cfSetZero(Request("hidNohin5_" & apintIndex)) & cfSetZero(Request("hidNohin6_" & apintIndex)) & cfSetZero(Request("hidNohin7_" & apintIndex)) & Request("hidUpdPhase" & apintIndex)
				apUpdCntKigyo = apUpdCntKigyo + 1
			End Select
		end if	
	next
	
	'店舗・地区・企業に更新明細がない場合は処理を抜ける
	if (apUpdCntTenpo < 0) and (apUpdCntTiku < 0) and (apUpdCntKigyo < 0) then 
		afUpdate = true
		exit function
	end if

	if agstrKigyoCd ="NOSELECT" then
		agstrKigyoCd = 0
	end if	
	
	'企業分更新
	if apUpdCntKigyo >= 0 then
		if afMasterKousin(apstrMeisaiDataKigyo,apUpdCntKigyo,"PM_配送基本更新") = false then exit function
	end if

	'地区分更新
	if apUpdCntTiku >= 0 then
		if afMasterKousin(apstrMeisaiDataTiku,apUpdCntTiku,"PM_配送基本地区更新") = false then exit function
	end if

	'店舗分更新
	if apUpdCntTenpo >= 0 then
		if afMasterKousin(apstrMeisaiDataTenpo,apUpdCntTenpo,"PM_配送基本店舗更新") = false then exit function
	end if

	afUpdate=true
	
end function
%>

<%
function afMasterKousin(apstrMeisaiData,apUpdCnt,apstrName)
'************************************************************************
'*  関数名　　: function afMasterKousin()
'*  版数　　　: 001
'*  機能概要　: 更新処理(ｽﾄｱﾄﾞﾌﾟﾛｼｰｼﾞｬ内)
'*  引数　　　: apstrMeisaiData(IN):明細ﾃﾞｰﾀ
'*  　　　　　: apUpdCnt(IN):明細ｶｳﾝﾄ
'*  　　　　　: apstrName(IN):ｽﾄｱﾄﾞﾌﾟﾛｼｰｼﾞｬ名
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2001/04/26 Ver 001 版数を001とする  by 林田
'************************************************************************
Dim apobjCommand		'ｺﾏﾝﾄﾞ

	afMasterKousin=true

	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'M_配送基本更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = apstrName
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)							'結果戻り値
		.Parameters.Append .CreateParameter("intShiiresakiCd",3,1,,aglngGyoshaCd)		'業者CD
		.Parameters.Append .CreateParameter("intKigyoCd",3,1,,agstrKigyoCd)				'企業CD
		.Parameters.Append .CreateParameter("varMeisaiData",200,1,500,apstrMeisaiData)	'明細データ
		.Parameters.Append .CreateParameter("intMeisaiCnt",3,1,,clng(apUpdCnt)+1)		'明細カウント
		.Parameters.Append .CreateParameter("UserID",200,1,8,agstrUserId)				'ﾕｰｻﾞｰID
		
		Err.number = 0

		'実行
		.Execute
		If Err.number <> 0 Then
			call asMsgHTML("更新に失敗しました","")
			afMasterKousin=false
		End If
		
		'戻り値により画面表示
		select case apobjCommand.Parameters("Return_Value").Value
		case 100
		'仕入先マスタにデータナシ
			call asMsgHTML("ユーザーにより企業選択マスタのデータが削除されています。","検索をやり直してください。")
			afMasterKousin=false
		end select
	End With

	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing
	
	'DB接続解除
	call cfCloseDatabase

end function
%>

<%
function afSetNohinbi(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: apintNohinbi
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	select case apintNohinbi
	case "1"
	    afSetNohinbi = "日"
	case "2"
	    afSetNohinbi = "月"
	case "3"
	    afSetNohinbi = "火"
	case "4"
	    afSetNohinbi = "水"
	case "5"
	    afSetNohinbi = "木"
	case "6"
	    afSetNohinbi = "金"
	case "7"
	    afSetNohinbi = "土"
	case else
	    afSetNohinbi = "　"
	end select

end function
%>

<%
Sub asGetData()
'************************************************************************
'*  関数名　　: Sub asGetData() 
'*  版数　　　: 001
'*  機能概要　: 抽出したﾃﾞｰﾀを表示用変数に作りかえる
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/07 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintI			'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apintCounter	'ﾙｰﾌﾟｶｳﾝﾀ
	Dim aplngKigyo		'企業判定用
	Dim aplngTiku		'地区判定用
	Dim aplngRow		'ROWSPAN用変数
	
	'*******************************************************
	'*	配列の中身
	'*		企業・地区・店舗ﾌﾗｸﾞ,納品日1～7,rowspan用件数
	'*******************************************************

	aplngKigyo = 9999
	aplngTiku = 9999
	apintCounter = 0

	For apintIndex = 0 to ubound(agstrData,2)

		'企業
		if clng(aplngKigyo) <> clng(agstrData(0,apintIndex)) then
			aplngKigyo = agstrData(0,apintIndex)
			Redim Preserve agstrTblData(10,apintCounter)
			agstrTblData(0,apintCounter) = "3"
			agstrTblData(10,apintCounter) = "0"
			'企業ﾃﾞｰﾀを配列に格納する
			For apintI = 0 to 8
				agstrTblData(cint(apintI)+1,apintCounter) = agstrData(apintI,apintIndex)
			Next
		end if
	
		'地区
		if agstrSentaku <> "3" then
			if isnull(agstrData(9,apintIndex)) = false then
				if clng(aplngTiku) <> clng(agstrData(9,apintIndex)) then
					aplngTiku = agstrData(9,apintIndex)
					apintCounter = clng(apintCounter) + 1
					Redim Preserve agstrTblData(10,apintCounter)
					agstrTblData(0,apintCounter) = "2"
					agstrTblData(10,apintCounter) = "0"
					'地区ﾃﾞｰﾀを配列に格納する
					For apintI = 9 to 17
						agstrTblData(cint(apintI)-8,apintCounter) = agstrData(apintI,apintIndex)
					Next
				end if
			end if
		end if

		'店舗
		if agstrSentaku <> "2" then
			if isnull(agstrData(18,apintIndex)) = false then
				apintCounter = clng(apintCounter) + 1
				Redim Preserve agstrTblData(10,apintCounter)
				agstrTblData(0,apintCounter) = "1"
				agstrTblData(10,apintCounter) = "0"
				'店舗ﾃﾞｰﾀを配列に格納する
				For apintI = 18 to 26
					agstrTblData(cint(apintI)-17,apintCounter) = agstrData(apintI,apintIndex)
				Next
			end if
		end if

	Next


	'*********************************************************
	' これよりROWSPANのための件数をｶｳﾝﾄし、配列に格納します
	'*********************************************************

	'初期ｾｯﾄ
	aplngRow = -1
	apintCounter = 0
	apintI = 0

	For apintIndex = 0 to ubound(agstrTblData,2)

		'企業・地区・店舗が変わるとき
		if clng(aplngRow) <> clng(agstrTblData(0,apintIndex)) then
			aplngRow = agstrTblData(0,apintIndex)
			if apintCounter <> 0 then
				'企業・地区・店舗の頭にｶｳﾝﾄされた件数を格納する
				agstrTblData(10,apintI) = clng(apintCounter) + 1
				'ｲﾝﾃﾞｯｸｽｸﾘｱ
				apintI = 0
			end if
			'ｶｳﾝﾀｰｸﾘｱ
			apintCounter = 0
		else
			'企業・地区・店舗が変化しないとき(ｶｳﾝﾀｰを増やす)
			if apintCounter = 0 then
				apintI = clng(apintIndex) - 1
			end if
			'判定用に-1を入れる
			agstrTblData(10,apintIndex) = -1
			apintCounter = clng(apintCounter) + 1
		end if
	
	Next

	'変化したあと配列の終わりだった場合対応
	if apintCounter <> "0" then
		agstrTblData(10,apintI) = clng(apintCounter) + 1
	end if

end sub
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'HTML作成
	%>
	<BODY onload="afRedraw_fraUpdate();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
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
%>
