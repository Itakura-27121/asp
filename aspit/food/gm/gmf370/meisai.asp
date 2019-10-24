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
	Dim agstrTblData()			'検索結果データ
	Dim agintRcdCnt				'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintKensakuHoko		'検索方向
	Dim agstrSQL				'SQL文
	
	dim aglngGyoshaCd			'引継業者CD
	dim agstrUserId				'引継ﾕｰｻﾞID
	Dim agintUpFlg
	
	Dim aglngHyoujikensu		'明細部に表示件数

	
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
function afNextUpdateMsg()
{

	var apintCnt;

	if (frmMeisai.hidUpFlg.value==1) {
		
		if (confirm("編集されています、更新しますか？")==false){

			frmMeisai.hidUpFlg.value=0;
			afFrmInfo(0);	
			return true;

		}else{

			frmMeisai.hidUpFlg.value=1;
			afFrmInfo(0);	
			return true;
		}

	}		

	afFrmInfo(0);	
	return true;

	
}


//更新ボタン押下時のメッセージ
function afUpdateMsg()
{

	if (confirm("更新しますか？")==false){
		return false;
	}

	frmMeisai.hidUpFlg.value=2;
	afFrmInfo(0);		
	return true;
}


//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
	parent.fraUpdate.location.href="../null.asp";
}

function afFrmInfo(xFlg)
{
	if (xFlg == 0){
	//明細
		document.frmMeisai.action = "meisai.asp"
		document.frmMeisai.target = "fraMeisai"
	}
	else{
	//修正
		document.frmMeisai.action = "nyuryoku.asp"
		document.frmMeisai.target = "fraUpdate"
	}
		
	
	frmMeisai.submit();

}

var Win;
function asOpenWin(apintId,apintKigyoCd,apstrKigyoNm,apintNohinbi1,apintNohinbi2,apintNohinbi3,apintNohinbi4,apintNohinbi5,apintNohinbi6,apintNohinbi7){
	
	//次画面をオープンする
	Win = window.open("","FraPopwin","width=800,height=600,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");

	document.frmMeisai.action = "../gmf" + apintId + "/default.asp?hidKigyoCd=" + apintKigyoCd + "&hidKigyoNm=" + apstrKigyoNm + "&hidNohinbi1=" + apintNohinbi1 + "&hidNohinbi2=" + apintNohinbi2 + "&hidNohinbi3=" + apintNohinbi3 + "&hidNohinbi4=" + apintNohinbi4 + "&hidNohinbi5=" + apintNohinbi5 + "&hidNohinbi6=" + apintNohinbi6 + "&hidNohinbi7=" + apintNohinbi7
	document.frmMeisai.target = "FraPopwin"
	frmMeisai.submit();	
		
}		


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
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 大谷
'************************************************************************
	
	'検索開始レコード位置設定 
	aglngRcdNum = clng(Request("hidRcdNumber"))
	agintKensakuHoko = Request("hidKensakuHoukou")
	agintRcdCnt = 0

	'SQL文作成
	agstrSQL = "SELECT M_企業選択.企業CD, M_企業.企業略称, M_配送基本.納品日1, M_配送基本.納品日2, M_配送基本.納品日3, " _
			 & "M_配送基本.納品日4, M_配送基本.納品日5, M_配送基本.納品日6, M_配送基本.納品日7 " _
			 & "FROM (M_企業選択 LEFT JOIN M_配送基本 " _
			 & "ON (M_企業選択.仕入先CD = M_配送基本.仕入先CD) " _
			 & "AND (M_企業選択.企業CD = M_配送基本.企業CD)) " _
			 & "INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD " _
			 & "WHERE M_企業選択.仕入先CD= " & aglngGyoshaCd & " " _
			 & "ORDER BY M_企業選択.企業CD"

	
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,aglngHyoujikensu,aglngRcdNum,agintRcdCnt,agstrTblData,True)
	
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
	
	<BODY onUnload="asWindowChk();">
	
	<CENTER>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<TABLE ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0" width=720>
		<TR>

			<TD  width=20% align=right>
			<!--<TABLE ALIGN=center BORDER="1" CELLSPACING="0" CELLPADDING="0" width=100%>
			<tr><td align=center bgcolor=<% = MASTER_TABLE_TITLE %>><font color=white>納品曜日</font></td>
				<td align=center bgcolor=<% = MASTER_TABLE_FIELD %>>発注曜日</td></tr></table>--></td>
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
						onclick="{frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg();afRedraw_fraUpdate();}">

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
					  		onclick="{frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg();afRedraw_fraUpdate();}">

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
						onclick="{frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg();afRedraw_fraUpdate();}">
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
						onclick="{frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg();afRedraw_fraUpdate();}">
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
						onclick="{afUpdateMsg();afRedraw_fraUpdate();}">
					</TD>
					</TR>
				</TABLE>
					
			</TD>

		</TR>
	
	</TABLE>


	
	<!--見出し・明細部-->
	<TABLE WIDTH="730px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
			<TD width=30% height=14px align=center>
				<FONT color=white>企業名</FONT>
			</TD>
			<TD width="10%" height="14px" align=center>
				<FONT color=white>納品曜日</FONT>
			</TD>
			<TD width=6% height=14px align=center>
				<FONT color=white>日</FONT>
			</TD>
			<TD width=6% height=14px align=center>
				<FONT color=white>月</FONT>
			</TD>
			<TD width=6% height=14px align=center>
				<FONT color=white>火</FONT>
			</TD>
			<TD width=6% height=14px align=center>
				<FONT color=white>水</FONT>
			</TD>
			<TD width=6% height=14px align=center>
				<FONT color=white>木</FONT>
			</TD>
			<TD width=6% height=14px align=center>
				<FONT color=white>金</FONT>
			</TD>
			<TD width=6% height=14px align=center>
				<FONT color=white>土</FONT>
			</TD>
			<TD width=14% height=14px align=center>
				<FONT color=white>&nbsp;</FONT>
			</TD>
		</TR>
		
		<%
		apintI = 0
		Do until apintI > ubound(agstrTblData,2)
			%>
			<TR id="trDataRow<%=apintI %>" height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>
				<!--企業名-->
				<TD width=30% height=10px align=left>
					<A href="javascript:frmMeisai.hidIndex.value= <%=apintI%>;afFrmInfo(1);"><%= agstrTblData(1,apintI) %>
					</A>
				</TD>			
				<TD width="10%" height=10px align=center>
					<font color="SaddleBrown">発注曜日</font>
				</TD>
				<!--納品日1-->
				<TD width=6% height=10px align=center>
					<font id="fntNohinbi1_<%=apintI %>"><% = afSetNohinbi(agstrTblData(2,apintI)) %></font>
				</TD>
				<!--納品日2-->
				<TD width=6% height=10px align=center>
					<font id="fntNohinbi2_<%=apintI %>"><% = afSetNohinbi(agstrTblData(3,apintI)) %></font>
				</TD>

				<!--納品日3-->
				<TD width=6% height=10px align=center>
					<font id="fntNohinbi3_<%=apintI %>"><% = afSetNohinbi(agstrTblData(4,apintI)) %></font>
				</TD>

				<!--納品日4-->
				<TD width=6% height=10px align=center>
					<font id="fntNohinbi4_<%=apintI %>"><% = afSetNohinbi(agstrTblData(5,apintI)) %></font>
				</TD>
				<!--納品日5-->
				<TD width=6% height=10px align=center>
					<font id="fntNohinbi5_<%=apintI %>"><% = afSetNohinbi(agstrTblData(6,apintI)) %></font>
				</TD>
				<!--納品日6-->
				<TD width=6% height=10px align=center>
					<font id="fntNohinbi6_<%=apintI %>"><% = afSetNohinbi(agstrTblData(7,apintI)) %></font>
				</TD>
				<!--納品日7-->
				<TD width=6% height=10px align=center>
					<font id="fntNohinbi7_<%=apintI %>"><% = afSetNohinbi(agstrTblData(8,apintI)) %></font>
				</TD>
				<TD width=14% height=10px align=center>
					<INPUT type="button" value="地区へ" name=btnTenpo style="WIDTH: 45%; height:20px" width=50 
						onclick="frmMeisai.hidIndex.value= <%=apintI%>;asOpenWin(380,frmMeisai.hidKigyoCd<%=apintI%>.value,frmMeisai.hidKigyoNm<%=apintI%>.value,frmMeisai.hidNohin1_<%=apintI%>.value,frmMeisai.hidNohin2_<%=apintI%>.value,frmMeisai.hidNohin3_<%=apintI%>.value,frmMeisai.hidNohin4_<%=apintI%>.value,frmMeisai.hidNohin5_<%=apintI%>.value,frmMeisai.hidNohin6_<%=apintI%>.value,frmMeisai.hidNohin7_<%=apintI%>.value)">
					<INPUT type="button" value="店舗へ" name=btnTenpo style="WIDTH: 45%; height:20px" width=50 
						onclick="frmMeisai.hidIndex.value= <%=apintI%>;asOpenWin(390,frmMeisai.hidKigyoCd<%=apintI%>.value,frmMeisai.hidKigyoNm<%=apintI%>.value,frmMeisai.hidNohin1_<%=apintI%>.value,frmMeisai.hidNohin2_<%=apintI%>.value,frmMeisai.hidNohin3_<%=apintI%>.value,frmMeisai.hidNohin4_<%=apintI%>.value,frmMeisai.hidNohin5_<%=apintI%>.value,frmMeisai.hidNohin6_<%=apintI%>.value,frmMeisai.hidNohin7_<%=apintI%>.value)">

				</TD>
			</TR>
				
			<%
							  
			apintI = apintI + 1
		Loop
	%>
	</TABLE>

	<INPUT type="hidden" name="hidGyoshaCd"		value=<% = aglngGyoshaCd %>>
	<INPUT type="hidden" name="hidUserId"		value=<% = agstrUserId %>>
	<INPUT type="hidden" name="selKensu"		value=<% = aglngHyoujikensu %>>
	<INPUT type="hidden" name="hidKensakuHoukou">
	<INPUT type="hidden" name="hidRcdNumber"	value=<%= aglngRcdNum %>>
	<INPUT type="hidden" name="hidUpFlg"		value=0>
	<INPUT type="hidden" name="hidRecCnt"		value=<%= ubound(agstrTblData,2) %>>
	<INPUT type="hidden" name="hidIndex"		value=<% = apintI %>>

		
	<%
	for apintI=0 to ubound(agstrTblData,2)
	%>
		<INPUT type="hidden" name="hidKigyoCd<%=apintI%>"	value=<% = agstrTblData(0,apintI) %>>
		<INPUT type="hidden" name="hidKigyoNm<%=apintI%>"	value=<% = agstrTblData(1,apintI) %>>
		<INPUT type="hidden" name="hidUpdPhase<%=apintI%>"	value=0>
		<INPUT type="hidden" name="hidNohin1_<%=apintI%>"	value=<% = agstrTblData(2,apintI) %>>
		<INPUT type="hidden" name="hidNohin2_<%=apintI%>"	value=<% = agstrTblData(3,apintI) %>>
		<INPUT type="hidden" name="hidNohin3_<%=apintI%>"	value=<% = agstrTblData(4,apintI) %>>
		<INPUT type="hidden" name="hidNohin4_<%=apintI%>"	value=<% = agstrTblData(5,apintI) %>>
		<INPUT type="hidden" name="hidNohin5_<%=apintI%>"	value=<% = agstrTblData(6,apintI) %>>
		<INPUT type="hidden" name="hidNohin6_<%=apintI%>"	value=<% = agstrTblData(7,apintI) %>>
		<INPUT type="hidden" name="hidNohin7_<%=apintI%>"	value=<% = agstrTblData(8,apintI) %>>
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
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apintIndex			'ﾙｰﾌﾟｶｳﾝﾀ
Dim apintSentaku		'選択区分
Dim apintMainichi		'毎日区分
Dim apintMeisaiCnt		'明細件数
Dim apstrMeisaiData		'更新内容
Dim apUpdCnt			'更新行数

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false

	'明細件数セット
	apintMeisaiCnt = Request("hidRecCnt")
	
	apUpdCnt = -1
	for apintIndex = 0 to apintMeisaiCnt
		'未更新行は対象としない
		if Request("hidUpdPhase" & apintIndex) <> 0 then
			'明細データセット（更新フェイズ・営業所CD・日付・発注日・納品日）
			apstrMeisaiData = apstrMeisaiData & right("00000000" & Request("hidKigyoCd" & apintIndex),8) & cfSetZero(Request("hidNohin1_" & apintIndex)) & cfSetZero(Request("hidNohin2_" & apintIndex)) & cfSetZero(Request("hidNohin3_" & apintIndex)) & cfSetZero(Request("hidNohin4_" & apintIndex)) & cfSetZero(Request("hidNohin5_" & apintIndex)) & cfSetZero(Request("hidNohin6_" & apintIndex)) & cfSetZero(Request("hidNohin7_" & apintIndex)) & Request("hidUpdPhase" & apintIndex)
			apUpdCnt = apUpdCnt + 1
		end if	
	next
	

	if apUpdCnt < 0 then 
		afUpdate = true
		exit function
	end if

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
		.CommandText = "PM_配送基本更新"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)							'結果戻り値
		.Parameters.Append .CreateParameter("intShiiresakiCd",3,1,,aglngGyoshaCd)		'業者CD
		.Parameters.Append .CreateParameter("intKigyoCd",3,1,,0)						'企業CD
		.Parameters.Append .CreateParameter("varMeisaiData",200,1,500,apstrMeisaiData)	'明細データ
		.Parameters.Append .CreateParameter("intMeisaiCnt",3,1,,apUpdCnt+1)				'明細カウント
		.Parameters.Append .CreateParameter("UserID",200,1,8,agstrUserId)				'ﾕｰｻﾞｰID
	
		
		Err.number = 0

		'実行
		.Execute
		If Err.number <> 0 Then
			call asMsgHTML("更新に失敗しました","")
			exit function
		End If
		
		'戻り値により画面表示
		select case apobjCommand.Parameters("Return_Value").Value
		case 100
		'仕入先マスタにデータナシ
			call asMsgHTML("ユーザーにより企業選択マスタのデータが削除されています。","検索をやり直してください。")
			exit function

		end select
	End With

	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing
	
	'DB接続解除
	call cfCloseDatabase

	afUpdate=true
	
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
