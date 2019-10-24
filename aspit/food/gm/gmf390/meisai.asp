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
Dim agintKigyoCd			'企業CD
	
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

//納品日の曜日名を取得
function afChangeYobi(apintNohinbi){
	
	switch (apintNohinbi) {
	case 0:
	    return ("　");
	    break;
	case 1:
	    return ("日");
	    break;
	case 2:
	    return ("月");
	    break;
	case 3:
	    return ("火");
	    break;
	case 4:
	    return ("水");
	    break;
	case 5:
	    return ("木");
	    break;
	case 6:
	    return ("金");
	    break;
	case 7:
	    return ("土");
	    break;
	}

}



var agstrMkHtml = new Array();
var aglngCnt = -1;
//明細追加(画面)
function afAddMeisai(aplngTenpoCd,apstrTenpoNm,apintNohinbi1,apintNohinbi2,apintNohinbi3,apintNohinbi4,apintNohinbi5,apintNohinbi6,apintNohinbi7,apRecCnt)
{
	var aplngNewRecCnt = Number(apRecCnt) + 1;
	
	aglngCnt = aglngCnt + 1;

	var htmlstr;
	var apintI;
	var apstrTotalHtml = "";
	

	htmlstr = "<TABLE WIDTH='700px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='1' ";
	htmlstr = htmlstr + "bgcolor='<% = MASTER_TABLE_FIELD %>' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>";
	
	htmlstr = htmlstr + "<tr id='trDataRow" + aplngNewRecCnt + "' height='10px'>";
	htmlstr = htmlstr + "<td width='34%' height='10px' ALIGN='left'>";
	htmlstr = htmlstr + "<A href='javascript:frmMeisai.hidIndex.value=" + aplngNewRecCnt + ";frmMeisai.hidUpdPhase" + aplngNewRecCnt + ".value=2;afFrmInfo(1);'>" + apstrTenpoNm + "</A></td>";

	htmlstr = htmlstr + "<td width='10%' ALIGN='center'>";
	htmlstr = htmlstr + "<font color='SaddleBrown'>発注曜日</font></td>";

	htmlstr = htmlstr + "<td width='8%' height='10px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi1_" + aplngNewRecCnt + "'>" + afChangeYobi(apintNohinbi1) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' height='10px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi2_" + aplngNewRecCnt + "'>" + afChangeYobi(apintNohinbi2) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' height='10px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi3_" + aplngNewRecCnt + "'>" + afChangeYobi(apintNohinbi3) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' height='10px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi4_" + aplngNewRecCnt + "'>" + afChangeYobi(apintNohinbi4) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' height='10px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi5_" + aplngNewRecCnt + "'>" + afChangeYobi(apintNohinbi5) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' height='10px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi6_" + aplngNewRecCnt + "'>" + afChangeYobi(apintNohinbi6) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' height='10px' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi7_" + aplngNewRecCnt + "'>" + afChangeYobi(apintNohinbi7) + "</font></td>";
	htmlstr = htmlstr + "</tr>";


	htmlstr = htmlstr + "</TABLE>";

	htmlstr = htmlstr + "<INPUT type='hidden' name='hidAddRowNo" + aplngNewRecCnt + "' value=" + aglngCnt + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidTenpoCd"  + aplngNewRecCnt + "' value=" + aplngTenpoCd + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidTenpoNm"  + aplngNewRecCnt + "' value='" + apstrTenpoNm + "'>";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidUpdPhase" + aplngNewRecCnt + "' value=1>";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin1_"  + aplngNewRecCnt + "' value=" + apintNohinbi1 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin2_"  + aplngNewRecCnt + "' value=" + apintNohinbi2 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin3_"  + aplngNewRecCnt + "' value=" + apintNohinbi3 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin4_"  + aplngNewRecCnt + "' value=" + apintNohinbi4 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin5_"  + aplngNewRecCnt + "' value=" + apintNohinbi5 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin6_"  + aplngNewRecCnt + "' value=" + apintNohinbi6 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin7_"  + aplngNewRecCnt + "' value=" + apintNohinbi7 + ">";
	

	agstrMkHtml[aglngCnt] = htmlstr;
	document.frmMeisai.hidRecCnt.value = aplngNewRecCnt;
	
    for (apintI = 0; apintI <= aglngCnt; apintI++) {
        apstrTotalHtml = apstrTotalHtml + agstrMkHtml[apintI];
    }

	parent.fraMeisai.divAddRows.innerHTML= apstrTotalHtml;
    
	return true;
}

//明細更新(画面)
function afChange_AddMeisai(aplngTenpoCd,apstrTenpoNm,apintNohinbi1,apintNohinbi2,apintNohinbi3,apintNohinbi4,apintNohinbi5,apintNohinbi6,apintNohinbi7,apRecCnt,apUpdFlg)
{
	var htmlstr;
	var aplngCnt;
	
	//更新のとき：行の色は通常通り
	if (apUpdFlg == 0) {
		htmlstr = "<TABLE WIDTH='700px' height='26px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='1' ";
		htmlstr = htmlstr + "bgcolor='<% = MASTER_TABLE_FIELD %>' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>";

	//削除のとき：行の色をGrayに
	}else{
		htmlstr = "<TABLE WIDTH='700px' height='26px' ALIGN='center' BORDER='1' CELLSPACING='1' CELLPADDING='1' ";
		htmlstr = htmlstr + "bgcolor='Gray' bordercolor='<% = MASTER_TABLE_BORDERCOLOR %>' bordercolordark='<% = MASTER_TABLE_BORDERCOLORDARK %>' bordercolorlight='<% = MASTER_TABLE_BORDERCOLORLIGHT %>'>";
	}

	htmlstr = htmlstr + "<tr id='trDataRow" + apRecCnt + "'>";

	//更新のとき：更新フェイズ=1
	if (apUpdFlg == 0) {
		htmlstr = htmlstr + "<INPUT type='hidden' name='hidUpdPhase" + apRecCnt + "' value=1>";	
	//削除のとき：更新フェイズ=4
	}else{
		htmlstr = htmlstr + "<INPUT type='hidden' name='hidUpdPhase" + apRecCnt + "' value=4>";	
	}
	
	htmlstr = htmlstr + "<td width='34%' ALIGN='left'>";
	htmlstr = htmlstr + "<A href='javascript:frmMeisai.hidIndex.value=" + apRecCnt + ";frmMeisai.hidUpdPhase" + apRecCnt + ".value=2;";
	htmlstr = htmlstr + "afFrmInfo(1);'>" + apstrTenpoNm + "</A></td>";

	htmlstr = htmlstr + "<td width='10%' ALIGN='center'>";
	htmlstr = htmlstr + "<font color='SaddleBrown'>発注曜日</font></td>";

	htmlstr = htmlstr + "<td width='8%' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi1_" + apRecCnt + "'>" + afChangeYobi(apintNohinbi1) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi2_" + apRecCnt + "'>" + afChangeYobi(apintNohinbi2) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi3_" + apRecCnt + "'>" + afChangeYobi(apintNohinbi3) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi4_" + apRecCnt + "'>" + afChangeYobi(apintNohinbi4) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi5_" + apRecCnt + "'>" + afChangeYobi(apintNohinbi5) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi6_" + apRecCnt + "'>" + afChangeYobi(apintNohinbi6) + "</font></td>";
	htmlstr = htmlstr + "<td width='8%' ALIGN='center'>";
	htmlstr = htmlstr + "<font id='fntNohinbi7_" + apRecCnt + "'>" + afChangeYobi(apintNohinbi7) + "</font></td>";
	htmlstr = htmlstr + "</tr>";

	htmlstr = htmlstr + "</TABLE>";

	htmlstr = htmlstr + "<INPUT type='hidden' name='hidAddRowNo" + apRecCnt + "' value=" + aglngCnt + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidTenpoCd"  + apRecCnt + "' value="  + aplngTenpoCd + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidTenpoNm"  + apRecCnt + "' value='" + apstrTenpoNm + "'>";	

	//更新のとき：更新フェイズ=1
	if (apUpdFlg == 0) {
		htmlstr = htmlstr + "<INPUT type='hidden' name='hidUpdPhase" + apRecCnt + "' value=1>";	
	//削除のとき：更新フェイズ=4
	}else{
		htmlstr = htmlstr + "<INPUT type='hidden' name='hidUpdPhase" + apRecCnt + "' value=4>";	
	}

	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin1_"  + apRecCnt + "' value=" + apintNohinbi1 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin2_"  + apRecCnt + "' value=" + apintNohinbi2 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin3_"  + apRecCnt + "' value=" + apintNohinbi3 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin4_"  + apRecCnt + "' value=" + apintNohinbi4 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin5_"  + apRecCnt + "' value=" + apintNohinbi5 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin6_"  + apRecCnt + "' value=" + apintNohinbi6 + ">";	
	htmlstr = htmlstr + "<INPUT type='hidden' name='hidNohin7_"  + apRecCnt + "' value=" + apintNohinbi7 + ">";

	
	aplngCnt = document.frmMeisai.elements["hidAddRowNo" + apRecCnt].value;
	
	agstrMkHtml[aplngCnt]=htmlstr;
    
	return true;
}



//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg()
{

	if (frmMeisai.hidUpFlg.value==1)  {

		if (confirm("編集されています、更新しますか？")==false){

			frmMeisai.hidUpFlg.value=0;
		}else{

		}

	}
	
	parent.fraUpdate.document.frmNyuryoku.hidRecCnt.value=0;
	parent.fraUpdate.document.frmNyuryoku.submit();			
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
//	top.window.close();	
	return true;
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

//更新処理失敗時、入力画面の変更処理
function afRedraw_fraUpdate()
{
	parent.fraUpdate.location.href="../null.asp";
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
	agintKigyoCd	 = Request("hidKigyoCd")		'引継企業CD
	agstrUserId		 = Request("hidUserId")			'引継ﾕｰｻﾞID
	aglngHyoujikensu = Request("selKensu")			'引継明細部表示件数
	agintUpFlg		 = Request("hidUpFlg")			'更新フラグ
	
	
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
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<TABLE ALIGN=center  BORDER="0" CELLSPACING="0" CELLPADDING="0" width="700px">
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
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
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
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
						onclick="{frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg();}">

					</TD>

					<TD width=50% align=center>

						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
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
					<TD width=25% align=right>　
						<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					  		onclick="{frmMeisai.hidKensakuHoukou.value=2;afNextUpdateMsg();}">

					</TD>

					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = aglngRcdNum / cint(aglngHyoujikensu) + 1%> / <% = (agintRcdCnt + cint(aglngHyoujikensu) - 1) \ cint(aglngHyoujikensu) %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="{frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg();}">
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
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>			
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件（<% = aglngRcdNum / cint(aglngHyoujikensu) + 1%> / <% = (agintRcdCnt + cint(aglngHyoujikensu) - 1) \ cint(aglngHyoujikensu) %>ページ）
									</FONT>
								</TD>
								</TR>
						</TABLE>	
					</TD>
					<TD width=25% align=left>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="{frmMeisai.hidKensakuHoukou.value=1;afNextUpdateMsg();}">
					</TD>
					</TR>
				</TABLE>			

<%	 
		'該当データなしのときの処理
		case SQL_DATA_NONE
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
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件
									</FONT>
								</TD>
								</TR>		

						</TABLE>	
					</TD>
					<TD width=25%>　</TD>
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
						<INPUT type="button" value="更新" name=btnUp style="WIDTH: 75px" width=75 
						onclick="afUpdateMsg();">
					</TD>
					</TR>
				</TABLE>
					
			</TD>

		</TR>
	
	</TABLE>


	
	<!--見出し・明細部-->
	<TABLE WIDTH="700px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %>>
			<TD width="34%" height="14px" align=center>
				<FONT color=white>店舗名</FONT>
			</TD>
			<TD width="10%" height="14px" align=center>
				<FONT color=white>納品曜日</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>日</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>月</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>火</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>水</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>木</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>金</FONT>
			</TD>
			<TD width="8%" height=14px align=center>
				<FONT color=white>土</FONT>
			</TD>
		</TR>
		
		<%
		if (agintResultFlg<>SQL_DATA_NONE) then 

			for apintI = 0 to ubound(agstrTblData,2)
				%>
				<TR id="trDataRow<%=apintI %>" height=10px bgcolor=<% = MASTER_TABLE_FIELD %>>
					<!--店舗名-->
					<TD width="34%" height=10px align=left>
						<A href="javascript:frmMeisai.hidIndex.value= <%=apintI%>;
						if(frmMeisai.hidUpdPhase<%=apintI%>.value==0){
							frmMeisai.hidUpdPhase<%=apintI%>.value=2;
						}	
						afFrmInfo(1);"><%= agstrTblData(1,apintI) %></A>
					</TD>			
					<TD width="10%" height=10px align=center>
						<FONT  color="SaddleBrown">発注曜日</font>
					</TD>
					<!--納品日1-->
					<TD width="8%" height=10px align=center>
						<font id="fntNohinbi1_<%=apintI %>"><% = afSetNohinbi(agstrTblData(2,apintI)) %></font>
					</TD>
					<!--納品日2-->
					<TD width="8%" height=10px align=center>
						<font id="fntNohinbi2_<%=apintI %>"><% = afSetNohinbi(agstrTblData(3,apintI)) %></font>
					</TD>
					<!--納品日3-->
					<TD width="8%" height=10px align=center>
						<font id="fntNohinbi3_<%=apintI %>"><% = afSetNohinbi(agstrTblData(4,apintI)) %></font>
					</TD>
					<!--納品日4-->
					<TD width="8%" height=10px align=center>
						<font id="fntNohinbi4_<%=apintI %>"><% = afSetNohinbi(agstrTblData(5,apintI)) %></font>
					</TD>
					<!--納品日5-->
					<TD width="8%" height=10px align=center>
						<font id="fntNohinbi5_<%=apintI %>"><% = afSetNohinbi(agstrTblData(6,apintI)) %></font>
					</TD>
					<!--納品日6-->
					<TD width="8%" height=10px align=center>
						<font id="fntNohinbi6_<%=apintI %>"><% = afSetNohinbi(agstrTblData(7,apintI)) %></font>
					</TD>
					<!--納品日7-->
					<TD width="8%" height=10px align=center>
						<font id="fntNohinbi7_<%=apintI %>"><% = afSetNohinbi(agstrTblData(8,apintI)) %></font>
					</TD>
				</TR>
					
				<%
								  
			next
		
		end if
		
	%>
	</TABLE>

	<div id="divAddRows"></div>

	<INPUT type="hidden" name="hidGyoshaCd"		value="<% = aglngGyoshaCd %>">
	<INPUT type="hidden" name="hidUserId"		value="<% = agstrUserId %>">
	<INPUT type="hidden" name="hidKigyoCd"		value="<% = agintKigyoCd %>">
	<INPUT type="hidden" name="selKensu"		value="<% = aglngHyoujikensu %>">
	<INPUT type="hidden" name="hidKensakuHoukou">
	<INPUT type="hidden" name="hidRcdNumber"	value="<% = aglngRcdNum %>">
	<INPUT type="hidden" name="hidUpFlg"		value="0">
	<INPUT type="hidden" name="hidIndex"		value="<% = apintI %>">
	
	<%
	if (agintResultFlg<>SQL_DATA_NONE) then 
	%>
		<INPUT type="hidden" name="hidRecCnt"		value="<% = ubound(agstrTblData,2) %>">
		<INPUT type="hidden" name="hidMRecCnt"		value="<% = ubound(agstrTblData,2) %>">

		<%
		for apintI=0 to ubound(agstrTblData,2)
		%>
			<INPUT type="hidden" name="hidTenpoCd<%=apintI%>"	value="<% = agstrTblData(0,apintI) %>">
			<INPUT type="hidden" name="hidTenpoNm<%=apintI%>"	value="<% = agstrTblData(1,apintI) %>">
			<INPUT type="hidden" name="hidUpdPhase<%=apintI%>"  value="0">
			<INPUT type="hidden" name="hidNohin1_<%=apintI%>"	value="<% = agstrTblData(2,apintI) %>">
			<INPUT type="hidden" name="hidNohin2_<%=apintI%>"	value="<% = agstrTblData(3,apintI) %>">
			<INPUT type="hidden" name="hidNohin3_<%=apintI%>"	value="<% = agstrTblData(4,apintI) %>">
			<INPUT type="hidden" name="hidNohin4_<%=apintI%>"	value="<% = agstrTblData(5,apintI) %>">
			<INPUT type="hidden" name="hidNohin5_<%=apintI%>"	value="<% = agstrTblData(6,apintI) %>">
			<INPUT type="hidden" name="hidNohin6_<%=apintI%>"	value="<% = agstrTblData(7,apintI) %>">
			<INPUT type="hidden" name="hidNohin7_<%=apintI%>"	value="<% = agstrTblData(8,apintI) %>">
		<%
		next
		%>


	<%
	else
	%>
		<INPUT type="hidden" name="hidRecCnt"	value=<% = -1 %>>
		<INPUT type="hidden" name="hidMRecCnt"	value=<% = -1 %>>
	<%
	end if
	%>
	
	</form>
	
	
	</CENTER>
	
	</BODY>
	

	</HTML>

<%
end sub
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
	
Dim apintStart

	'検索開始レコード位置設定 
	aglngRcdNum = clng(Request("hidRcdNumber"))
	apintStart = clng(Request("hidRcdNumber"))
	agintKensakuHoko = Request("hidKensakuHoukou")
	
	agintRcdCnt = 0

	'SQL文作成
	agstrSQL = "SELECT M_配送基本店舗.店舗CD, M_店舗.店舗名称, M_配送基本店舗.納品日1, " _
			 & "M_配送基本店舗.納品日2, M_配送基本店舗.納品日3, M_配送基本店舗.納品日4, " _
			 & "M_配送基本店舗.納品日5, M_配送基本店舗.納品日6, M_配送基本店舗.納品日7 " _
			 & "FROM M_配送基本店舗 INNER JOIN M_店舗 " _
			 & "ON (M_配送基本店舗.店舗CD = M_店舗.店舗CD) AND (M_配送基本店舗.企業CD = M_店舗.企業CD) " _
			 & "WHERE (((M_配送基本店舗.企業CD)="& agintKigyoCd & ") " _
			 & "AND ((M_配送基本店舗.仕入先CD)=" & aglngGyoshaCd & ")) " _
			 & "ORDER BY M_配送基本店舗.店舗CD"
	
	
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,aglngHyoujikensu,aglngRcdNum,agintRcdCnt,agstrTblData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
		call asEditHTML
		exit sub
		
	case SQL_DATA_DEL
		agintRcdCnt = 0
		aglngRcdNum = apintStart - aglngHyoujikensu
		
		if (apintStart=0) then
			agintKensakuHoko = 0
		end if
		
		agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,aglngHyoujikensu,aglngRcdNum,agintRcdCnt,agstrTblData,True)
		call asEditHTML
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
			'明細データセット（営業所CD・納品日１～７・更新フェイズ）
			apstrMeisaiData = apstrMeisaiData & right("0000" & Request("hidTenpoCd" & apintIndex),4) & cfSetZero(Request("hidNohin1_" & apintIndex)) & cfSetZero(Request("hidNohin2_" & apintIndex)) & cfSetZero(Request("hidNohin3_" & apintIndex)) & cfSetZero(Request("hidNohin4_" & apintIndex)) & cfSetZero(Request("hidNohin5_" & apintIndex)) & cfSetZero(Request("hidNohin6_" & apintIndex)) & cfSetZero(Request("hidNohin7_" & apintIndex)) & Request("hidUpdPhase" & apintIndex)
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
		.CommandText = "PM_配送基本店舗更新"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)							'結果戻り値
		.Parameters.Append .CreateParameter("intShiiresakiCd",3,1,,aglngGyoshaCd)		'業者CD
		.Parameters.Append .CreateParameter("intKigyoCd",3,1,,agintKigyoCd)				'企業CD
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
		'企業マスタにデータナシ
			call asMsgHTML("ユーザーにより企業マスタのデータが削除されています。","検索をやり直してください。")
			exit function

		case 200
		'店舗マスタにデータナシ
			call asMsgHTML("ユーザーにより店舗マスタのデータが削除されています。","検索をやり直してください。")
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