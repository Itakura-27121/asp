<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon2.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="UserActionLog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<%
'************************************************************************
'*  ファイル名　  : comment_iphone.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 発注コメント入力明細画面を表示（スマホ）
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'************************************************************************
	
	'セッションチェック
	if cfSessionChk then 
		'更新
		if cfConnectDatabase then	'DB接続
			call asMain
		else
			call asDispHTML(99)
		end if
	end if

Sub asMain()


	'引渡データ変換
	apstrSessionID = SESSION.SessionID
	apstrWkTime = request("hidWkTime")
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = request("hidTenpoCd")
	aplngBumonCd = request("hidBumonCd")
	apHC_ShiireCd = request("hidShiireCd")
	apHC_HaisoPtnCd = request("hidHaisoPtnCd")
	apHC_NouhinKbn = request("hidNouhinKbn")	
	apstrHacchuDay = request("hidHacchuDay")
	apstrDispBaseDay = request("hidBaseDay")	
	apstrChkWkUpdateTime = request("hidChkWkUpdateTime")

	select case cstr(Request("hidPhase"))
		case "9"
			'更新処理
			if Not(afUpdateComment) then exit sub
		case else
		    '■■■■■操作ログ出力(画面起動)■■■■■
			Call asPutUserActionLog_Start(aplngTenpoCd,aplngBumonCd,apHC_ShiireCd,apHC_HaisoPtnCd,apHC_NouhinKbn,apstrHacchuDay)
			'選択内容情報取得
			if Not(afGetSentakuNaiyo) then exit sub
			'表示データ取得
			if Not(afGetHattyuCommentSumahoTablet) then exit sub
            '■■■■■操作ログ出力(検索終了時)■■■■■
            Call asPutUserActionLog_Search_End(aplngRecCnt)
			'HTML表示
			call asMeisaiHtml
	end select

end sub
%>
<%
sub asMeisaiHtml()
'************************************************************************
'*  関数名　　    : sub asMeisaiHtml
'*  版数　　　　　: 001
'*  機能概要　　　: 発注コメント入力明細納品日ヘッダー画面を表示
'*  引数　　    　: apstrDate : 日付
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xNouhinBi
Dim xIdx		
Dim xNyuryokuFlg
Dim xID
Dim xRenban
Dim xIndex
Dim xNouhinBiIndex		'明細部display切替用
Dim xHeaderClass

	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>発注コメント入力</title>
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>
<%If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
	'Android用ｽﾀｲﾙｼｰﾄの適用%>
	<link rel="StyleSheet" type="text/css" href="../../common/ss_common_Android.css">
<%End If%>
<%	'common_t用CSS・JavaScript読込
	Call csIncludeCommonCssHtmlHeader()
	Call csIncludeCommonJavascriptHtmlHeader()%>
<link rel="StyleSheet" type="text/css" href="<%=ORDER_STYLESHEET%>">
<style type="text/css" media="all">

TD {
    font-size: 10pt;
}

  /*Title用小さめフォント*/
.FontSmall{font-size:8pt;}
  /*内容大きめフォント*/
.FontLarge{font-size:11pt;}
  /*○×専用フォント*/
FONT.Maru{font-size: 24px;}
  /*下線有り*/
FONT.Line{
    text-decoration: underline;
    text-underline-position: below;
}

TABLE.FOODNAME {
    width: 100%;
    padding: 3px;
    margin-bottom: 5px;
    background: -webkit-gradient(linear, center top, center bottom, from(whitesmoke), to(silver));
    -webkit-box-shadow: gray 3px 3px 3px;
    border: 1px #696969 solid;
}

TABLE.shiireTbl {
	border: 1px dimgray solid;
	padding: 0px;
	-webkit-box-shadow: 3px 3px 3px gray;
}
TABLE.shiireTbl TD.title{
	background: -webkit-gradient(linear, center top, center bottom, from(lightcyan), to(lightblue));
	padding:5px;
}
TABLE.shiireTbl TD.pattern{
	background: -webkit-gradient(linear, center top, center bottom, from(gainsboro), to(whitesmoke));
	border-top:1px dimgray solid;
	padding:6px;
}
TABLE.commentOffTbl {
	border: 1px dimgray solid;
	padding: 0px;
	-webkit-box-shadow: 3px 3px 3px gray;
}
TABLE.commentOffTbl TD.title{
	background: -webkit-gradient(linear, center top, center bottom, from(silver), to(gray));
	padding:5px;
}
TABLE.commentOffTbl TD.pattern{
	background: -webkit-gradient(linear, center top, center bottom, from(gainsboro), to(whitesmoke));
	border-top:1px dimgray solid;
	padding:6px;
}
/*日付テーブル*/
TABLE.shiireTbl tbody TR TD.pattern TABLE.DateTbl{
    border:0px dimgray solid;
}
TABLE.shiireTbl TD.pattern TABLE.DateTbl TD{border: 1px #bbbbbb solid;}
TABLE.shiireTbl TD.pattern TABLE.DateTbl TR{height: 30px;}
/*
TABLE.shiireTbl TD.pattern TABLE.DateTbl FONT {color:blue;}
*/
TABLE.shiireTbl TD.pattern TABLE.DateTbl .DateTitle{
	background: -webkit-gradient(linear, center top, center bottom, from(slateblue), to(#5b4eb2));
	color: white;
}
  /*指定日発注*/
.Select{
	background: -webkit-gradient(linear, center top, center bottom, from(lavender), to(#d3d3e5));
}
  /*当日発注 ※ｶﾚﾝﾀﾞｰの.Todayとかぶるので"_"を追加*/
.Today_{
    background: -webkit-gradient(linear, center top, center bottom, from(lightpink), to(#e5a5ae));
}
  /*配送部門*/
.Carry{
	background: -webkit-gradient(linear, center top, center bottom, from(lightblue), to(#9bbfcc));
}
  /*納品日*/
.DeliveryDate{
	background: -webkit-gradient(linear, center top, center bottom, from(silver), to(darkgray));
}

/*スライドページ*/
#divSlideMeisai{
	padding:0px 15px 15px 15px;
}

TABLE.SlidePage_DetailTbl{

}
.SlideTd{
    padding: 0px 5px 0px 5px;
    height: 50px;
    vertical-align: middle;
}
#header {
    width: 100%;
    height: 80px;
    vertical-align:middle;
    background: -webkit-gradient(linear, center top, center bottom, from(ghostwhite), to(gainsboro));
    margin:0px;
    padding:0px;
}
</style>

<script type="text/javascript">
<!--

history.forward();	//ブラウザの戻るボタンを無効化

$(function(){
	//SlideのClass設定		
	$("table.SlidePage_DetailTbl > tbody > tr > td").addClass("cell_field");
	$("table.SlidePage_DetailTbl > tbody > tr > td").addClass("SlideTd");
	$("table.SlidePage_DetailTbl > tbody > tr:first-child > td").removeClass("cell_field");
	$("table.SlidePage_DetailTbl > tbody > tr:first-child > td").addClass("cell_header");
	$("table.SlidePage_DetailTbl > tbody > .Today_ > td , table.SlidePage_DetailTbl > tbody > .Carry > td , table.SlidePage_DetailTbl > tbody > .DeliveryDate").removeClass("cell_field");
})
//プログラム終了確認
function afAskHattyuCommentEnd(){
	var meisaiGyo
	var index
	var changeFlg
	
	changeFlg = 0;
	if (document.frmMeisai != undefined){		
		if (document.frmMeisai.hidMeisaiGyosu != undefined){
	
			meisaiGyo = document.frmMeisai.hidMeisaiGyosu.value
	
			for (index = 0; index < meisaiGyo; index++) {
					
				if(document.frmMeisai.elements["hidChangeFlg" + index].value == 1){
					changeFlg = 1;
					break;
				}
			}
			if (changeFlg == 1){
				if (confirm("今回編集内容が破棄されますが、よろしいですか？")==false){
					return false;
				}
			}
		}
	}
	
	return true;
}
-->
</script>
</head>
<%Call asJavaScript()%>
<body onLoad="setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100); ">

	<header class="global-header">
	    <table width="100%" border="0" cellspacing="0" cellpadding="0">
	    <tr>
	        <td width="5px">&nbsp;</td>
	        <td align="left">
	            <table>
	            <tr>
	                <td>
						<input type="button" value="閉じる" onclick="if(afAskHattyuCommentEnd()){top.window.close();}"
						 style="font-size:14pt;width:100px;height:40px;" id="button1" name="button1">
	                </td>
				</tr>
	            </table>
	        </td>
	        <td align="right" width="75px">
				<table width="80px" class="tblSubmitBtn" onclick="if (ChkKoushin(1)){document.frmMeisai.hidPhase.value=9;document.frmMeisai.submit();}" align="right">
				    <tr><td nowrap align="center">更　新</td></tr>
				</table>
	        </td>
			<td width="5px">&nbsp;</td>
	    </tr>
	    </table>
	</header>
				
	<div id="divMeisai" class="global-main">
		<table width="95%" align="center" border="0" cellspacing="0" cellpadding="0">
		<%'▼検索▼▼%>
		<tr>
			<td>
			<form action="comment_ipad.asp" method="post" target="_self" name="frmKensaku" onsubmit="return false;">
			<div id="divKensaku">
				<table class="tbl_radius foodname" border="0" cellspacing="0" cellpadding="0">
				<tr style="height:26px;">
					<td width="35px" align="center">
						<button class="disabledSwitchBtn" onclick="disabledHCInputSwitch();" id="btnHCInputYajirushi" name="btnHCInputYajirushi">
							<font id="fontHCInputYajirushi">▼</font>
						</button>
					</td>
					<td align="left"><font onclick="disabledHCInputSwitch();" style="padding:3px;" class="FontLarge">&nbsp;&nbsp;発注コメント入力条件</font></td>
				</tr>
				<tr>
					<td colspan="2">
					<div id="divKensakuHCInput" style="display:none;">
						<table align="center" width="95%" border="0" cellspacing="0" cellpadding="0">
						<tr>
							<td colspan="2"><hr size="1"></td>
						</tr>
						<%'検索情報%>
						<tr>
							<td align="center">
								<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0" style="padding:5px;">
								<tr>
									<td align="left" width="10%" nowrap>店舗名</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*"><%=apstrSentakuNaiyoTbl(0,0)%></td>
								</tr>
								<tr>
									<td align="left" width="10%" nowrap>部門名</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*"><%=apstrSentakuNaiyoTbl(1,0)%></td>
								</tr>
								<tr>
									<td align="left" width="10%" nowrap>仕入先名</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*"><%=apstrSentakuNaiyoTbl(2,0)%></td>
								</tr>
								<tr>
									<td align="left" width="10%" nowrap>配送パターン</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*"><%=apstrSentakuNaiyoTbl(3,0)%></td>
								</tr>
								<tr>
									<td colspan="3">&nbsp;</td>
								</tr>
								</table>
							</td>
						</tr>
						</table>
					</div>
					</td>
				</tr>
				</table>
			</div>
			</form>
			
			</td>
		</tr>
		<tr>
			<td align="right">
				<font style="padding:3px;" color="red" class="FontLarge">※入力文字に、特殊文字や絵文字等は対応しておりません。</font>
			</td>
		</tr>
		
		<form action="comment_iphone.asp" method="post" name="frmMeisai" target="_top" onsubmit="return false;">

<%	
	xRenban = 0
	xIndex= 0
	xNouhinBiIndex = 0
	
	for xIdx = 0 to Ubound(apstrHattyuCommentHyojiTbl,2)
		

		'納品日ブレイク処理
		if xNouhinBi <> apstrHattyuCommentHyojiTbl(0,xIdx) then	
		
			'新規コメント入力行を表示
			if xIdx <> 0 and xNyuryokuFlg = 1 then
				'入力可能な新規発注コメント行
				call asHattyuComment(0,xRenban,"","","","",xNouhinBi,"",xIndex)
				

				xRenban = xRenban + 1
				xIndex = xIndex + 1
			end if
			
			
			if xIdx <> 0 then
				
				%>
							</div>
						</td>
					</tr>				
				</table>
			</td>
		</tr>
<%
			end if
		
			xRenban = 1
			xNouhinBiIndex = xNouhinBiIndex + 1
			'納品日ヘッダー
			if (apstrHattyuCommentHyojiTbl(1,xIdx) = "o" or apstrHattyuCommentHyojiTbl(1,xIdx) = "To" or apstrHattyuCommentHyojiTbl(1,xIdx) = "Ro" or apstrHattyuCommentHyojiTbl(1,xIdx) = "Rto") _
				or (apHC_NouhinKbn = 1 and apstrHattyuCommentHyojiTbl(1,xIdx) <> "" and apstrHattyuCommentHyojiTbl(1,xIdx) <> "x" and apstrHattyuCommentHyojiTbl(1,xIdx) <> "Rx") then
				xHeaderClass ="class='tbl_radius shiireTbl'"
			else
				xHeaderClass ="class='tbl_radius commentOffTbl'"
			end if
%>
		<tr>
			<td>
				<table width="100%" <%=xHeaderClass%> border="0" cellspacing="0" cellpadding="0">
					<tr>
						<td class="title">
							<table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0" style="padding:0px;margin:0px;">
								<tr>
									<td align="left" valign="middle" class="FontLarge">
										<button class="disabledSwitchBtn" onclick="disabledMeisaiSwitch(<%=xNouhinBiIndex%>);" id="btnMeisaiYajirushi<%=xNouhinBiIndex%>" name="btnMeisaiYajirushi<%=xNouhinBiIndex%>">
											<font id="fontMeisaiYajirushi<%=xNouhinBiIndex%>" class="disabledSwitchFont">▼</font>
										</button>
										&nbsp;納品日：<%=apstrHattyuCommentHyojiTbl(0,xIdx) & asGetWeekDay(apstrHattyuCommentHyojiTbl(0,xIdx))%>
									</td>
									<td nowrap align="right" valign="middle" class="FontSmall">入力件数：<%=apstrHattyuCommentHyojiTbl(7,xIdx)%>件
									</td>
								</tr>
							</table>
						</td>
					</tr>
					<tr>
						<td class="pattern">			
							<div id="divCommentMeisai<%=xNouhinBiIndex%>" style="display:none;">
			<%
			
		end if
		
	'発注コメント
		if (apstrHattyuCommentHyojiTbl(1,xIdx) = "o" or apstrHattyuCommentHyojiTbl(1,xIdx) = "To" or apstrHattyuCommentHyojiTbl(1,xIdx) = "Ro" or apstrHattyuCommentHyojiTbl(1,xIdx) = "Rto") _
			or (apHC_NouhinKbn = 1 and apstrHattyuCommentHyojiTbl(1,xIdx) <> "" and apstrHattyuCommentHyojiTbl(1,xIdx) <> "x" and apstrHattyuCommentHyojiTbl(1,xIdx) <> "Rx") then
		'入力可能な発注コメント
			if apstrHattyuCommentHyojiTbl(3,xIdx) <> "" then
				'発注コメントデータがある場合
				if apstrHattyuCommentHyojiTbl(5,xIdx) <> "" then
				'締られている場合 入力不可
					call asHattyuComment(2,xRenban,apstrHattyuCommentHyojiTbl(2,xIdx),apstrHattyuCommentHyojiTbl(3,xIdx),apstrHattyuCommentHyojiTbl(4,xIdx),apstrHattyuCommentHyojiTbl(5,xIdx),apstrHattyuCommentHyojiTbl(0,xIdx),apstrHattyuCommentHyojiTbl(6,xIdx),xIndex)
					'入力可否フラグ（新規コメント入力行表示判断）
					xNyuryokuFlg = 1
				else
					call asHattyuComment(1,xRenban,apstrHattyuCommentHyojiTbl(2,xIdx),apstrHattyuCommentHyojiTbl(3,xIdx),apstrHattyuCommentHyojiTbl(4,xIdx),apstrHattyuCommentHyojiTbl(5,xIdx),apstrHattyuCommentHyojiTbl(0,xIdx),apstrHattyuCommentHyojiTbl(6,xIdx),xIndex)
					'入力可否フラグ（新規コメント入力行表示判断）
					xNyuryokuFlg = 0
				end if
				xRenban = xRenban + 1
				xIndex = xIndex + 1
			else
				'入力可否フラグ（新規コメント入力行表示判断）
				xNyuryokuFlg = 1
			end if			
			
		else
		'入力不可の発注コメント
			if apstrHattyuCommentHyojiTbl(3,xIdx) <> "" then
				call asHattyuComment(2,xRenban,apstrHattyuCommentHyojiTbl(2,xIdx),apstrHattyuCommentHyojiTbl(3,xIdx),apstrHattyuCommentHyojiTbl(4,xIdx),apstrHattyuCommentHyojiTbl(5,xIdx),apstrHattyuCommentHyojiTbl(0,xIdx),apstrHattyuCommentHyojiTbl(6,xIdx),xIndex)
				
				xRenban = xRenban + 1
				xIndex = xIndex + 1
			end if
			'入力可否フラグ（新規コメント入力行表示判断）
			xNyuryokuFlg = 0
		end if		
		
		'ブレイク用納品日セット
		xNouhinBi = apstrHattyuCommentHyojiTbl(0,xIdx)
		'IDセット
		'xID = apstrHattyuCommentHyojiTbl(6,xIdx)
	next
	
	
	
	if xNyuryokuFlg = 1 then
		'入力可能な新規発注コメント行
		call asHattyuComment(0,xRenban,"","","","",apstrHattyuCommentHyojiTbl(0,Ubound(apstrHattyuCommentHyojiTbl,2)),apstrHattyuCommentHyojiTbl(6,Ubound(apstrHattyuCommentHyojiTbl,2)),xIndex)
	end if
	
				%>
							</div>
						</td>
					</tr>
				</table>
			</td>
		</tr>

		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidMeisaiGyosu" value="<%=xIndex%>">
		<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
		<input type="hidden" name="hidTenpoCd" value="<%=aplngTenpoCd%>">
		<input type="hidden" name="hidBumonCd" value="<%=aplngBumonCd%>">
		<input type="hidden" name="hidShiireCd" value="<%=apHC_ShiireCd%>">
		<input type="hidden" name="hidHaisoPtnCd" value="<%=apHC_HaisoPtnCd%>">
		<input type="hidden" name="hidNouhinKbn" value="<%=apHC_NouhinKbn%>">
		<input type="hidden" name="hidHacchuDay" value="<% = apstrHacchuDay %>">
		<input type="hidden" name="hidChkWkUpdateTime" value="<% = apstrChkWkUpdateTime %>">
		
		</form>
	</table>
	</div>

<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化

//-->
</script>

</body>

</html>
<%	

end sub

%>

<%
Sub asHattyuComment(xFlg,xRenban,xComment,xKoushinBi,xUserId,xCommentShimeNitiji,xNouhinBi,xID,xIndex)
'************************************************************************
'*  関数名　　    : sub asHattyuComment
'*  機能概要　　　: 発注コメント入力明細発注コメント画面を表示
'*  引数　　    　: xFlg					0:新規 1:入力可能  2:入力不可(ﾗﾍﾞﾙ表示)
'*      　　　　　:	xRenban					納品日毎の発注コメント連番 
'*      　　　　　:	xComment				発注コメント
'*      　　　　　:	xKoushinBi				最終更新日時
'*      　　　　　:	xUserId					更新ﾕｰｻﾞID
'*      　　　　　:	xCommentShimeNitiji		ｺﾒﾝﾄ締日時
'*      　　　　　:	xNouhinBi				納品日
'*      　　　　　:	xID						H_発注コメントF.ID
'*      　　　　　:	xIndex					明細毎の連番
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'************************************************************************

%>
							<table width="100%" class="tbl_radius DateTbl" align="center" border="1" bordercolor="dimgray" cellspacing="0" cellpadding="0">
								<tr class="DateTitle" style="color:white;" align="center" valign="middle">
									<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="30px" align="center" nowrap>
										<font color="white">&nbsp;</font>
									</td>
									<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="*" align="center" nowrap>
										<font color="white">発注コメント (全角100文字以内)</font>
									</td>
								</tr>
								<tr height="15px">
									<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="1%" align="center" nowrap>
										<font color="black"><%=xRenban%></font>
									</td>
									<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="*" align="center" nowrap>
										<%if xFlg <> 2 then%>
											<textarea name="txtComment<%=xIndex%>" maxlength="200" cols="20" rows="4" style="width:100%;height:60px;align:left;" onchange="frmMeisai.hidChangeFlg<%=xIndex%>.value=1;"><%=xComment%></textarea>
										<%else%>
											<textarea name="txtComment<%=xIndex%>" maxlength="200" cols="20" rows="4" style="width:100%;height:60px;align:left;background-color:<% = ORDER_TABLE_FIELD %>;" readonly><%=xComment%></textarea>
										<%end if%>
									</td>
								</tr>
							</table>
						<%	if xFlg <> 0 then	%>
							<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0">
								<tr>
									<td align="left" width="12%" nowrap>最終更新日時</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*">
										<%if xKoushinBi <> "" then %>
											<%=xKoushinBi%>
										<%else%>
											&nbsp;
										<%end if%>
									</td>
								</tr>
								<tr>
									<td align="left" width="12%" nowrap>更新ﾕｰｻﾞID</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*">
										<%if xUserId <> "" then %>
											<%=xUserId%>
										<%else%>
											&nbsp;
										<%end if%>
									</td>
								</tr>
								<tr>
									<td align="left" width="12%" nowrap>ｺﾒﾝﾄ締日時</td>
									<td align="left" width="3%">：</td>
									<td align="left" width="*">
										<%if xCommentShimeNitiji <> "" then %>
											<%=xCommentShimeNitiji%>
										<%else%>
											&nbsp;
										<%end if%>
									</td>
								</tr>
								<tr>
									<td>&nbsp;</td>
								</tr>
							</table>
						<%	end if	%>
							<input type ="hidden" name="hidNouhinBi<%=xIndex%>" value="<%=xNouhinBi%>">
							<input type ="hidden" name="hidKoushinBi<%=xIndex%>" value="<%=xKoushinBi%>">
							<input type ="hidden" name="hidID<%=xIndex%>" value="<%=xID%>">
							<input type ="hidden" name="hidChangeFlg<%=xIndex%>" value="0">
														
<%
end sub
%>
<%
function asGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: sub asGetWeekDay(apstrDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: Rev 12.8.10 新規作成 by tamura
'************************************************************************
	
	select case WeekDay(apstrDate)
	case 1
		asGetWeekDay = "(日)"
	case 2
		asGetWeekDay = "(月)"
	case 3
		asGetWeekDay = "(火)"
	case 4
		asGetWeekDay = "(水)"
	case 5
		asGetWeekDay = "(木)"
	case 6
		asGetWeekDay = "(金)"
	case 7
		asGetWeekDay = "(土)"
	end select		

end function
%>