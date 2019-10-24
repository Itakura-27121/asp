<%@ Language=VBScript %><% Option Explicit %>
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
<%
'************************************************************************
'*  ファイル名　　: meisai_iphone.asp
'*  版数　　　　　: 001
'*  機能概要　　　: iPhone用画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2011/03/25 Ver 001 版数を001とする  by 神田
'*  　　　　　　　: Rev 11.11.10 ﾏﾙﾁ端末対応 by 神田
'*  　　　　　　　: Rev 12.8.10 発注コメント機能追加 by tamura
'*  　　　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
%>

<%
	Call csGetCookie
	Call csSetCookie


	Call asMain()


Sub asMain


	'セッションチェック
	If cfSessionChk = False Then
		Exit Sub
	End If


	'▼▼kensaku.aspデータ取得▼▼▼▼▼▼

	'表示データ取得(引継ぎ情報)
	aplngKigyoCd	= Session("wk_ComCD")		'所属企業CD
	apstrHacchuDay	= Request("hidHacchuDay")	'発注日
	aplngTenpoCd	= Request("hidTenpoCd")		'店舗CD
	aplngBumonCd	= Request("hidBumonCd")		'部門CD
	aplngHBunruiCd	= Request("hidHBunruiCd")	'発注分類CD
	apintZensyu		= Request("hidZensyuRiyou")
	apintDefDisp	= Request("hidSyokiHyoji")
	apintMenuDisp	= Request("hidMenuHyoji")
	apintPhase		= Request("hidPhase")	
	apstrWkTime		= Request("hidWkTime") 
	apstrKamokuCd	= Request("hidKamoku")

	'チェック用更新日時取得
	apstrChkWkUpdateTime = cfSetDatetime

	If asKensakuMain() = False Then
		Exit Sub
	End If


	'▼▼meisai.aspデータ取得▼▼▼▼▼▼
	
	if cfConnectDatabase then	'DB接続

		If afMainMeisai() = False Then
			Exit Sub
		End If
		
		'html表示
		Call asMakeHTML()
		
		
		'DB接続解除
		call cfCloseDatabase
	else
		call asDispHTML(99)
	end if
	
End Sub
%>

<%
Function afMainMeisai()
'************************************************************************
'*  関数名　　: Function afMainMeisai() 
'*  版数　　　: 001
'*  機能概要　: meisai.aspﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功　False:失敗
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする  by 神田
'*  更新履歴　: 2011/09/29 Rev 11.9.29 変数宣言不具合対応 by T.Yamamura
'*  　　　　　: Rev 12.12.18 WITH (NOLOCK)追加 by 吉村
'************************************************************************
Dim xTemp

	afMainMeisai = False

	apstrKanshiTime = cfSetDatetime() 
	
	aplngKigyoCd	= Session("wk_ComCD")		'企業CD
	apintWeekDay	= Weekday(apstrHacchuDay)	'発注曜日
	If Request("hidBaseDay") <> "" Then
		apstrDispBaseDay= Request("hidBaseDay")'表示基点日
	Else
		apstrDispBaseDay= apstrHacchuDay		'表示基点日
	End If
	apintBaseWeekDay= Weekday(apstrDispBaseDay)	'表示基点曜日
	apintDispKensu	= request("selKensu")		'1頁の最大表示件数
	aplngRecNum		= Request("hidRecNum")		'ﾍﾟｰｼﾞのﾚｺｰﾄﾞﾅﾝﾊﾞｰ
	apintPageHoko	= Request("hidPageHoukou")	'頁方向
	apstrSessionID	= SESSION.SessionID			'SESSIONID

	'M_ｺﾝﾄﾛｰﾙからﾃﾞｰﾀ取得
	xStr = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WITH (NOLOCK) WHERE ID = 1"
	select case cfGetSearchData(xStr,apstrKirikaeTime,false)
	case SQL_NG
	'エラー
		call asDispHTML(99)
		call csOutputLogTxt(err.number, "afMainMeisai(meisai_iphone.asp):" & err.Description & "【SQL】" & xStr, "Error","ghf100")	
		exit Function
	case SQL_DATA_NONE
		call asDispHTML(99)
		exit Function
	end select

	'現在日設定
	apstrNow = cfSetDatetime()
	if cstr(apstrKirikaeTime) >= cstr(mid(apstrNow,12,5)) then
	'システム日付－1 & 時刻に２４を加える
		xTemp = 24 + int(left(mid(apstrNow,12,5),2)) 
		apstrTime = xTemp & right(mid(apstrNow,12,5),3)
		apstrNow = left(dateadd("d",-1,apstrNow),10)
	else
	'システム日付
		apstrTime = mid(apstrNow,12,5)
		apstrNow = left(apstrNow,10)
	end if

	Select Case apintPhase
	Case "1"	'改ページ時
		'WK更新
		If afWkKoushin() = False Then
			Exit Function
		End If
	Case "2"
	'入力
		'WK更新
		If afWkKoushin() = False Then
			Exit Function
		End If
		Call asRedirectHacchu
		Exit Function
	Case Else
	'初回時
		'操作監視履歴(検索開始)
		if PG_KANSHI="ON" then
			call cfSrchWriteLog(false,apstrKanshiTime)
		end if

		aplngRecNum = 0					'頁のﾚｺｰﾄﾞ№初期化
		apintPageHoko = 0				'頁方向初期化
		
		'WK削除
		If afDelWk() = False Then
			Exit Function
		End If
		
        '■■■■■操作ログ出力(検索開始時)■■■■■
        Call asPutUserActionLog_Search_Start(Request.Form("selKensu"),Request.Form("hidHacchuDay"),Request.Form("hidBaseDay"),Request.Form("hidTenpoCd"),Request.Form("hidBumonCd"),Request.Form("hidKamoku"))
		
		'表示データ取得(配送部門)
		If afGetHaisoBumon() = False Then
			Exit Function
		End If
		
		'表示データ取得(仕入先)
		If afGetShiire() = False Then
			Exit Function
		End If
		
	End Select

	'WKからﾃﾞｰﾀ取得
	If afGetHyojiDataTbl() = False Then
		Exit Function
	End If
	
	If apintPhase<>"1" And apintPhase<>"2" Then
		'操作監視履歴(検索終了)
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(false,apstrKanshiTime)
		End If
	End If

	afMainMeisai = True

End Function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする  by 神田
'*  　　　　　: Rev 12.8.10 発注コメント機能追加 by tamura
'************************************************************************
Dim xIdx
Dim xIndex

Dim xChkCd		'仕入先CD or 配送部門CD
Dim xChkDispCd	'表示用仕入先CD or 配送部門CD
Dim xBackCd		'前回の仕入先CD(配送部門CD)
Dim xCheckBx	'checkboxの制御
Dim xChkDisabled'checkboxｸﾗｽ指定

Dim xField_Class	'ﾌｨｰﾙﾄﾞ背景色
Dim xDate_Class		'日付背景色

Dim xButtonNext	'次へボタン
Dim xButtonBack	'前へボタン

	xBackCd = ""
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<meta name="format-detection" content="telephone=no">
<title>発注状況一覧</title>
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

.arrowRightBtn{
    position: absolute;
    padding:5px 5px 5px 0px;
    top: 3px;
    right: 10px;
    color: #000080;
    font-size: 10pt;
    font-weight: bold;
    text-shadow: 1px 1px 0 rgba(255, 255, 255, 0.5);
}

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

-->
</script>
</head>
<body onLoad="setTimeout(scrollTo(0,1),100); asSetKensu(); afGetYoubi();" onOrientationChange="setTimeout(scrollTo(0,1),100); " onunload="asWindowHattyuCommentChk();">

<%'*****初期表示(スライドしないページ)*****************************%>
<div id="divInitPage" class="slide activepage">
	<%'◆ﾍｯﾀﾞｰ部分◆◆◆◆◆◆◆◆%>
	<header class="global-header">
	    <table width="100%" border="0" cellspacing="0" cellpadding="0">
	    <tr>
	        <td width="5px">&nbsp;</td>
	        <td align="left">
	            <table>
	            <tr>
	                <td>
	                    <div id="divCloseBtn" style="width:58px; height:36px; position:relative; top:0px; left:0px;">
	                        <canvas id="canvasCloseBtn" width="80px" height="36px"></canvas>
	                        <font class="arrowBtn" onclick="if(afAskEnd()){frmTop.submit();}">トップ</font>
	                        <script>
	                        <!--
	                        cfArrowBoxFill("canvasCloseBtn", 70, 36, 9, 4, "left");
	                        cfArrowBoxStroke("canvasCloseBtn", 70, 36, 9, 4, "left", "dimgray");
	                        -->
	                        </script>
	                    </div>
	                </td>
	                <td>
	                    <div id="divCloseBtn2" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
	                        <canvas id="canvasCloseBtn2" width="85px" height="36px"></canvas>
	                        <font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
	                        <script>
	                        <!--
	                        cfArrowBoxFill("canvasCloseBtn2", 90, 36, 9, 4, "left");
	                        cfArrowBoxStroke("canvasCloseBtn2", 90, 36, 9, 4, "left", "dimgray");
	                        -->
	                        </script>
	                    </div>
	                </td>
	                <td>
	                    <div id="divCloseBtn3" style="width:65px; height:36px; position:relative; top:0px; left:0px;">
	                        <canvas id="canvasCloseBtn3" width="65px" height="36px"></canvas>
	                        <font class="arrowBtn" onclick="if(afAskEnd()){frmHacchuShitei.submit();}">戻　る</font>
	                        <script>
	                        <!--
	                        cfArrowBoxFill("canvasCloseBtn3", 65, 36, 9, 4, "left");
	                        cfArrowBoxStroke("canvasCloseBtn3", 65, 36, 9, 4, "left", "dimgray");
	                        -->
	                        </script>
	                    </div>
	                </td>
				</tr>
	            </table>
	        </td>
	        <td align="right" width="65px">
	                    <div id="divCloseBtn4" style="width:65px; height:36px; position:relative; top:0px; left:0px;">
	                        <canvas id="canvasCloseBtn4" width="65px" height="36px"></canvas>
	                        <font class="arrowRightBtn" onclick="asjHacchuNyuryoku();">入　力</font>
	                        <script>
	                        <!--
	                        cfArrowBoxFill("canvasCloseBtn4", 65, 36, 9, 4, "right");
	                        cfArrowBoxStroke("canvasCloseBtn4", 65, 36, 9, 4, "right", "dimgray");
	                        -->
	                        </script>
	                    </div>
	        </td>
			<td width="5px">&nbsp;</td>
	    </tr>
	    </table>

		<!--発注条件指定に戻る-->
		<form action="../ghf010/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
	</header>
	<%'◆明細部分◆◆◆◆◆◆◆◆%>
	<div id="divMeisai" class="global-main">
		<table width="95%" align="center" border="0" cellspacing="0" cellpadding="0">
		<%'▼検索▼▼%>
		<tr>
			<td>
			<form action="meisai_iphone.asp" method="post" target="_top" name="frmKensaku" onsubmit="return false;">
			<div id="divKensaku">
				<table class="tbl_radius foodname" border="0" cellspacing="0" cellpadding="0">
				<tr style="height:26px;">
					<td width="35px" align="center">
						<button class="disabledSwitchBtn" onclick="disabledSwitch();" id="btnYajirushi" name="btnYajirushi">
							<font id="fontYajirushi">▼</font>
						</button>
					</td>
					<td align="left"><font onclick="disabledSwitch();" style="padding:3px;" class="FontLarge">&nbsp;&nbsp;条件を変えて再検索</font></td>
				</tr>
				<tr>
					<td colspan="2">
					<div id="divKensakuInput" style="display:none;">
						<table align="center" width="95%" border="0" cellspacing="0" cellpadding="0">
						<tr>
							<td colspan="2"><hr size="1"></td>
						</tr>
						<tr>
							<td align="center" colspan="2">
							<table align="center" class="tbl_radius tbl_border" width="100%" cellpadding="0" cellspacing="0">
							<tr>
							    <td class="cell_header" width="70px">
							        表示件数
							    </td>
							    <td class="cell_field" width="*">
							        <select style="width:50%;" id="selKensu" name="selKensu" onchange="asSetDispCnt(this.value);">
							            <option value="5">5</option>
							            <option value="10">10</option>
							            <option value="15">15</option>
							            <option value="20">20</option>
							            <option value="25">25</option>
							            <option value="50">50</option>
							        </select>&nbsp;&nbsp;件
							    </td>
							</tr>
							<tr>
							    <td class="cell_header" width="70px">
							        基点日
							    </td>
							    <td class="cell_field" width="*">
									<!--年-->
									<select id="idSelYear" name="selYear" style="width:75px;" onchange="afGetYoubi();">
										<option value="<%=Clng(Left(apstrHacchuDay,4))%>" selected><%=Clng(Left(apstrHacchuDay,4))%></option>
										<option value="<%=Clng(Left(apstrHacchuDay,4)) + 1%>"><%=Clng(Left(apstrHacchuDay,4)) + 1%></option>
									</select>
									<!--月-->
									<select id="idSelMonth" name="selMonth" style="width:60px;" onchange="afGetYoubi();">
									<%For xIdx = 1 To 12%>
										<%If Cint(xIdx) = Cint(Mid(apstrHacchuDay,6,2)) Then%>
										<option value="<%=Right(0 & xIdx,2)%>" selected><%=xIdx%></option>
										<%Else%>
										<option value="<%=Right(0 & xIdx,2)%>"><%=xIdx%></option>
										<%End If%>
									<%Next%>
									</select>
									<!--日-->
									<select id="idSelDate" name="selDate" style="width:60px;" onchange="afGetYoubi();">
									<%For xIdx = 1 To 31%>
										<%If Cint(xIdx) = Cint(Right(apstrHacchuDay,2)) Then%>
										<option value="<%=Right(0 & xIdx,2)%>" selected><%=xIdx%></option>
										<%Else%>
										<option value="<%=Right(0 & xIdx,2)%>"><%=xIdx%></option>
										<%End If%>
									<%Next%>
									</select>
									<font id="WeekName"></font>
									<img src="<%=G_CON_IMG_CALENDER%>" valign="middle" class="point imgCalender"
									 onclick="csSetCalender('idSelYear','idSelMonth','idSelDate','基点日',null,afGetYoubi,'<%=Clng(Left(apstrHacchuDay,4))%>','<%=Clng(Left(apstrHacchuDay,4))+1%>');">
							    </td>
							</tr>
							</table>
							</td>
						</tr>
						<%'検索情報%>
						<tr>
							<td align="center" colspan="2">
								<table width="100%" align="center" border="0" cellspacing="0" cellpadding="0" style="padding:5px;">
								<tr>
									<td align="left" width="80px">発注日</td>
									<td align="left" width="5px">：</td>
									<td align="left" width="*"><font color="red"><%=Left(apstrNow,4) & "年" & Mid(apstrNow,6,2) & "月" & Right(apstrNow,2) & "日 (" & WeekDayName(WeekDay(apstrNow),True) & ")"%></font></td>
								</tr>
								<tr>
									<td align="left" width="80px">発注想定日</td>
									<td align="left" width="5px">：</td>
									<td align="left" width="*"><%=Left(apstrHacchuDay,4) & "年" & Mid(apstrHacchuDay,6,2) & "月" & Right(apstrHacchuDay,2) & "日 (" & WeekDayName(WeekDay(apstrHacchuDay),True) & ")"%></td>
								</tr>
								<tr>
									<td align="left" width="80px">店舗名</td>
									<td align="left" width="5px">：</td>
									<td align="left" width="*"><%=apstrTenpoNm%></td>
								</tr>
								<tr>
									<td align="left" width="80px">部門名</td>
									<td align="left" width="5px">：</td>
									<td align="left" width="*"><%=apstrBumonNm%></td>
								</tr>
								<tr>
									<td align="left" width="80px">科目指定</td>
									<td align="left" width="5px">：</td>
									<td align="left" width="*"><font color="red"><%=agstrKamokuNm%></font></td>
								</tr>
								</table>
							</td>
						</tr>
						<tr>
							<td colspan="2"><hr size="1"></td>
						</tr>
						<tr>
							<td>&nbsp;</td>
							<td width="100px" align="right">
							    <table width="100px" class="tblSearchBtn command_radius" onclick="asjSearch();">
                                <tr>
                                    <td><img src="../images/tablet/megane.png"></td>
                                    <td>再検索</td>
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
			<input type="hidden" name="hidTenpoCd" value="<%= aplngTenpoCd %>">
			<input type="hidden" name="hidHacchuDay" value="<%= apstrHacchuDay %>">
			<input type="hidden" name="hidBumonCd" value="<%= aplngBumonCd %>">
			<input type="hidden" name="hidHBunruiCd" value="<%= aplngHBunruiCd %>">
			<input type="hidden" name="hidPhase" value="<%= apintPhase%>">
			<input type="hidden" name="hidWkTime" value="<%= apstrWkTime %>">
			<input type="hidden" name="hidZensyuRiyou" value="<%= apintZensyu %>">
			<input type="hidden" name="hidSyokiHyoji" value="<%= apintDefDisp %>">
			<input type="hidden" name="hidMenuHyoji" value="<%= apintMenuDisp %>">
			<input type="hidden" name="hidBaseDay" value="<%= apstrHacchuDay %>">
			<input type="hidden" name="hidKamoku" value="<%= apstrKamokuCd %>">
			</form>
			</td>
		</tr>
		<tr><td>&nbsp;</td></tr>
		<%'▼全選択/全選択解除▼▼%>
		<tr>
			<td>
				<table width="100%" border="0" cellspacing="0" cellpadding="0">
					<tr>
						<td align="left">
							<input type="button" name="btnAllCheck" value="全選択" style="width:75px; height:30px;" onclick="asjChkbox('checked');">
						</td>
						<td align="left">
							<input type="button" name="btnAllCancel" value="選択解除" style="width:85px; height:30px;" onclick="asjChkbox('');">
						</td>
						<td align="right">
						    <table width="120px" class="tblPageInfoBtn command_radius" onclick="cfSlidePage('divInitPage', 'divSlidePage_Detail', 'left');" align="right">
                            <tr>
                                <td nowrap align="center" valign="middle">画面説明</td>
                                <td width="30px" align="right"><img src="../images/tablet/mark_next.gif" WIDTH="40" HEIGHT="40"></td>
                            </tr>
                            </table>
						</td>
					</tr>
				</table>
			</td>
		</tr>
		<tr><td style="font-size:5pt;">&nbsp;</td></tr>
		
		<form action="meisai_iphone.asp" method="post" name="frmKoushin" target="_top">
		
<%'▼仕入先データ▼▼%>
<%For xIdx = 0 To Ubound(apstrHyojiTbl,2)

	'各データセット
	xChkDisabled = ""
	If apstrHyojiTbl(P_CON_SHIIRE_CD,xIdx) = "999999999" Then
		'配送部門
		xField_Class = "Carry"
		xChkCd = "h" & apstrHyojiTbl(P_CON_HAISOU_BUMON_CD,xIdx)
		xChkDispCd = apstrHyojiTbl(P_CON_HAISOU_BUMON_CD,xIdx)
	Else
		'仕入先
		xField_Class = "Select"
		xChkCd = "0" & apstrHyojiTbl(P_CON_SHIIRE_CD,xIdx)
		xChkDispCd = apstrHyojiTbl(P_CON_SHIIRE_CD,xIdx)
	End If
	
	Select Case Cstr(apstrHyojiTbl(P_CON_SELECT,xIdx))
		Case "0"
			xCheckBx=""
			xChkDisabled = ""
		Case "1"
			xCheckBx="checked"
			xChkDisabled = ""
		Case Else
			xCheckBx="disabled"
			xChkDisabled = "ChkDisabled"
	End Select
	
	If Cstr(apstrHyojiTbl(P_CON_NOUHIN_KUBUN,xIdx))="0" Then
		xDate_Class = xField_Class
	Else
		xDate_Class = "Today_"
	End If
	%>
	
	<%If Cstr(xChkCd) <> Cstr(xBackCd) Then
	'*** 仕入先ヘッダー ***********************%>
		<%If xIdx <> 0 Then%>
			</table>
		</td>
		</tr>
		<tr><td>&nbsp;</td></tr>
		<%End If%>
		<tr>
			<td>
			<table width="100%" class="tbl_radius shiireTbl" border="0" cellspacing="0" cellpadding="0">
			<tr>
				<td class="title">
					<table width="100%" border="0" cellspacing="0" cellpadding="0">
					<tr height="50%">
							<!--仕入先CD or 配送部門CD-->
						<td height="50%" align="left" valign="middle" class="FontLarge"><%=xChkDispCd%></td>
						<td nowrap align="rignt" valign="middle" rowspan="2">
							<table width="100%" height="100%" border="0" cellspacing="0" cellpadding="0" style="padding:0px;margin:0px;">
							<tr>
								<td nowrap align="right" width="100%" valign="middle" class="FontSmall">未確定分</td>
							</tr>
							<tr>
							<!--件数-->
								<td nowrap align="right" width="100%" valign="middle" class="FontLarge"><%=apstrHyojiTbl(P_CON_COUNT,xIdx)%>件</td>
							</tr>
							<tr>
							<!--金額-->
								<td nowrap align="right" width="100%" valign="middle" class="FontLarge">￥<%=FormatNumber(apstrHyojiTbl(P_CON_MONEY,xIdx),False,True,False,True)%></td>
							</tr>
							</table>
						</td>
					</tr>
					<tr height="50%">
							<!--仕入先名-->
						<td align="left" valign="top" class="FontLarge"><%=apstrHyojiTbl(P_CON_SHIIRE_NAME,xIdx)%></td>
					</tr>
					</table>
				</td>
			</tr>
	<%End If%>
			
	<%'*** 配送パターン明細 ***********************%>
			<tr>
				<td class="pattern">
					<table width="100%" border="0" cellspacing="0" cellpadding="0">
					<tr>
						<td rowspan="2" align="center" width="15%" valign="middle">
						<span class="CheckBoxFramePhone <%= xChkDisabled %>">
						<!--チェックボックス-->
							<input type="checkbox" name="chkSentaku" <%=xCheckBx%> value="<%=xIdx%>">
						<!--hidden項目-->
							<input type="hidden" name="hidHaisoCd" value="<%=apstrHyojiTbl(P_CON_HAISOU_PTRN_CD,xIdx)%>">
							<input type="hidden" name="hidKbn" value="<%=apstrHyojiTbl(P_CON_NOUHIN_KUBUN,xIdx)%>">
						</span>
						</td>
						<td nowrap class="FontSmall">配送パターン名</td>
						<td align="center" class="FontSmall">締時間</td>
						<td width="80px" rowspan="2" NOWRAP align="right">
						
						<%if apHacchuCommentRowFlg = 1 then%>
							<%if apstrHyojiTbl(P_CON_COMMENT_USE_FLG,xIdx) = "1" then%>
								<table width="100%" class="tblSearchBtn command_radius" onclick="asOpenHattyuCommentSubWin(2,<%=apstrHyojiTbl(P_CON_SHIIRE_CD,xIdx)%>,<% = apstrHyojiTbl(P_CON_HAISOU_PTRN_CD,xIdx)%>,<%=apstrHyojiTbl(P_CON_NOUHIN_KUBUN,xIdx)%>);">
								<tr>
								    <td align="center" valign="middle" style="font-size:12px;">発注コメント入力</td>
								</tr>
								</table>
							<%else%>
								&nbsp;
							<%end if%>
						<%end if%>
						</td>
						
					</tr>
					<tr>
						<!--配送パターン名-->
						<td class="FontLarge" width="*"><%=apstrHyojiTbl(P_CON_HAISOU_PTRN_NAME,xIdx)%></td>
						<!--締時間-->
						<td align="center" class="FontLarge" width="60px"><%=apstrHyojiTbl(P_CON_SHIME_TIME,xIdx)%></td>
					</tr>
					<tr>
						<td colspan="4">
						<!--納品日-->
						<table width="100%" class="tbl_radius DateTbl" align="center" border="1" bordercolor="dimgray" cellspacing="0" cellpadding="0">
							<tr class="DateTitle" valign="middle">
								<td align="center"><%=afSetDateHtml(apstrDispBaseDay,0)%></td>
								<td align="center"><%=afSetDateHtml(apstrDispBaseDay,1)%></td>
								<td align="center"><%=afSetDateHtml(apstrDispBaseDay,2)%></td>
								<td align="center"><%=afSetDateHtml(apstrDispBaseDay,3)%></td>
							</tr>
							<tr class="<%=xField_Class%>">
								<%=afSetNouhin(apstrHyojiTbl(P_CON_NOUHIN_TODAY,xIdx),xDate_Class,0,xIdx,apstrHyojiTbl(P_CON_COMMENT_TODAY,xIdx))%>
								<%=afSetNouhin(apstrHyojiTbl(P_CON_NOUHIN_1,xIdx),xDate_Class,1,xIdx,apstrHyojiTbl(P_CON_COMMENT_1,xIdx))%>
								<%=afSetNouhin(apstrHyojiTbl(P_CON_NOUHIN_2,xIdx),xDate_Class,2,xIdx,apstrHyojiTbl(P_CON_COMMENT_2,xIdx))%>
								<%=afSetNouhin(apstrHyojiTbl(P_CON_NOUHIN_3,xIdx),xDate_Class,3,xIdx,apstrHyojiTbl(P_CON_COMMENT_3,xIdx))%>
							</tr>
							<tr class="DateTitle" valign="middle">
								<td align="center"><%=afSetDateHtml(apstrDispBaseDay,4)%></td>
								<td align="center"><%=afSetDateHtml(apstrDispBaseDay,5)%></td>
								<td align="center"><%=afSetDateHtml(apstrDispBaseDay,6)%></td>
								<td align="center"><%=afSetDateHtml(apstrDispBaseDay,7)%></td>
							</tr>
							<tr class="<%=xField_Class%>">
								<%=afSetNouhin(apstrHyojiTbl(P_CON_NOUHIN_4,xIdx),xDate_Class,4,xIdx,apstrHyojiTbl(P_CON_COMMENT_4,xIdx))%>
								<%=afSetNouhin(apstrHyojiTbl(P_CON_NOUHIN_5,xIdx),xDate_Class,5,xIdx,apstrHyojiTbl(P_CON_COMMENT_5,xIdx))%>
								<%=afSetNouhin(apstrHyojiTbl(P_CON_NOUHIN_6,xIdx),xDate_Class,6,xIdx,apstrHyojiTbl(P_CON_COMMENT_6,xIdx))%>
								<%=afSetNouhin(apstrHyojiTbl(P_CON_NOUHIN_7,xIdx),xDate_Class,7,xIdx,apstrHyojiTbl(P_CON_COMMENT_7,xIdx))%>
							</tr>
						</table>
						</td>
					</tr>
					</table>
				</td>
			</tr>

			<input type="hidden" name="hidShiireCd" value="<%=xChkCd%>">
	<%xBackCd = xChkCd%>
<%Next%>
			</table>
		<tr><td>&nbsp;</td></tr>		
		
		<%
		'******* hiddenで持っていくデータ ****************************************************************
		'フェイズ,件数,企業CD,店舗CD,発注日,レコードナンバー,部門CD,発注分類CD,本部or店舗
		'各行の仕入先CD,各行の選択チェックボックス
		'*************************************************************************************************%>
			<input type="hidden" name="hidPageHoukou">
			<input type="hidden" name="hidPhase"		value="1">
			<input type="hidden" name="hidKensu"		value="<% = xIdx %>">
			<input type="hidden" name="hidTenpoCd"		value="<% = aplngTenpoCd %>">
			<input type="hidden" name="hidHacchuDay"	value="<% = apstrHacchuDay %>">
			<input type="hidden" name="hidBaseDay"		value="<% = apstrDispBaseDay %>">
			<input type="hidden" name="hidRecNum"		value="<% = aplngRecNum %>">
			<input type="hidden" name="hidBumonCd"		value="<% = aplngBumonCd %>">
			<input type="hidden" name="hidHBunruiCd"	value="<% = aplngHBunruiCd %>">
			<input type="hidden" name="hidWkTime"		value="<% = apstrWkTime %>">
			<input type="hidden" name="hidZensyuRiyou"	value="<% = apintZensyu %>">
			<input type="hidden" name="hidSyokiHyoji"	value="<% = apintDefDisp %>">
			<input type="hidden" name="hidMenuHyoji"	value="<% = apintMenuDisp %>">
			<input type="hidden" name="selKensu"		value="<% = Request("selKensu") %>">
			<input type="hidden" name="hidIchiranTime"	value="<% = cfSetDatetime()%>">
			<input type="hidden" name="hidKamoku"		value="<% = apstrKamokuCd %>">
		</form>

		<%
		'******* 個別発注入力フォーム(hiddenで持っていくデータ) ******************************************
		'企業CD,店舗CD,発注日,仕入先CD,納品日,部門CD,発注分類CD,本部or店舗,実際発注日
		'*************************************************************************************************%>
		<form action="../ghf020/default_k.asp" target="_top" method="POST" name="frmKobetsuHacchu">
			<input type="hidden" name="hidShiireCd">
			<input type="hidden" name="hidNouhinDay">
			<input type="hidden" name="hidNouhinKbn">
			<input type="hidden" name="hidHaisoPtn">
			<input type="hidden" name="hidHacchuDay"	value="<% = apstrHacchuDay %>">
			<input type="hidden" name="hidTenpoCd"		value="<% = aplngTenpoCd %>">
			<input type="hidden" name="hidBumonCd"		value="<% = aplngBumonCd %>">
			<input type="hidden" name="hidHBunruiCd"	value="<% = aplngHBunruiCd %>">
			<input type="hidden" name="hidWkTime"		value="<% = apstrWkTime %>">
			<input type="hidden" name="hidZensyuRiyou"	value="<% = apintZensyu %>">
			<input type="hidden" name="hidSyokiHyoji"	value="<% = apintDefDisp %>">
			<input type="hidden" name="hidMenuHyoji"	value="<% = apintMenuDisp %>">
			<input type="hidden" name="hidIchiranTime"	value="<% = cfSetDatetime()%>">
			<input type="hidden" name="hidKamoku"		value="<% = apstrKamokuCd %>">
		</form>
<%
'******* 個別発注コメント入力フォーム(hiddenで持っていくデータ) ******************************************
'*************************************************************************************************
%>
		<form action="comment_iphone.asp" method="post" name="frmHattyuCommentSubwin" target="subWindow" onsubmit="return false">
			<input type="hidden" name="hidTenpoCd" value="<% = aplngTenpoCd %>">
			<input type="hidden" name="hidBumonCd" value="<% = aplngBumonCd %>">
			<input type="hidden" name="hidShiireCd">
			<input type="hidden" name="hidHaisoPtnCd">
			<input type="hidden" name="hidNouhinKbn">
			<input type="hidden" name="hidWkTime" value="<% = apstrWkTime %>">
			<input type="hidden" name="hidHacchuDay" value="<%= apstrHacchuDay %>">
			<input type="hidden" name="hidBaseDay" value="<% = apstrDispBaseDay %>">
			<input type="hidden" name="hidChkWkUpdateTime" value="<%=apstrChkWkUpdateTime%>">
		</form>	
		</table>
		
	</div>

	<%'◆フッター部分◆◆◆◆◆◆◆◆
	Select Case apWkResult
		Case BUTTON_NONE
			xButtonNext=""
			xButtonBack=""
		Case BUTTON_NEXT
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' id='btnNext' style='height:20px;' onclick='asjDisable(1);document.frmKoushin.hidPageHoukou.value=1;document.frmKoushin.submit();'>"
			xButtonBack=""
		Case BUTTON_BACK
			xButtonNext=""
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' id='btnBack' style='height:20px;' onclick='asjDisable(1);document.frmKoushin.hidPageHoukou.value=2;document.frmKoushin.submit();'>"
		Case BUTTON_BOTH
			xButtonNext="<input type='button' value='次のデータ' name='btnNext' id='btnNext' style='height:20px;' onclick='asjDisable(1);document.frmKoushin.hidPageHoukou.value=1;document.frmKoushin.submit();'>"
			xButtonBack="<input type='button' value='前のデータ' name='btnBack' id='btnBack' style='height:20px;' onclick='asjDisable(1);document.frmKoushin.hidPageHoukou.value=2;document.frmKoushin.submit();'>"
	End Select

%>
	<footer class="global-footer">
	    <table width="100%" border="0" cellspacing="0" cellpadding="0">
	    <tr>
	        <td width="5%">
	        </td>
	        <td align="left" width="40%"><%=xButtonBack%></td>
	        <td align="center" width="*">
	            <font size="4pt" color="black"><%=Clng(aplngRecNum)/Clng(apintDispKensu)+1%>/<%=(Clng(apintRecCnt)+Clng(apintDispKensu)-1)\Clng(apintDispKensu)%></font>
	        </td>
	        <td align="right" width="40%"><%=xButtonNext%></td>
	        <td width="5%">
	        </td>
	    </tr>
	    </table>
	</footer>
</div>

<%'*****スライドするページ*****************************%>
<div id="divSlidePage_Detail" class="slide">
	<%Call asDetailHtml()%>
</div>

<%
'***** common_t用背景div *****
Call csCommonDivHtml_NoFrame()
%>

<%Call asJavaScript()%>

</body>
</html>
<%
End Sub
%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ時html作成
'*  引数　　　: pErr:ﾌｪｰｽﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/25 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xMsg

	Select Case Cstr(pErr)
		Case "0"
		'マスタにデータが存在しない
			xMsg="発注可能な仕入先がありません。マスタ(店舗仕入先設定等)を再度確認してください"
		Case "98"
		'マスタにデータが存在しない
			xMsg="マスタデータが削除されているので<br>処理できませんでした。"
		Case "99"
			'データベースエラー処理
			xMsg="処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	End Select	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, maximum-scale=1" />
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>発注状況一覧</title>
<link rel="StyleSheet" type="text/css" href="<%=ORDER_STYLESHEET%>">
<script src="../../common/javascript/jquery.js"></script>
<script src="../../common/javascript/tablet.js"></script>

<body>
	<%'◆ﾍｯﾀﾞｰ部分◆◆◆◆◆◆◆◆%>
	<header class="global-header">
	    <table width="100%" border="0" cellspacing="0" cellpadding="0">
	    <tr>
	        <td width="5px">&nbsp;</td>
	        <td align="left">
	            <table>
	            <tr>
	                <td>
	                    <div id="divCloseBtn" style="width:55px; height:36px; position:relative; top:0px; left:0px;">
	                        <canvas id="canvasCloseBtn" width="80px" height="36px"></canvas>
	                        <font class="arrowBtn" onclick="frmTop.submit();">トップ</font>
	                        <script>
	                        <!--
	                        cfArrowBoxFill("canvasCloseBtn", 70, 36, 9, 4, "left");
	                        cfArrowBoxStroke("canvasCloseBtn", 70, 36, 9, 4, "left", "dimgray");
	                        -->
	                        </script>
	                    </div>
	                </td>
	                <td>
	                    <div id="divCloseBtn2" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
	                        <canvas id="canvasCloseBtn2" width="85px" height="36px"></canvas>
	                        <font class="arrowBtn" onclick="frmMenu.submit();">メニュー</font>
	                        <script>
	                        <!--
	                        cfArrowBoxFill("canvasCloseBtn2", 90, 36, 9, 4, "left");
	                        cfArrowBoxStroke("canvasCloseBtn2", 90, 36, 9, 4, "left", "dimgray");
	                        -->
	                        </script>
	                    </div>
	                </td>
	                <td>
	                    <div id="divCloseBtn3" style="width:65px; height:36px; position:relative; top:0px; left:0px;">
	                        <canvas id="canvasCloseBtn3" width="65px" height="36px"></canvas>
	                        <font class="arrowBtn" onclick="frmHacchuShitei.submit();">戻　る</font>
	                        <script>
	                        <!--
	                        cfArrowBoxFill("canvasCloseBtn3", 65, 36, 9, 4, "left");
	                        cfArrowBoxStroke("canvasCloseBtn3", 65, 36, 9, 4, "left", "dimgray");
	                        -->
	                        </script>
	                    </div>
	                </td>
				</tr>
	            </table>
	        </td>
			<td width="5px">&nbsp;</td>
	    </tr>
	    </table>
		<!--発注条件指定に戻る-->
		<form action="../ghf010/default.asp" method="POST" name="frmHacchuShitei" target="_parent"></form>
		<!--ﾒﾆｭｰ画面に戻る-->
		<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent" onsubmit="return false"></form>
		<!--ﾛｸﾞｲﾝID入力画面に戻る-->
		<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false"></form>
	</header>
	<%'◆明細部分◆◆◆◆◆◆◆◆%>
	<div id="divMeisai" class="global-main">
		<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td align="center">
					<font class="fontErrorMessage" style="position:relative;top:-30px;"><%=xMsg%></font>
				</td>
			</tr>
		</table>
	</div>
</body>
</html>
<%
End Sub
%>
