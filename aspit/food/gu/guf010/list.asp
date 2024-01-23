<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 006
'*  機能概要　　　: 売掛照会の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/24 Ver 001 版数を001とする  by 林田
'*				  : 2001/05/01 Ver 002 入力ﾘｾｯﾄの位置変更　by 田中
'*				  : 2010/07/26 Ver 003 金額表示区分追加　by 樋野
'*  　　　　　　　: 2011/09/16 Rev 11.9.16 金額非表示対応、カレンダー追加 by y.ikematsu
'*				 : Rev 23.4.19 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*				 : Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
	Dim agstrKigyoMData()		'企業Mデータ
	Dim agstrKigyoCdCsv			'企業Mデータcsv
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agblnResultFlg			'検索結果フラグ
	Dim aglngKHKbnFlg			'金額表示区分表示フラグ
	Dim agEighosyoResultTbl()	'営業所リスト
	Dim agEigyoshoRcdCount		'営業所リスト数
	Dim apEigyoshoResultFlg		'営業所無しユーザ全営業所操作フラグの確認結果
	Dim apUseHacchuGroupFlg		'発注グループ利用フラグがONの企業仕入先の存在フラグ
    Dim apChoaiFlg              '帳合先モジュールからの遷移フラグ

    If Request("isChoai") = "1" Then
        apChoaiFlg = True
    Else
        apChoaiFlg = False
    End If

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>

<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = SELLING_STYLESHEET %>">
	<script src="../../common/javascript/jquery.js"></script>
	<script src="../../common/javascript/calender.js"></script>
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraCommand.location.href="command.asp";
	parent.fraMeisai.location.href="../null.asp";
}

//曜日名表示
function afGetYoubiFrom()
{
	<% csGetDayname "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day","YoubiFrom" %>
	return true;
}

function afGetYoubiTo()
{
	<% csGetDayname "document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day","YoubiTo" %>
	return true;
}

//対象期間From,To変更
function afSet_FromTo()
{

	//対象日From：前回締日
	var apstrShimeDay;
	//選択企業の締日を取得
	for (apIdx=0; apIdx<=(document.frmSearch.selKigyoList.length-1) ; apIdx++)
	{
		if (document.frmSearch.selKigyoList.options[apIdx].selected == true){
			apstrShimeDay = document.frmSearch.elements["hidShimebi" + apIdx].value;
			break;
		}	 
	}
	var apFrom_Year = Number(apstrShimeDay.substr(0,4));
	var apFrom_Month = Number(apstrShimeDay.substr(5,2));
	var apFrom_Day = Number(apstrShimeDay.substr(8,2));
	if(apstrShimeDay.substr(8,2)=="99"){
		apFrom_Month=++apFrom_Month;
		apFrom_Day=1;}
	else{
		apFrom_Day=++apFrom_Day;}
		
	for (apIdx=0; apIdx<=(document.frmSearch.TaishoFrom_Year.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoFrom_Year.options[apIdx].value == apFrom_Year){
			document.frmSearch.TaishoFrom_Year.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmSearch.TaishoFrom_Month.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoFrom_Month.options[apIdx].value == apFrom_Month){
			document.frmSearch.TaishoFrom_Month.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmSearch.TaishoFrom_Day.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoFrom_Day.options[apIdx].value == apFrom_Day){
			document.frmSearch.TaishoFrom_Day.options[apIdx].selected = true;
			break;
		}	 
	}

	//対象日To：システム日付
	var apstrSys = new Date()
	var apstrTo = new Date();
		apstrTo.setYear(Number(apFrom_Year));
		apstrTo.setMonth(Number(apFrom_Month));
		apstrTo.setDate(Number(apFrom_Day-1));
	if (apstrTo<apstrSys && document.frmSearch.selKigyoList.selectedIndex!=0){
		var apstrTo_Year = apstrTo.getYear();
		var apstrTo_Month = apstrTo.getMonth()+1;
		var apstrTo_Day = apstrTo.getDate();}
	else{
		var apstrTo_Year = apstrSys.getYear();
		var apstrTo_Month = apstrSys.getMonth()+1;
		var apstrTo_Day = apstrSys.getDate();}

	for (apIdx=0; apIdx<=(document.frmSearch.TaishoTo_Year.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoTo_Year.options[apIdx].value == apstrTo_Year){
			document.frmSearch.TaishoTo_Year.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmSearch.TaishoTo_Month.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoTo_Month.options[apIdx].value == apstrTo_Month){
			document.frmSearch.TaishoTo_Month.options[apIdx].selected = true;
			break;
		}	 
	}
	for (apIdx=0; apIdx<=(document.frmSearch.TaishoTo_Day.length-1) ; apIdx++)
	{
		if (document.frmSearch.TaishoTo_Day.options[apIdx].value == apstrTo_Day){
			document.frmSearch.TaishoTo_Day.options[apIdx].selected = true;
			break;
		}	 
	}


	afGetYoubiFrom();
	afGetYoubiTo();
	return true;
}

//金額表示区分選択値取得
function asSetDispRadio()
{
	var apIdx;
	for (apIdx = 0; apIdx < frmSearch.radKingakuHyojiKubn.length; apIdx++) {
		if (frmSearch.radKingakuHyojiKubn[apIdx].checked) {
			csSetCookie("DefaultRadio",frmSearch.radKingakuHyojiKubn[apIdx].value);
			return;
		}
	}
}
//デフォルト金額表示区分
function asSetRadio()
{
	var apIdx;
	var jchecked;
	jchecked = csGetCookie("DefaultRadio");
	for (apIdx = 0; apIdx < frmSearch.radKingakuHyojiKubn.length; apIdx++) {
		if (frmSearch.radKingakuHyojiKubn[apIdx].value == jchecked) {
			frmSearch.radKingakuHyojiKubn[apIdx].checked = true;
		}
	}
}

// --- add sta Rev 23.4.19 ---
//ｶﾚﾝﾀﾞｰ表示時ﾌﾚｰﾑ枠ｾｯﾄ
function asSetFrameSize(vFlg){
    var vMoneyFlg = document.frmSearch.hidKHKbnFlg.value;
    var xFraParentRows;
    if(vFlg == 0) {
        xFraParentRows = 195;
    } else {
        // 金額表示区分の表示状態によって高さを変える
        if (vMoneyFlg == '1'){
            xFraParentRows = 180;
        } else {
            xFraParentRows = 160;
        }
        // 営業所セレクトボックスが表示されている場合、20px高さを増やす
        if(document.getElementById("selEigyoshoList")) {
            xFraParentRows += 20;
        }
    }
    parent.document.getElementById("fraParent").rows = xFraParentRows + "px,*";
}

//ｶﾚﾝﾀﾞｰ非表示時関数
function asCloseCalenderFnc(){
	asSetFrameSize(1);
}
// --- add end Rev 23.4.19 ---

-->
</script>

<%

	'クッキー対応
	call csGetCookie
	call csSetCookie
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'仕入先営業所マスタを検索し、データを配列に格納
	if (afSelect_EigyoshoM = True) then

	'企業マスタを検索し、データを配列に格納
	'検索結果データ表示
	if (afSelect_KigyoM = True) then
	
	'金額表示区分
	if (asSet_KingakHyojiKbn = True) then
%>
	<center>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();afCommandRedraw();afGetYoubiFrom();afGetYoubiTo();
	<%if aglngKHKbnFlg = 1 then%>
		asSetRadio();
	<%end if%>	
	asSetFrameSize(1);">
	
<% ' --- add sta Rev 11.9.16 --- %>
	<%'*****カレンダーページ*******************************************%>
	<div id="divCalenderBack" align="center" style="z-index:2; position:absolute; top:0px; left:0px; margin:0px; padding:0px; width:100%;height:auto; display:none; filter:alpha(opacity=50); background-color:white;" onclick="csCloseCalender();">&nbsp;
	</div>
	<div id="divCalender" height="100%" align="center" style="display:none; width:350px; z-index:3;position:absolute; top:0px; background-color:white;">
	</div>
<% ' --- add end Rev 11.9.16 --- %>

		<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<p>
		<table>
			<tr>
			<td>
			<table WIDTH="310px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
			<%'検索結果表示件数%>
			<tr>
					
				<td NOWRAP WIDTH="60px" bgcolor="<% = SELLING_TABLE_TITLE %>" >
					<font color="white">表示件数</font>
				</td>
						
				<td NOWRAP WIDTH="170px" bgcolor="<% = SELLING_TABLE_FIELD %>" >

					<select size="1" id="selHyoujiKensuList" 
							name="selHyoujiKensuList" style="WIDTH:45px">
						<option value=5>5</option>
						<option value=10 selected>10</option>
						<option value=15>15</option>
						<option value=20>20</option>
						<option value=25>25</option>
					</select>

					件</td>
					
			<%'入力ﾘｾｯﾄの位置変更 Ver 002 by 田中----------------------------------------start%>
				<td nowrap bgcolor="<% = SELLING_TABLE_FIELD %>" width="80px">
				
					<input type="button" value="入力リセット" style="HEIGHT:20px; WIDTH:80px" id="reset1" 
						name="btnReset" onclick="reset();afGetYoubiFrom();afGetYoubiTo();
						<%if aglngKHKbnFlg = 1 then%>
							asSetRadio();
						<%end if%>	
						">
						
				</td>
			<%'-------------------------------------------------------------------------end%>
			
			</tr>

			<%
				call afCheck_EigyoshoFlg(apEigyoshoResultFlg)
                call afCheck_UseHacchuGroupFlg(apUseHacchuGroupFlg)

				if ((Session("wk_BrcCD") = "0" And apEigyoshoResultFlg) Or apUseHacchuGroupFlg) And Not apChoaiFlg then
				'営業所名
					call asEditHTML_eigyoshoM
				end if

				'企業名 
					call asEditHTML_KigyoM

				'対象期間From、対象期間To	
					call asSet_Taishokikan 

				'伝票選択区分
			%>
				<tr>
					<td NOWRAP WIDTH="60px" bgcolor="<% = SELLING_TABLE_TITLE %>" >
						<font color="white">表示</font>
					</td>
					<td NOWRAP WIDTH="250px" bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">

						<select size="1" id="selHyoujiList" name="selHyoujiList" style="WIDTH:100px">
							<option value=0 >全伝票</option>
							<option value=1 selected>差額有りのみ</option>
						</select>

					</td>
				</tr>
			<%
				'金額表示区分
				if aglngKHKbnFlg = 1 then		'金額表示区分・表示あり
			%>
					<tr style="HEIGHT: 25px">
						<td nowrap width="85px" bgcolor="<% = SELLING_TABLE_TITLE %>">
							<font color="white">金額表示区分</font></td>
						<td colspan="3" nowrap width="210px" bgcolor="<% = SELLING_TABLE_FIELD %>">
							<input type="radio" name="radKingakuHyojiKubn" value="0" checked>本部金額
							<input type="radio" name="radKingakuHyojiKubn" value="1">店舗金額
						</td>
					</tr>
			<%  else %>
					<input name="radKingakuHyojiKubn" type="hidden" value="0">
			<%	end if
			%>		
			</table>
			</td>
			</tr>
		</table>
		</P>	
				<INPUT type="hidden" name="hidSiiresakiCd" value=<%=Session("wk_ComCD")%>>
				<INPUT type="hidden" name="hidKHKbnFlg" value="<%=aglngKHKbnFlg%>">
				<INPUT type="hidden" name="isChoai" value="<%=Request("isChoai")%>">
		</form>

	</body>
	</center>
	
</html>
<%
	end if
	end if
	end if
	
end sub
%>

<% 
Sub asEditHTML_eigyoshoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_eigyoshoM() 
'*  版数　　　: 001
'*  機能概要　: 仕入先営業所マスタ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 23.4.19 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*            : Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************	
	Dim aplngIdx	'カウンタ
%>
	<tr>
		<td NOWRAP WIDTH="60px" HEIGHT="20px" bgcolor="<% = SELLING_TABLE_TITLE %>" >
			<font color="white">営業所名</font>
		</td>
		<td NOWRAP WIDTH="250px" HEIGHT="20px" bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selEigyoshoList" name="selEigyoshoList" style="WIDTH:250px">
                <% If apUseHacchuGroupFlg Then %>
                    <option value="9999">全ての営業所</option>
                <% Else %>
                    <option value="9999" selected>全ての営業所</option>
                <% End If %>
				<option value="0">営業所設定無し</option>

				<% for aplngIdx = 0 To agEigyoshoRcdCount -1 %>
                    <% ' 発注グループがONの場合は初期選択をログインユーザの営業所とする %>
                    <% If apUseHacchuGroupFlg And CStr(agEighosyoResultTbl(0,aplngIdx)) = Session("wk_BrcCD") Then %>
                        <option value="<%= agEighosyoResultTbl(0,aplngIdx) %>" selected><%= agEighosyoResultTbl(1,aplngIdx) %></option>
                    <% Else %>
                        <option value="<%= agEighosyoResultTbl(0,aplngIdx) %>"><%= agEighosyoResultTbl(1,aplngIdx) %></option>
                    <% End If %>
				<% Next %>
			</select>
		</td>
	</tr>
<% end sub %>

<%
Sub asEditHTML_KigyoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_KigyoM() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/24 Ver 001 版数を001とする  by 林田
'************************************************************************

	Dim aplngIdx		'ループカウンタ
	
%>
	<tr>
		<td NOWRAP WIDTH="60px" HEIGHT="20px" bgcolor="<% = SELLING_TABLE_TITLE %>" >
		<font color="white">企業名</font>
		</td>
		<td NOWRAP WIDTH="250px" HEIGHT="20px" bgcolor="<% = SELLING_TABLE_FIELD %>" colspan="2">
			<select size="1" id="selKigyoList" name="selKigyoList" style="WIDTH:250px" OnChange="afSet_FromTo();">
				<option value="NOSELECT" selected>選択なし</option>
			<%
			aplngIdx = 0
			Do until aplngIdx > ubound(agstrKigyoMData,2)  
			%>
				<option value="<% = agstrKigyoMData(0,aplngIdx) %>"><% = agstrKigyoMData(1,aplngIdx) %></option>
			<%		
				aplngIdx = aplngIdx + 1
			Loop
			%>
			</select>
				<INPUT type="hidden" name="hidShimebi0" value="<%=left(Format(dateadd("d",-1,left(Format(dateadd("m",-1,now),"yyyy/mm/dd"),8) & "01"),"yyyy/mm/dd"),8) & "99"%>">
			<%
			aplngIdx = 0
			Do until aplngIdx > ubound(agstrKigyoMData,2)  
				if len(agstrKigyoMData(2,aplngIdx))=2 then
					if cint(agstrKigyoMData(2,aplngIdx))>day(date) then
						agstrKigyoMData(2,aplngIdx) = year(dateadd("m",-2,date)) & "/" & right ("0" & month(dateadd("m",-2,date)),2) & "/" & right("0" & agstrKigyoMData(2,aplngIdx),2)
					else
						agstrKigyoMData(2,aplngIdx) = year(dateadd("m",-1,date)) & "/" & right ("0" & month(dateadd("m",-1,date)),2) & "/" & right("0" & agstrKigyoMData(2,aplngIdx),2)
					end if	
				end if
			%>
				<INPUT type="hidden" name="hidShimebi<%=aplngIdx+1%>" value="<% = agstrKigyoMData(2,aplngIdx) %>">
			<%		
				aplngIdx = aplngIdx + 1
			Loop
			%>
		</td>
	</tr>
<%
end sub
%>

<%
Sub asSet_Taishokikan()
'************************************************************************
'*  関数名　　: Sub asSet_Taishokikan() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の対象期間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: デフォルト値：システム日付～システム日付の1ヶ月後
'*  更新履歴　: 2000/01/19 Ver 001 版数を001とする  by 中本
'*  　　　　　: 2011/09/16 Rev 11.9.16 カレンダー追加 by y.ikematsu
'************************************************************************
	Dim apintIdx		'ループカウンタ
	Dim apstrYearFrom
	Dim apstrMonthFrom
	Dim apstrDayFrom
	Dim apstrYearTo
	Dim apstrMonthTo
	Dim apstrDayTo

'	if right(agstrKigyoMData(2,0),2)="99" then
'		agstrKigyoMData(2,0) = DateAdd("m",1,left(agstrKigyoMData(2,0),8) & "01")
'	else
'		agstrKigyoMData(2,0) = DateAdd("d",1,agstrKigyoMData(2,0))
'	end if
		
	apstrYearFrom  = Year(Format(dateadd("m",-1,now),"yyyy/mm/dd"))
	apstrMonthFrom = Month(Format(dateadd("m",-1,now),"yyyy/mm/dd"))
	apstrDayFrom   = 1
	apstrYearTo  = Year(Date())
	apstrMonthTo = Month(Date())
	apstrDayTo   = Day(Date())
'	apstrYearTo  = Year(Dateadd("m",1,Date()))
'	apstrMonthTo = Month(Dateadd("m",1,Date()))
'	apstrDayTo   = Day(Dateadd("m",1,Date()))
'	apstrYearTo  = Year(dateadd("d",-1,Dateadd("m",1,agstrKigyoMData(2,0))))
'	apstrMonthTo = Month(dateadd("d",-1,Dateadd("m",1,agstrKigyoMData(2,0))))
'	apstrDayTo   = Day(dateadd("d",-1,Dateadd("m",1,agstrKigyoMData(2,0))))

	'HTML作成
	%>
	
	<tr>
		<td NOWRAP WIDTH="80px" HEIGHT="20px" bgcolor="<% = SELLING_TABLE_TITLE %>" ROWSPAN="2">
			<font color="white">売上日</font>
		</td>

		<td noWrap width="250px" HEIGHT="20px" bgcolor=<% = SELLING_TABLE_FIELD %> colspan="2">

			<!--年-->
			<select size="1" id="TaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px"
						     onChange=afGetYoubiFrom();>
				<%	For apintIdx = Clng(Year(Date())) - 2 to Clng(Year(Date())) + 2	%>
						<option value="<%=apintIdx%>" 
								<%If Clng(apintIdx) = Clng(apstrYearFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--月-->
			<select size="1" id="TaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" 
							 onChange=afGetYoubiFrom();>
				<%	For apintIdx = 1 to 12	%>
						<option value="<%=Right("0" & apintIdx,2)%>"
								<%If Clng(apintIdx) = Clng(apstrMonthFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--日-->
			<select size="1" id="TaishoFrom_Day" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiFrom();>
				<%	For apintIdx = 1 to 31	%>
						<option value="<%=Right("0" & apintIdx,2)%>"
								<%If Clng(apintIdx) = Clng(apstrDayFrom) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="YoubiFrom"></FONT>
<% ' --- add sta Rev 11.9.16 --- %>
			<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
				 onclick="asSetFrameSize(0);
						  csSetCalender('TaishoFrom_Year','TaishoFrom_Month','TaishoFrom_Day','売上日(FROM)',null,afGetYoubiFrom,'<%=Clng(Year(Date())) - 2%>','<%=Clng(Year(Date())) + 2%>');
					      csSetCloseCalender(asCloseCalenderFnc);">
<% ' --- add end Rev 11.9.16 --- %>
			&nbsp;～　
		</td>
		</tr>
		<tr>
		<td noWrap width="250px" HEIGHT="20px" bgcolor=<% = SELLING_TABLE_FIELD %> colspan="2">

			<!--年-->
			<select size="1" id="TaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = Clng(Year(Date())) - 2 to Clng(Year(Date())) + 2	%>
						<option value="<%=apintIdx%>" 
								<%If Clng(apintIdx) = Clng(apstrYearTo) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--月-->
			<select size="1" id="TaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = 1 to 12	%>
						<option value="<%=Right("0" & apintIdx,2)%>"
								<%If Clng(apintIdx) = Clng(apstrMonthTo) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--日-->
			<select size="1" id="TaishoTo_Day" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = 1 to 31	%>
						<option value="<%=Right("0" & apintIdx,2)%>"
								<%If Clng(apintIdx) = Clng(apstrDayTo) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="YoubiTo"></FONT>
<% ' --- add sta Rev 11.9.16 --- %>
			<img src="../images/calender.gif" valign="middle" class="point" width="15px" height="16px" alt="カレンダーを表示します"
				 onclick="asSetFrameSize(0);
						  csSetCalender('TaishoTo_Year','TaishoTo_Month','TaishoTo_Day','売上日(TO)',null,afGetYoubiTo,'<%=Clng(Year(Date())) - 2%>','<%=Clng(Year(Date())) + 2%>');
					      csSetCloseCalender(asCloseCalenderFnc);">
<% ' --- add end Rev 11.9.16 --- %>
		</td>

	</tr>
<%
end sub
%>

<%
function afCheck_EigyoshoFlg(ByRef apEigyoshoResultFlg)
'************************************************************************
'*  関数名　　: function afCheck_EigyoshoFlg() 
'*  版数　　　: 001
'*  機能概要　: 営業所無しユーザ全営業所操作フラグの確認
'*  引数　　　: apEigyoshoResultFlg 営業所無しユーザ全営業所操作フラグの確認結果
'*  戻り値　　: 処理が成功した場合はTrue、失敗した場合はFalse
'*  備考　　　:
'*  更新履歴　: V2A9-488トーホー様買掛システム（1次フェーズ） by 中間
'************************************************************************
	Dim xSql
	Dim xRcdCount
	Dim xResultTbl()

	apEigyoshoResultFlg = False
	afCheck_EigyoshoFlg = True

	xSql = "SELECT "
	xSql = xSql & "    M_仕入先.仕入先CD "
	xSql = xSql & "    , M_仕入先.営業所無しユーザ全営業所操作フラグ "
	xSql = xSql & "FROM "
	xSql = xSql & "    M_仕入先 "
	xSql = xSql & "WHERE "
	xSql = xSql & "    M_仕入先.仕入先CD = " & Session ("wk_ComCD")
	xSql = xSql & "    AND M_仕入先.営業所無しユーザ全営業所操作フラグ = 1"

	apEigyoshoResultFlg = cfMkArraySearchData(xSql,xRcdCount,xResultTbl,True)
	select case apEigyoshoResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		apEigyoshoResultFlg = False
		exit function
	case SQL_NG
	'Dbエラー時処理
		afCheck_EigyoshoFlg = False
		call csOutputLogTxt(err.number, "afCheck_EigyoshoFlg(list.asp):" & err.Description, "Error", "guf010")
		call asErrorHTML_KigyoM()
		exit function
	case else
		apEigyoshoResultFlg = True
	end select

end function
%>

<%
function afCheck_UseHacchuGroupFlg(ByRef apUseHacchuGroupFlg)
'************************************************************************
'*  関数名　　: function afCheck_UseHacchuGroupFlg() 
'*  版数　　　: 001
'*  機能概要　: 発注グループ利用フラグがONの企業仕入先が存在する仕入先かどうかの確認
'*  引数　　　: apUseHacchuGroupFlg 発注グループ利用フラグがONの企業仕入先の存在チェック結果
'*  戻り値　　: 処理が成功した場合はTrue、失敗した場合はFalse
'*  備考　　　:
'*  更新履歴　: Rev 24.1.11 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
	Dim xSql
	Dim xRcdCount
	Dim xResultTbl()

	apUseHacchuGroupFlg = False
	afCheck_UseHacchuGroupFlg = True

    xSql = "SELECT [仕入先CD],[ﾄｰﾎｰ発注グループ利用フラグ] "
    xSql = xSql & "FROM [M_企業仕入先] WITH (NOLOCK) "
    xSql = xSql & "WHERE [仕入先CD] = " & Session("wk_ComCD")
    xSql = xSql & " AND [ﾄｰﾎｰ発注グループ利用フラグ] = 1 "

	apUseHacchuGroupFlg = cfMkArraySearchData(xSql,xRcdCount,xResultTbl,True)
	select case apUseHacchuGroupFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		apUseHacchuGroupFlg = False
		exit function
	case SQL_NG
	'Dbエラー時処理
		afCheck_UseHacchuGroupFlg = False
		call csOutputLogTxt(err.number, "afCheck_UseHacchuGroupFlg(list.asp):" & err.Description, "Error", "guf010")
		call asErrorHTML_KigyoM()
		exit function
	case else
		apUseHacchuGroupFlg = True
    call csOutputLogTxt(err.number, xSql, "Error", "guf010")
	end select

end function
%>

<%
function afSelect_EigyoshoM()
'************************************************************************
'*  関数名　　: function afSelect_EigyoshoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の営業所名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 23.4.19 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
	Dim xSql
	Dim apEigyoshoResultFlg

	afSelect_EigyoshoM = True

	xSql = "SELECT "
	xSql = xSql & "    M_仕入先営業所.営業所CD "
	xSql = xSql & "    , M_仕入先営業所.営業所略称 "
	xSql = xSql & "FROM "
	xSql = xSql & "    M_仕入先営業所 "
	xSql = xSql & "WHERE "
	xSql = xSql & "    M_仕入先営業所.仕入先CD = " & Session ("wk_ComCD")
	xSql = xSql & "ORDER BY "
	xSql = xSql & "    M_仕入先営業所.営業所CD "

	apEigyoshoResultFlg = cfMkArraySearchData(xSql,agEigyoshoRcdCount,agEighosyoResultTbl,True)
	select case apEigyoshoResultFlg
	case SQL_NG
	'Dbエラー時処理
		afSelect_EigyoshoM = False
		call csOutputLogTxt(err.number, "afSelect_EigyoshoM(list.asp):" & err.Description, "Error", "guf010")
		call asErrorHTML_KigyoM()
		exit function
	end select

end function
%>

<%
function afSelect_KigyoM()
'************************************************************************
'*  関数名　　: Sub afSelect_KigyoM() 
'*  版数　　　: 003
'*  機能概要　: 検索条件部の企業名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 林田
'*			  : 2001/04/02 Ver 002 企業名称⇒企業略称に変更
'*			  : 2024/01/11 Rev 24.1.11 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
	Dim xSql
    xSql = ""

	afSelect_KigyoM = True

	'HTML作成
    If apChoaiFlg Then
        '帳合先モジュールの場合
        xSql = xSql & " SELECT"
        xSql = xSql & "    M_企業.企業CD"
        xSql = xSql & "    ,M_企業.企業略称"
        xSql = xSql & "    ,MIN("
        xSql = xSql & "         CASE"
        xSql = xSql & "             WHEN MAX買掛.締年月日 IS NULL"
        xSql = xSql & "                 THEN convert(VARCHAR, M_企業仕入先.締日)"
        xSql = xSql & "             ELSE MAX買掛.締年月日"
        xSql = xSql & "             END"
        xSql = xSql & "     )"
        xSql = xSql & " FROM M_企業選択 WITH (NOLOCK)"
        xSql = xSql & " INNER JOIN M_ﾄｰﾎｰ取引帳合先店舗関連 WITH (NOLOCK)"
        xSql = xSql & "    ON M_企業選択.仕入先CD = M_ﾄｰﾎｰ取引帳合先店舗関連.メーカー仕入先CD"
        xSql = xSql & "    AND M_企業選択.企業CD = M_ﾄｰﾎｰ取引帳合先店舗関連.企業CD"
        xSql = xSql & " INNER JOIN M_企業 WITH (NOLOCK)"
        xSql = xSql & "    ON M_企業.企業CD = M_ﾄｰﾎｰ取引帳合先店舗関連.企業CD"
        xSql = xSql & " LEFT JOIN M_企業仕入先 WITH (NOLOCK)"
        xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業選択.企業CD"
        xSql = xSql & "    AND M_企業仕入先.仕入先CD = M_企業選択.仕入先CD"
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "     SELECT"
        xSql = xSql & "         企業CD"
        xSql = xSql & "         ,仕入先CD"
        xSql = xSql & "         ,MAX(買掛締年月日) AS 締年月日"
        xSql = xSql & "     FROM "
        xSql = xSql & "         S_買掛締F WITH (NOLOCK)"
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "         企業CD"
        xSql = xSql & "         , 仕入先CD"
        xSql = xSql & " ) MAX買掛"
        xSql = xSql & "    ON M_企業選択.仕入先CD = MAX買掛.仕入先CD"
        xSql = xSql & "    AND M_企業選択.企業CD = MAX買掛.企業CD"
        xSql = xSql & " WHERE M_ﾄｰﾎｰ取引帳合先店舗関連.帳合仕入先CD = " & Session("wk_ComCD")
        xSql = xSql & " GROUP BY"
        xSql = xSql & "     M_企業.企業CD"
        xSql = xSql & "     ,M_企業.企業略称"
        xSql = xSql & " ORDER BY M_企業.企業CD"
    Else
        '帳合先モジュールでない場合
        xSql = xSql & " SELECT DISTINCT"
        xSql = xSql & "     M_企業仕入先.企業CD"
        xSql = xSql & "    ,M_企業.企業略称"
        xSql = xSql & "    ,CASE WHEN MAX買掛.締年月日 IS NULL "
        xSql = xSql & "        THEN convert(varchar,M_企業仕入先.締日) ELSE MAX買掛.締年月日 END"
        xSql = xSql & " FROM M_企業選択 WITH (NOLOCK)"
        xSql = xSql & " INNER JOIN M_企業仕入先 WITH (NOLOCK)"
        xSql = xSql & "    ON M_企業選択.仕入先CD = M_企業仕入先.仕入先CD"
        xSql = xSql & "    AND M_企業選択.企業CD = M_企業仕入先.企業CD"
        xSql = xSql & " INNER JOIN M_企業 WITH (NOLOCK)"
        xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "     SELECT"
        xSql = xSql & "         企業CD"
        xSql = xSql & "         ,仕入先CD"
        xSql = xSql & "         ,MAX(買掛締年月日) AS 締年月日"
        xSql = xSql & "     FROM "
        xSql = xSql & "         S_買掛締F WITH (NOLOCK)"
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "         企業CD"
        xSql = xSql & "         ,仕入先CD"
        xSql = xSql & " ) MAX買掛"
        xSql = xSql & "    ON M_企業選択.仕入先CD = MAX買掛.仕入先CD"
        xSql = xSql & "    AND M_企業選択.企業CD = MAX買掛.企業CD"
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "     SELECT"
        xSql = xSql & "         仕入先CD"
        xSql = xSql & "         ,企業CD"
        xSql = xSql & "         ,営業所CD"
        xSql = xSql & "     FROM"
        xSql = xSql & "         M_仕入先営業所設定 WITH (NOLOCK)"
        xSql = xSql & "     GROUP BY"
        xSql = xSql & "         仕入先CD"
        xSql = xSql & "         ,企業CD"
        xSql = xSql & "         ,営業所CD"
        xSql = xSql & " ) M_仕入先営業所設定"
        xSql = xSql & "     ON M_企業仕入先.企業CD = M_仕入先営業所設定.企業CD"
        xSql = xSql & "     AND M_企業仕入先.仕入先CD = M_仕入先営業所設定.仕入先CD"
        xSql = xSql & " WHERE"
        xSql = xSql & "    M_企業仕入先.仕入先CD = " & Session("wk_ComCD")
        '発注グループを使用しない企業の場合は営業所CDで絞込を行う
        xSql = xSql & "    AND ("
        xSql = xSql & "        CASE"
        xSql = xSql & "            WHEN M_企業仕入先.ﾄｰﾎｰ発注グループ利用フラグ = 0"
        xSql = xSql & "                THEN IsNull(M_仕入先営業所設定.営業所CD, 0)"
        xSql = xSql & "            ELSE " & Session("wk_BrcCD")
        xSql = xSql & "            END"
        xSql = xSql & "        ) = " & Session("wk_BrcCD")
        xSql = xSql & " ORDER BY M_企業仕入先.企業CD"
    End If

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xSql,aglngTotalData,agstrKigyoMData,True)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		afSelect_KigyoM = False
		call asNullHTML_KigyoM()
		exit function
	case SQL_NG
	'Dbエラー時処理
		afSelect_KigyoM = False
		call csOutputLogTxt(err.number, "afSelect_KigyoM(list.asp):" & err.Description, "Error", "guf010")
		call asErrorHTML_KigyoM()
		exit function
	end select

	Dim xIdx
	Dim wkKigyocd
	For xIdx = 0 To (aglngTotalData - 1)
		wkKigyocd = agstrKigyoMData(0,xIdx)
		If xIdx < (aglngTotalData - 1) Then
			wkKigyocd = wkKigyocd & ","
		End If
		agstrKigyoCdCsv = agstrKigyoCdCsv & wkKigyocd	
	Next
end function
%>

<%
function asSet_KingakHyojiKbn()
'************************************************************************
'*  関数名　　: Sub asSet_KingakHyojiKbn() 
'*  版数　　　: 001
'*  機能概要　: 金額表示区分の表示判定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/07/26 Ver 001 版数を001とする  by 樋野
'*  　　　　　: 2011/09/16 Rev 11.9.16 金額非表示、帳票タイトル選択追加対応 by y.ikematsu
'************************************************************************
	Dim xSql

	asSet_KingakHyojiKbn = True
	
	aglngKHKbnFlg = 1

	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "   M_店舗.企業CD"
	xSql = xSql & "  ,M_店舗.店舗CD"
	xSql = xSql & "  ,M_店舗.FC区分"
	xSql = xSql & " FROM M_店舗 "
	xSql = xSql & " INNER JOIN M_店舗仕入先選択 ON "
' --- upd sta Rev 11.9.16 ---
	'xSql = xSql & "   M_店舗仕入先選択.仕入先CD = " & Session("wk_ComCD")
	xSql = xSql & "   M_店舗仕入先選択.企業CD = M_店舗.企業CD AND "
	xSql = xSql & "   M_店舗仕入先選択.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " INNER JOIN M_企業仕入先 ON "
	xSql = xSql & "   M_企業仕入先.企業CD = M_店舗.企業CD "
' --- upd end Rev 11.9.16 ---

	xSql = xSql & " WHERE M_店舗.企業CD IN (" & agstrKigyoCdCsv & ")"
	xSql = xSql & "   AND   M_店舗.FC区分 = 1  "
' --- upd sta Rev 11.9.16 ---
	'xSql = xSql & "   AND   M_店舗.店舗CD = M_店舗仕入先選択.店舗CD  " 
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = " & Session("wk_ComCD")
	xSql = xSql & "   AND M_企業仕入先.仕入先CD = " & Session("wk_ComCD")
	xSql = xSql & "   AND M_企業仕入先.店舗仕入単価設定区分 <> 1 "
' --- upd end Rev 11.9.16 ---
	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xSql,aglngTotalData,agstrTblData,True)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		aglngKHKbnFlg = 0
		exit function
	case SQL_NG
	'Dbエラー時処理
		asSet_KingakHyojiKbn = False
		aglngKHKbnFlg = 0
		call csOutputLogTxt(err.number, "asSet_KingakHyojiKbn(list.asp):" & err.Description, "Error", "guf010")
		call asErrorHTML_KigyoM()
		exit function
	end select
end function
%>

<%
Sub asNullHTML_KigyoM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_KigyoM() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
	%>

	<script language="JavaScript">
	<!--
	function asKigyoM_NONE_HTML()
	{
		parent.location.href="data_none.asp?xMsg=企業マスタにデータがありませんでした";
	}
	-->
	</script>
	<body onload="asKigyoM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asNullHTML_SiireM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_SiireM() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
	%>

	<script language="JavaScript">
	<!--
	function asSiireM_NONE_HTML()
	{
		parent.location.href="data_none.asp?xMsg=仕入先マスタにデータがありませんでした";
	}
	-->
	</script>
	<body onload="asSiireM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_KigyoM()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_KigyoM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
	%>

	<script language="JavaScript">
	<!--
	function asKigyoM_ERROR_HTML()
	{
		parent.location.href="data_none.asp?xMsg=処理がタイムアウトになりました<br>時間をおいて再度実行してください";
	}
	-->
	</script>
	<body onload="asKigyoM_ERROR_HTML();">
	</body>
	</html>
<%
end sub
%>
