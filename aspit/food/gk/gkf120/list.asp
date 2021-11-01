<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 買掛照会の検索画面を作成
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2001/05/01 Ver 002 入力ﾘｾｯﾄの位置変更　by 田中
'*              : 2007/01/23 Rev 7.1.19 FCザー対応 by 香山
'*              : 2008/01/10 Rev 8.1.10 SQLServer2005互換性モードでの不具合に対応 by 安倍
'*              : Rev 19.5.08  軽減税率対応(s-57)のため処理を追加 by 小川
'*              : Rev 20.9.3   No.152 PHPバージョンアップ（s-1065） POPUP起動対応 by 吉村み
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
	Dim agstrSiiesakiMData()	'仕入先Mデータ
	Dim aglngSiiresakiCnt		'仕入先M検索データ総数
	Dim agstrKigyoShime			'締日(企業)
	Dim agblnResultFlg			'検索結果フラグ
	Dim aglngKigyoCd			'企業コード
	Dim agstrMsg				'メッセージ
	Dim agstrTenpoMData()		'店舗Mデータ
	Dim aglngTenpoCnt			'店舗M検索データ総数
	Dim aglngTenpoCd			'ログイン店舗CD
	Dim aglngTenpoKbn			'店舗区分
	Dim agstrProcID             'プログラムID
	Dim agstrKigyoMData()       '企業用配列
	Dim aglngKigyoCnt			'企業M検索データ総数
	Dim agFCKubnFlg				'FC区分フラグ
    Dim agstrSysDate			'システム日付
    Dim hdnParFlg               'POPUPﾌﾗｸﾞ
    hdnParFlg = Request("hdnParFlg")

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>

<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw(hdnParFlg)
{
    parent.fraCommand.location.href="command.asp?hdnParFlg=" + hdnParFlg;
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
	apstrShimeDay = "";
	//選択企業の締日を取得
	for (apIdx=0; apIdx<=(document.frmSearch.selShiiresaki.length-1) ; apIdx++)
	{
		if (document.frmSearch.selShiiresaki.options[apIdx].selected == true){
			if (document.frmSearch.hidProcID.value == "GKF122"){
				apstrShimeDay = document.frmSearch.elements["hidShimebi_" + document.frmSearch.selKigyo.value + "_" + document.frmSearch.selShiiresaki.value].value;
			}
			else{
				apstrShimeDay = document.frmSearch.elements["hidShimebi_" + document.frmSearch.hidKigyoCd.value + "_" + document.frmSearch.selShiiresaki.value].value;
			}
			break;
		}	 
	}
	var apFrom_Year = Number(apstrShimeDay.substr(0,4));
	var apFrom_Month = Number(apstrShimeDay.substr(5,2));
	var apFrom_Day = Number(apstrShimeDay.substr(8,2));
	if(apstrShimeDay.substr(8,2)=="99"){
		apFrom_Month=++apFrom_Month;
		if (apFrom_Month=="13"){
			apFrom_Month=1;
			apFrom_Year=++apFrom_Year;}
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
	if (apstrTo<apstrSys && document.frmSearch.selShiiresaki.selectedIndex!=0){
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

var subWin;
function asCloseSubwin()
{
	if (subWin==null){
	
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}

// 仕入先検索サブウィンドウ呼び出し
function asOpenSiireSubWinFC(apstrSiire,apstrKigyoCd){
	var url
	var option

	url = '../../subwin/shiire_search/siire_serch.asp?hidKigyoCd=' + apstrKigyoCd + '&hidTenpoCd=NOSELECT' + '&ctlShiiresaki=' + apstrSiire + '&hidOptionCd=1' ;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

// 店舗検索サブウィンドウ呼び出し
function asOpenTenpoSubWinFC(apstrTenpo,apstrKigyo){
	var url
	var option
	var apstrShiiresakiCd

	//仕入先指定無し
	if (frmSearch.selShiiresaki.value == 0){
		apstrShiiresakiCd = null;
	}
	else{
		apstrShiiresakiCd = frmSearch.selShiiresaki.value;
	}

	url = '../../subwin/tenpo_search/tenpo_serch.asp?hidKigyoCd=' + apstrKigyo + '&ctlTenpoCd=' + apstrTenpo + '&hidShiiresakiCd=' + apstrShiiresakiCd + '&hidClosedTempoFlg=1';

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}
//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmSearch.selHyoujiKensuList.value=jchkNo;	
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

	'企業コードセット
	aglngKigyoCd = Session("wk_ComCD")
	'店舗コード取得
	aglngTenpoCd = Session("wk_BrcCd")
	'店舗区分取得
	aglngTenpoKbn = Session("WK_COMTYPE")
	'プログラムID
	agstrProcID = Session("PROCID")

	'DB接続
	If Not(cfConnectDatabase) Then
		agintError=99
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description, "Error", agstrProcID)
		call asErrorHTML()
		Exit Sub
	End If

	'FC区分=1の存在ﾁｪｯｸ
	if afFCCheck = false then exit sub

	'GKF120
	if agstrProcID = "GKF120" then
		'企業選択マスタを検索し、データを配列に格納
		if (afSelect_KigyoSentakuM = False) then Exit Sub

		'店舗マスタを選択してデータを配列に格納
		if afSelect_TenpoM = False Then Exit Sub

		' 仕入先を上位にして店舗とリストボックスを関連付ける
		cgstrSecondValueNm = "valTenpo"
		cgstrSecondTextNm  = "txtTenpo"
		cgstrSecondCountNm = "cntTenpo"
		Call csMoveArray(agstrSiiesakiMData, cgintFirst)
		Call csMoveArray(agstrTenpoMData, cgintSecond)
		Call csMakeSecondArray(agblnResultFlg, aglngSiiresakiCnt, 0, 0, 1, 2)
		Call csResetSel
		Call csChgSecondListValue

	'GKF122
	else
		'企業を検索し、データを配列に格納
		if afSelect_KigyoFC = False then Exit Sub

		'仕入先を検索し、データを配列に格納
		if afSelect_ShiiresakiFC = False then Exit Sub

		'店舗を検索し、データを配列に格納
		if afSelect_TenpoFC = False then Exit Sub

		'リストボックス作成(第二階層)
		cgstrSecondValueNm	= "valShiire"								'仕入先リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtShiire"									'仕入先リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntShiire"								'仕入先リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrKigyoMData,cgintFirst)					'配列セット(企業)
		call csMoveArray(agstrSiiesakiMData,cgintSecond)				'配列セット(仕入先)
		call csMakeSecondArray(agblnResultFlg,aglngKigyoCnt,0,3,0,1)	'Java配列セット

		'リストボックス作成(第三階層)
		cgstrThirdValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
		cgstrThirdTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
		cgstrThirdCountNm	= "cntTenpo"								'店舗リスト企業毎カウント JAVA格納配列名
		call csMoveArray(agstrTenpoMData,cgintThird)					'配列セット(店舗)
		call csMakeThirdArray(agblnResultFlg,aglngKigyoCnt,0,3,0,3,2,0,1)	'Java配列セット

		call csChgSecondListValue
		call csChgThirdListValue

	end if

	'検索結果データ表示
	if (afGetKigyoShime = False) then Exit Sub

	'データベース接続解除
	call cfCloseDatabase

%>
	<center>
	<% if agstrProcID = "GKF122" then %> 
	<body onload="document.frmSearch.selHyoujiKensuList.focus();afCommandRedraw(<%=hdnParFlg%>);afGetYoubiFrom();afGetYoubiTo();
		asSetKensu();
		<%if agFCKubnFlg = 1 then%>
			asSetRadio();
		<%end if%>
		afSet_FromTo();
		csChgSecondListValue(frmSearch.selShiiresaki,frmSearch.selKigyo.selectedIndex,null,false,false,valShiire,txtShiire,cntShiire,0,true);
		csChgThirdListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,frmSearch.selShiiresaki.selectedIndex,null,false,false,false,valTenpo,txtTenpo,cntTenpo,0,true);
        afInnerHTML(frmSearch.selKigyo.selectedIndex);"
		onunload="asCloseSubwin();">
	<% elseif aglngTenpoKbn = 3 then %>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();afCommandRedraw(<%=hdnParFlg%>);afGetYoubiFrom();afGetYoubiTo();
		asSetKensu();
		<%if agFCKubnFlg = 1 then%>
			asSetRadio();
		<%end if%>
		csChgSecondListValue(frmSearch.selTenpo, frmSearch.selShiiresaki.selectedIndex, null, false, true, valTenpo, txtTenpo, cntTenpo);"
		onunload="asCloseSubwin();">
	<% else %>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();afCommandRedraw(<%=hdnParFlg%>);afGetYoubiFrom();afGetYoubiTo();
		asSetKensu();"
		onunload="asCloseSubwin();">
	<% end if %>

		<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<p>
		<table>
			<tr>
			<td>
			<table WIDTH="400px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
				<%'検索結果表示件数%>
				<tr style="HEIGHT:25px">
									
					<td NOWRAP WIDTH="80px" bgcolor="<% = BUYING_TABLE_TITLE %>" >
						<font color="white">表示件数</font>
					</td>
										
					<td NOWRAP WIDTH="180px" bgcolor="<% = BUYING_TABLE_FIELD %>" >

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
					<td nowrap bgcolor="<% = BUYING_TABLE_FIELD %>" width="80px">
				
						<input type="button" value="入力リセット" style="HEIGHT:20px; WIDTH:80px" id="reset1" 
							name="btnReset" onclick="reset();afGetYoubiFrom();afGetYoubiTo();afSet_FromTo();
													 asSetKensu();
													<%if aglngTenpoKbn = 3 and agFCKubnFlg = 1 then%>
														asSetRadio();
													<%end if%>
													">
							
					</td>
					<%'-------------------------------------------------------------------------end%>
			 
				</tr>
				
		<%	'仕入先名 
				call asEditHTML_SiireM

			'対象期間From、対象期間To	
				call asSet_Taishokikan 

			'伝票選択区分
		%>
				<tr style="HEIGHT:25px">
					<td NOWRAP WIDTH="80px" bgcolor="<% = BUYING_TABLE_TITLE %>" >
						<font color="white">表示</font>
					</td>
					<td NOWRAP WIDTH="250px" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2">

						<select size="1" id="selHyoujiList" name="selHyoujiList" style="WIDTH:100px">
							<option value=0 >全伝票</option>
							<option value=1 selected>差額有りのみ</option>
							<option value=2 >新規伝票のみ</option>
						</select>

					</td>
				</tr>

				<!--金額表示区分-->
				<%if aglngTenpoKbn = 3 and agFCKubnFlg = 1 then%>
				<tr style="HEIGHT: 25px">
					<td nowrap width="85px" bgcolor="<% = BUYING_TABLE_TITLE %>">
						<font color="white">金額表示区分</font></td>
					<td colspan="3" nowrap width="210px" bgcolor="<% = BUYING_TABLE_FIELD %>">
						<input type="radio" name="radKingakuHyojiKubn" value="0" checked>本部金額
						<input type="radio" name="radKingakuHyojiKubn" value="1">店舗金額
					</td>
				</tr>
				<% end if %>

			</table>
			</td>
			</tr>
		</table>
		<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
		<!--<input type="hidden" name="hidTenpoCd" value="<%=aglngTenpoCd%>">-->
		<input type="hidden" name="hidTenpoFlg" value="<%=aglngTenpoKbn%>">
		<input type="hidden" name="hidProcID" value="<%=agstrProcID%>">
		<input type="hidden" name="hidFCKbunFlg" value="<%=agFCKubnFlg%>">
		</P>	
		</form>

	</body>
	</center>
	
</html>
<%
	
call afInnerHTMLS()

end sub
%>

<%
Function afFCCheck()
'************************************************************************
'*  関数名　　: afFCCheck() 
'*  版数　　　: 001
'*  機能概要　: FC区分存在チェック
'*  引数　　　: 無し
'*  戻り値　　: True or False
'*  備考　　　:
'************************************************************************
	Dim xSql

	afFCCheck = false

	on error resume next

	xSql = ""
	xSql = xSql & "SELECT FC区分 "
	xSql = xSql & "FROM   M_店舗 "
	xSql = xSql & "WHERE  企業CD = " & SESSION("Wk_ComCD") & " "
	xSql = xSql & "AND    FC区分 = 1 "
	'起動元がGKF122の時
	If agstrProcID = "GKF122" Then
		xSql = xSql & "UNION "
		xSql = xSql & "SELECT FC区分 "
		xSql = xSql & "FROM   M_店舗 "
		xSql = xSql & "WHERE  FCｻﾞｰ企業CD = " & SESSION("Wk_ComCD") & " "
		xSql = xSql & "AND    FC区分      = 1 "
	end if

	objConn.CommandTimeout = SQL_TIMEOUT
	objRS.Open xSQL,objConn,3
	
	if objRS.EOF = true then
		agFCKubnFlg = 0'FC区分無
	else
		agFCKubnFlg = 1'FC区分有
	end if

	objRS.Close

	afFCCheck = true

end Function

%>

<%
Sub asEditHTML_SiireM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_SiireM() 
'*  版数　　　: 001
'*  機能概要　: 企業マスタ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
'*            : 2005/11/09 Rev 5.11.11 検索条件に店舗選択を追加 by 安倍
'************************************************************************

	Dim aplngIdx		'ループカウンタ
	
%>
	<% if agstrProcID = "GKF122" then %>
		<tr style="HEIGHT:25px">
			<td align="left" bgcolor="<% = BUYING_TABLE_TITLE %>" ><font color="white">企業名(E)</font></td>
			<td align="left" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="2" >
				<select size="1" id="KigyoList" name="selKigyo" style="HEIGHT: 25px; WIDTH: 100%" 
				onchange="asCloseSubwin();
				          afInnerHTML(frmSearch.selKigyo.selectedIndex);
				          csChgSecondListValue(frmSearch.selShiiresaki,frmSearch.selKigyo.selectedIndex,null,false,false,valShiire,txtShiire,cntShiire,0,true);
				          csChgThirdListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,frmSearch.selShiiresaki.selectedIndex,null,false,false,false,valTenpo,txtTenpo,cntTenpo,0,true);
				          afSet_FromTo();">
	<%
		'HTML文作成
		'検索データ総数設定
		call csMakeList(agstrKigyoMData,0,1,cgstrNoselectValue,false,aglngKigyoCnt)
	%>
		</select></td>
		</tr>
		<tr style="HEIGHT:25px">
			<td NOWRAP WIDTH="80px" bgcolor="<% = BUYING_TABLE_TITLE %>" >
			<font color="white">仕入先名</font>
			</td>
			<td NOWRAP WIDTH="250px" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="1">
				<select size="1" id="selShiiresaki" name="selShiiresaki" style="HEIGHT: 25px; WIDTH:250px"
					onchange="asCloseSubwin();
					afSet_FromTo();
					csChgThirdListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,frmSearch.selShiiresaki.selectedIndex,null,false,false,false,valTenpo,txtTenpo,cntTenpo,0,true);">
			<%		Call csMakeList(agstrSiiesakiMData, 0, 1, null, False, aglngSiiresakiCnt) %>
				</select>
			</td>
			<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>" align=center width="25%">
				<div id="idShiireKensaku"></div> 
			</td>
		</tr>
		<tr style="HEIGHT:25px">
			<td NOWRAP WIDTH="80px" HEIGHT="25px" bgcolor="<% = BUYING_TABLE_TITLE %>" >
				<font color="white">店舗名</font>
			</td>
			<td NOWRAP WIDTH="250px" HEIGHT="25px" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="1">
			<!-- 本部起動時 -->
				<select size="1" id="selTenpo" name="selTenpo" style="HEIGHT: 25px; WIDTH:250px">
			<%		Call csMakeList(agstrTenpoMData, 1, 2, null, false, aglngTenpoCnt) %>
				</select>
			</td>
			<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>" align=center width="25%">
				<div id="idTenpoKensaku"></div> 
			</td>
		</tr>
	<% else %>
		<tr style="HEIGHT:25px">
			<td NOWRAP WIDTH="80px" HEIGHT="25px" bgcolor="<% = BUYING_TABLE_TITLE %>" >
			<font color="white">仕入先名</font>
			</td>
			<td NOWRAP WIDTH="250px" HEIGHT="25px" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="1">
				<select size="1" id="selShiiresaki" name="selShiiresaki" style="WIDTH:250px"
					onchange="asCloseSubwin();
					afSet_FromTo();
					if(<%=aglngTenpoKbn%> == 3){csChgSecondListValue(frmSearch.selTenpo,frmSearch.selShiiresaki.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);};">
			<%		Call csMakeList(agstrSiiesakiMData, 0, 1, null, False, aglngSiiresakiCnt) %>
				</select>
			</td>
			<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>" align=center width="25%">
				<input type="button" name="btnSearch" value="仕入先検索" style='WIDTH: 80px'
				onclick="asOpenSiireSubWinFC('frmSearch.selShiiresaki','<%= aglngKigyoCd %>');"
				onblur="afSet_FromTo();
				        csChgSecondListValue(frmSearch.selTenpo,frmSearch.selShiiresaki.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);"
				>
			</td>
		</tr>
		<%	If aglngTenpoKbn = 3 Then %>
		<tr style="HEIGHT:25px">
			<td NOWRAP WIDTH="80px" HEIGHT="25px" bgcolor="<% = BUYING_TABLE_TITLE %>" >
				<font color="white">店舗名</font>
			</td>
			<td NOWRAP WIDTH="250px" HEIGHT="25px" bgcolor="<% = BUYING_TABLE_FIELD %>" colspan="1">
			<!-- 本部起動時 -->
				<select size="1" id="selTenpo" name="selTenpo" style="WIDTH:250px">
			<%		Call csMakeList(agstrTenpoMData, 1, 2, null, True, aglngTenpoCnt) %>
				</select>
			</td>
			<td NOWRAP bgcolor="<% = BUYING_TABLE_FIELD %>" align=center width="25%">
				<input type="button" name="btnSearch" value="店舗検索" style='WIDTH: 80px'
					onclick="asOpenTenpoSubWinFC('frmSearch.selTenpo',<%= Clng(Session("wk_ComCD")) %>);">
			</td>
		</tr>
		<%	Else %>
			<!-- 店舗起動時 -->
			<input type="hidden" name="selTenpo" value="<%= aglngTenpoCd %>">
		<%	End If %>

	<% end if %>

<%
	'日付の連携データ作成
	aplngIdx = 0
	Do until aplngIdx > ubound(agstrSiiesakiMData,2) 
		'締日を判断
		select case len(agstrSiiesakiMData(2,aplngIdx))
		'未設定
		case 0
			if cint(agstrKigyoShime)>day(date) then
				agstrKigyoShime = year(dateadd("m",-2,date)) & "/" & right ("0" & month(dateadd("m",-2,date)),2) & "/" & right("0" & agstrKigyoShime,2)
			else
				agstrKigyoShime = year(dateadd("m",-1,date)) & "/" & right ("0" & month(dateadd("m",-1,date)),2) & "/" & right("0" & agstrKigyoShime,2)
			end if	
	%>
		<% if agstrProcID = "GKF122" then %>
			<INPUT type="hidden" name="hidShimebi_<%=(agstrSiiesakiMData(3,aplngIdx))%>_<%=(agstrSiiesakiMData(0,aplngIdx))%>" value="<% = agstrKigyoShime %>">
		<% else %>
			<INPUT type="hidden" name="hidShimebi_<%=aglngKigyoCd%>_<%=(agstrSiiesakiMData(0,aplngIdx))%>" value="<% = agstrKigyoShime %>">
		<% end if %>

	<%		
		'マスタより(締日)
		case 1, 2
			if cint(agstrSiiesakiMData(2,aplngIdx))>day(date) then
				agstrSiiesakiMData(2,aplngIdx) = year(dateadd("m",-2,date)) & "/" & right ("0" & month(dateadd("m",-2,date)),2) & "/" & right("0" & agstrSiiesakiMData(2,aplngIdx),2)
			else
				agstrSiiesakiMData(2,aplngIdx) = year(dateadd("m",-1,date)) & "/" & right ("0" & month(dateadd("m",-1,date)),2) & "/" & right("0" & agstrSiiesakiMData(2,aplngIdx),2)
			end if	
	%>
		<% if agstrProcID = "GKF122" then %>
			<INPUT type="hidden" name="hidShimebi_<%=(agstrSiiesakiMData(3,aplngIdx))%>_<%=(agstrSiiesakiMData(0,aplngIdx))%>" value="<% = agstrSiiesakiMData(2,aplngIdx) %>">
		<% else %>
			<INPUT type="hidden" name="hidShimebi_<%=aglngKigyoCd%>_<%=(agstrSiiesakiMData(0,aplngIdx))%>" value="<% = agstrSiiesakiMData(2,aplngIdx) %>">
		<% end if %>
	<%		
		'買掛締年月日存在
		case else
	%>
		<% if agstrProcID = "GKF122" then %>
			<INPUT type="hidden" name="hidShimebi_<%=(agstrSiiesakiMData(3,aplngIdx))%>_<%=(agstrSiiesakiMData(0,aplngIdx))%>" value="<% = agstrSiiesakiMData(2,aplngIdx) %>">
		<% else %>
			<INPUT type="hidden" name="hidShimebi_<%=aglngKigyoCd%>_<%=(agstrSiiesakiMData(0,aplngIdx))%>" value="<% = agstrSiiesakiMData(2,aplngIdx) %>">
		<% end if %>
	<%		
		end select
		aplngIdx = aplngIdx + 1
	Loop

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
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintIdx		'ループカウンタ
	Dim apstrYearTo
	Dim apstrMonthTo
	Dim apstrDayTo

	if right(agstrKigyoShime,2)="99" then
		agstrKigyoShime = DateAdd("m",1,left(agstrKigyoShime,8) & "01")
	else
		agstrKigyoShime = DateAdd("d",1,agstrKigyoShime)
	end if
		
'	apstrYearTo  = Year(Dateadd("m",1,Date()))
'	apstrMonthTo = Month(Dateadd("m",1,Date()))
'	apstrDayTo   = Day(Dateadd("m",1,Date()))
'	apstrYearTo  = Year(dateadd("d",-1,Dateadd("m",1,agstrKigyoShime)))
'	apstrMonthTo = Month(dateadd("d",-1,Dateadd("m",1,agstrKigyoShime)))
'	apstrDayTo   = Day(dateadd("d",-1,Dateadd("m",1,agstrKigyoShime)))
	apstrYearTo  = Year(Date())
	apstrMonthTo = Month(Date())
	apstrDayTo   = Day(Date())

	'HTML作成
	%>
	
	<tr>
		<td NOWRAP WIDTH="80px" HEIGHT="25px" bgcolor="<% = BUYING_TABLE_TITLE %>" ROWSPAN="2">
			<font color="white">精算仕入日</font>
		</td>

		<td noWrap width="250px" HEIGHT="25px" bgcolor=<% = BUYING_TABLE_FIELD %> colspan="2">

			<!--年-->
			<select size="1" id="TaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 25px; WIDTH: 55px"
						     onChange=afGetYoubiFrom();>
				<%	For apintIdx = Clng(Year(Date())) - 2 to Clng(Year(Date())) + 2	%>
						<option value="<%=apintIdx%>" 
								<%If Clng(apintIdx) = Clng(Year(agstrKigyoShime)) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--月-->
			<select size="1" id="TaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 25px; WIDTH: 40px" 
							 onChange=afGetYoubiFrom();>
				<%	For apintIdx = 1 to 12	%>
						<option value="<%=apintIdx%>" 
								<%If Clng(apintIdx) = Clng(Month(agstrKigyoShime)) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--日-->
			<select size="1" id="TaishoFrom_Day" name="TaishoFrom_Day" style="HEIGHT: 25px; WIDTH: 40px"
							 onChange=afGetYoubiFrom();>
				<%	For apintIdx = 1 to 31	%>
						<option value="<%=apintIdx%>" 
								<%If Clng(apintIdx) = Clng(Day(agstrKigyoShime)) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="YoubiFrom"></FONT>&nbsp;～　
		</td>
	</tr>
	<tr>
		<td noWrap width="250px" HEIGHT="25px" bgcolor=<% = BUYING_TABLE_FIELD %> colspan="2">

			<!--年-->
			<select size="1" id="TaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 25px; WIDTH: 55px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = Clng(Year(Date())) - 2 to Clng(Year(Date())) + 2	%>
						<option value="<%=apintIdx%>" 
								<%If Clng(apintIdx) = Clng(apstrYearTo) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--月-->
			<select size="1" id="TaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 25px; WIDTH: 40px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = 1 to 12	%>
						<option value="<%=apintIdx%>" 
								<%If Clng(apintIdx) = Clng(apstrMonthTo) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--日-->
			<select size="1" id="TaishoTo_Day" name="TaishoTo_Day" style="HEIGHT: 25px; WIDTH: 40px"
							 onChange=afGetYoubiTo();>
				<%	For apintIdx = 1 to 31	%>
						<option value="<%=apintIdx%>" 
								<%If Clng(apintIdx) = Clng(apstrDayTo) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="YoubiTo"></FONT>　
		</td>
	</tr>
<%
end sub
%>

<%
function afSelect_KigyoSentakuM()
'************************************************************************
'*  関数名　　: Sub afSelect_KigyoSentakuM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apStrSql		'SQL文字列

	afSelect_KigyoSentakuM = True

	apStrSql = " SELECT "
	apStrSql = apStrSql & " 	M_企業仕入先.仕入先CD, "
	apStrSql = apStrSql & " 	M_企業仕入先.仕入先略称, "
	apStrSql = apStrSql & " 	CASE WHEN MAX買掛.締年月日 IS NULL "
	apStrSql = apStrSql & " 		THEN convert(varchar, M_企業仕入先.締日) "
	apStrSql = apStrSql & " 		ELSE MAX買掛.締年月日 END "
	apStrSql = apStrSql & " FROM "
	apStrSql = apStrSql & " 	M_企業選択 INNER JOIN M_企業仕入先 ON "
	apStrSql = apStrSql & " 		(M_企業選択.仕入先CD = M_企業仕入先.仕入先CD) AND "
	apStrSql = apStrSql & " 		(M_企業選択.企業CD = M_企業仕入先.企業CD) "
	apStrSql = apStrSql & " 	INNER JOIN M_仕入先 ON "
	apStrSql = apStrSql & " 		(M_企業仕入先.仕入先CD = M_仕入先.仕入先CD) "
	If aglngTenpoKbn = 3 Then
		apStrSql = apStrSql & "	INNER JOIN M_店舗仕入先選択 ON "
	Else
		' 店舗起動時は該当店舗CDで対象を絞り込み
		apStrSql = apStrSql & " INNER JOIN (select * from M_店舗仕入先選択 where 店舗CD = " & aglngTenpoCd
		apStrSql = apStrSql & " ) M_店舗仕入先選択 ON "
	End If
	apStrSql = apStrSql & "			(M_企業選択.企業CD = M_店舗仕入先選択.企業CD) "
	apStrSql = apStrSql & "			and (M_企業選択.仕入先CD = M_店舗仕入先選択.仕入先CD) "
	apStrSql = apStrSql & " 	LEFT JOIN  "
	apStrSql = apStrSql & " 		(SELECT 企業CD,仕入先CD, MAX(買掛締年月日) AS 締年月日  "
	apStrSql = apStrSql & " 		FROM S_買掛締F  "
	apStrSql = apStrSql & " 		GROUP BY 企業CD,仕入先CD "
	apStrSql = apStrSql & " 		) MAX買掛 ON "
	apStrSql = apStrSql & " 			M_企業選択.仕入先CD = MAX買掛.仕入先CD AND "
	apStrSql = apStrSql & " 			M_企業選択.企業CD = MAX買掛.企業CD "
	apStrSql = apStrSql & " WHERE "
	apStrSql = apStrSql & " 	M_企業仕入先.企業CD = " & CLng(Session("wk_ComCD")) & " AND "
	apStrSql = apStrSql & " 	M_仕入先.発注区分 <> 3 AND "
	apStrSql = apStrSql & " 	M_仕入先.発注区分 <> 4 "
	apStrSql = apStrSql & " UNION SELECT "
	apStrSql = apStrSql & " 	0 AS 仕入先CD, "
	apStrSql = apStrSql & " 	'選択なし' AS 仕入先略称 , "
	apStrSql = apStrSql & " 	'' "
''	apStrSql = apStrSql & " 	CASE WHEN MAX買掛.締年月日 IS NULL "
''	apStrSql = apStrSql & " 		THEN convert(varchar, M_企業仕入先.締日) "
''	apStrSql = apStrSql & " 		ELSE MAX買掛.締年月日 END "
	apStrSql = apStrSql & " FROM "
	apStrSql = apStrSql & " 	M_企業選択 INNER JOIN M_企業仕入先 ON "
	apStrSql = apStrSql & " 		(M_企業選択.仕入先CD = M_企業仕入先.仕入先CD) AND "
	apStrSql = apStrSql & " 		(M_企業選択.企業CD = M_企業仕入先.企業CD) "
	apStrSql = apStrSql & " 	INNER JOIN M_仕入先 ON "
	apStrSql = apStrSql & " 		(M_企業仕入先.仕入先CD = M_仕入先.仕入先CD) "
	apStrSql = apStrSql & " 	LEFT JOIN  "
	apStrSql = apStrSql & " 		(SELECT 企業CD,仕入先CD, MAX(買掛締年月日) AS 締年月日  "
	apStrSql = apStrSql & " 		FROM S_買掛締F  "
	apStrSql = apStrSql & " 		GROUP BY 企業CD,仕入先CD "
	apStrSql = apStrSql & " 		) MAX買掛 ON "
	apStrSql = apStrSql & " 			M_企業選択.仕入先CD = MAX買掛.仕入先CD AND "
	apStrSql = apStrSql & " 			M_企業選択.企業CD = MAX買掛.企業CD "
	apStrSql = apStrSql & " WHERE "
	apStrSql = apStrSql & " 	M_企業仕入先.企業CD = " & CLng(Session("wk_ComCD")) & " AND "
	apStrSql = apStrSql & " 	M_仕入先.発注区分 <> 3 AND "
	apStrSql = apStrSql & " 	M_仕入先.発注区分 <> 4 "
	apStrSql = apStrSql & " ORDER BY "
	apStrSql = apStrSql & " 	M_企業仕入先.仕入先CD  "

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(apStrSql,aglngSiiresakiCnt,agstrSiiesakiMData,false)

	select case agblnResultFlg
	'データ無し処理
	case SQL_DATA_NONE,SQL_DATA_DEL
		afSelect_KigyoSentakuM = False
		agstrMsg = "仕入先"
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	'Dbエラー時処理
	case SQL_NG
		afSelect_KigyoSentakuM = False
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description, "Error", agstrProcID)
		call asErrorHTML(SQL_NG)
		exit function
	end select
end function
%>

<%
Function afSelect_TenpoM()
'************************************************************************
'*  関数名　　: Sub afSelect_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の店舗名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/11/09 Rev 5.11.11 新規作成 by 安倍
'*			  : Rev 19.5.08 軽減税率対応(s-57)
'*              検索クエリに閉店店舗の表示非表示の処理を追加 by 小川
'************************************************************************
	Dim xSql
    
	afSelect_TenpoM = False

	'ｼｽﾃﾑ日付初期化
    agstrSysDate = left(cfSetDatetime(),10)

    ' 検索クエリを作成
    xSql = " SELECT ISNULL(M_店舗仕入先選択.仕入先CD,0) AS 仕入先CD, M_店舗.店舗CD, M_店舗.店舗名称 "
    xSql = xSql & " FROM M_店舗 "
    xSql = xSql & " LEFT JOIN M_店舗仕入先選択 ON "
    xSql = xSql & " M_店舗.企業CD = M_店舗仕入先選択.企業CD "
    xSql = xSql & " AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD "
    xSql = xSql & " LEFT JOIN M_店舗詳細 ON "
    xSql = xSql & " M_店舗.企業CD = M_店舗詳細.企業CD "
    xSql = xSql & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
    xSql = xSql & " LEFT JOIN M_企業修正 ON "
    xSql = xSql & " M_店舗.企業CD = M_企業修正.企業CD "
    xSql = xSql & " WHERE M_店舗.企業CD = " & CLng(Session("wk_ComCd"))
    xSql = xSql & " AND (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付<>'9999/99/99' "
    xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.ASPITﾃﾞｰﾀ終了日付), 111) "
    xSql = xSql & " ELSE '9999/99/99' END) >= " & " '"& agstrSysDate &"' "
    xSql = xSql & " UNION SELECT "
    xSql = xSql & " 0 AS 仕入先CD, M_店舗.店舗CD, M_店舗.店舗名称 "
    xSql = xSql & " FROM M_店舗 "
    xSql = xSql & " LEFT JOIN M_店舗詳細 ON "
    xSql = xSql & " M_店舗.企業CD = M_店舗詳細.企業CD "
    xSql = xSql & " AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
    xSql = xSql & " LEFT JOIN M_企業修正 ON "
    xSql = xSql & " M_店舗.企業CD = M_企業修正.企業CD "
    xSql = xSql & " WHERE M_店舗.企業CD = " & CLng(Session("wk_ComCd"))
    xSql = xSql & " AND (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付<>'9999/99/99' "
    xSql = xSql & " THEN CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.ASPITﾃﾞｰﾀ終了日付), 111) "
    xSql = xSql & " ELSE '9999/99/99' END) >= " & " '"& agstrSysDate &"' "
    xSql = xSql & " ORDER BY 仕入先CD, M_店舗.店舗CD "

	' 検索データを取得
	agblnResultFlg = cfMkArraySearchData(xSql, aglngTenpoCnt, agstrTenpoMData, false)

	Select Case agblnResultFlg
		Case SQL_DATA_NONE, SQL_DATA_DEL
			agstrMsg = "店舗"
			Call asErrorHTML(agblnResultFlg)
			Exit Function
		Case SQL_NG
			'エラーログ
			call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description, "Error", agstrProcID)
			Call asErrorHTML(agblnResultFlg)
			Exit Function
	End Select

	afSelect_TenpoM = True
End Function
%>

<%
function afSelect_KigyoFC()
'************************************************************************
'*  関数名　　: afSelect_KigyoFC() 
'*  版数　　　: 001
'*  機能概要　: 企業(FCザー企業込み)を検索する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'************************************************************************
	Dim apStrSql		'SQL文字列

	afSelect_KigyoFC = False

	'FCザー企業取得(第一階層)
	apStrSql = "" 
	apStrSql = apStrSql & "SELECT -1 企業CD, "
	apStrSql = apStrSql & "       '選択なし' 企業略称 "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT 0 企業CD, "
	apStrSql = apStrSql & "       '（自企業）' 企業略称 "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT M企業.企業CD 企業CD, "
	apStrSql = apStrSql & "       M企業.企業略称 企業略称 "
	apStrSql = apStrSql & "FROM   M_企業 M企業, "
	apStrSql = apStrSql & "       M_店舗 M店舗 "
	apStrSql = apStrSql & "WHERE  M企業.企業CD      = M店舗.企業CD "
	apStrSql = apStrSql & "AND    M店舗.FCｻﾞｰ企業CD = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "ORDER  BY 企業CD "

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(apStrSql, aglngKigyoCnt, agstrKigyoMData, false)

	select case agblnResultFlg
	'データ無し処理
	case SQL_DATA_NONE,SQL_DATA_DEL
		agstrMsg = "企業"
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	'Dbエラー時処理
	case SQL_NG
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description, "Error", agstrProcID)
		call asErrorHTML(SQL_NG)
		exit function
	end select

	'正常終了
	afSelect_KigyoFC = True

end function
%>

<%
function afSelect_ShiiresakiFC()
'************************************************************************
'*  関数名　　: afSelect_ShiiresakiFC() 
'*  版数　　　: 001
'*  機能概要　: 仕入先(FCザー企業込み)を検索する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'************************************************************************
	Dim apStrSql		'SQL文字列

	afSelect_ShiiresakiFC = False

	'仕入先取得(第二階層)
	apStrSql = ""
	apStrSql = apStrSql & "SELECT 0 仕入先CD, "
	apStrSql = apStrSql & "       '選択なし' 仕入先略称, "
	apStrSql = apStrSql & "       CONVERT(VARCHAR, M企業.締日) 締年月日, "
	apStrSql = apStrSql & "       -1 企業CD "
	apStrSql = apStrSql & "FROM   M_企業 M企業 "
	apStrSql = apStrSql & "WHERE  M企業.企業CD = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT 0 仕入先CD, "
	apStrSql = apStrSql & "       '選択なし' 仕入先略称, "
	apStrSql = apStrSql & "       CONVERT(VARCHAR, M企業.締日) 締年月日, "
	apStrSql = apStrSql & "       0 企業CD "
	apStrSql = apStrSql & "FROM   M_企業 M企業 "
	apStrSql = apStrSql & "WHERE  M企業.企業CD = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT M企業仕入先.仕入先CD 仕入先CD, "
	apStrSql = apStrSql & "       M企業仕入先.仕入先略称 仕入先略称, "
	apStrSql = apStrSql & "       CASE "
	apStrSql = apStrSql & "       WHEN S買掛締.締年月日 IS NULL "
	apStrSql = apStrSql & "            THEN CONVERT(VARCHAR, M企業仕入先.締日) "
	apStrSql = apStrSql & "       ELSE 締年月日 "
	apStrSql = apStrSql & "       END, "
	apStrSql = apStrSql & "       0 企業CD "
	apStrSql = apStrSql & "FROM   M_企業選択 M企業選択 LEFT JOIN ( SELECT 企業CD, "
	apStrSql = apStrSql & "                                               仕入先CD, "
	apStrSql = apStrSql & "                                               MAX(買掛締年月日) AS 締年月日 "
	apStrSql = apStrSql & "                                        FROM   S_買掛締F "
	apStrSql = apStrSql & "                                        GROUP  BY 企業CD, "
	apStrSql = apStrSql & "                                                  仕入先CD ) S買掛締 "
	apStrSql = apStrSql & "                            ON  M企業選択.仕入先CD = S買掛締.仕入先CD "
	apStrSql = apStrSql & "                            AND M企業選択.企業CD   = S買掛締.企業CD, "
	apStrSql = apStrSql & "       M_企業仕入先 M企業仕入先, "
	apStrSql = apStrSql & "       M_店舗 M店舗, "
	apStrSql = apStrSql & "       M_仕入先 M仕入先, "
	apStrSql = apStrSql & "       M_店舗仕入先選択 M店舗仕入先選択 "
	apStrSql = apStrSql & "WHERE  M企業選択.仕入先CD   = M企業仕入先.仕入先CD "
	apStrSql = apStrSql & "AND    M企業選択.企業CD     = M企業仕入先.企業CD "
	apStrSql = apStrSql & "AND    M企業選択.企業CD     = M店舗.企業CD "
	apStrSql = apStrSql & "AND    M企業仕入先.仕入先CD = M仕入先.仕入先CD "
	apStrSql = apStrSql & "AND    M企業選択.企業CD     = M店舗仕入先選択.企業CD "
	apStrSql = apStrSql & "AND    M企業選択.仕入先CD   = M店舗仕入先選択.仕入先CD "
	apStrSql = apStrSql & "AND    M企業仕入先.企業CD   = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "AND    M仕入先.発注区分     NOT IN (3,4) "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT DISTINCT "
	apStrSql = apStrSql & "       0 仕入先CD, "
	apStrSql = apStrSql & "       '選択なし' 仕入先略称, "
	apStrSql = apStrSql & "       CONVERT(VARCHAR, M企業.締日) 締年月日, "
	apStrSql = apStrSql & "       M店舗.企業CD 企業CD "
	apStrSql = apStrSql & "FROM   M_店舗 M店舗, "
	apStrSql = apStrSql & "       M_企業 M企業 "
	apStrSql = apStrSql & "WHERE  M店舗.企業CD      = M企業.企業CD "
	apStrSql = apStrSql & "AND    M店舗.FCｻﾞｰ企業CD = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT DISTINCT "
	apStrSql = apStrSql & "       M企業仕入先.仕入先CD 仕入先CD,  "
	apStrSql = apStrSql & "       M企業仕入先.仕入先略称 仕入先略称, "
	apStrSql = apStrSql & "       CASE "
	apStrSql = apStrSql & "       WHEN S買掛締.締年月日 IS NULL "
	apStrSql = apStrSql & "            THEN CONVERT(VARCHAR, M企業仕入先.締日) "
	apStrSql = apStrSql & "       ELSE 締年月日 "
	apStrSql = apStrSql & "       END, "
	apStrSql = apStrSql & "       M企業選択.企業CD 企業CD "
	apStrSql = apStrSql & "FROM   M_企業選択 M企業選択 LEFT JOIN ( SELECT 企業CD, "
	apStrSql = apStrSql & "                                               仕入先CD, "
	apStrSql = apStrSql & "                                               MAX(買掛締年月日) AS 締年月日 "
	apStrSql = apStrSql & "                                        FROM   S_買掛締F "
	apStrSql = apStrSql & "                                        GROUP  BY 企業CD, "
	apStrSql = apStrSql & "                                                  仕入先CD ) S買掛締 "
	apStrSql = apStrSql & "                            ON  M企業選択.仕入先CD = S買掛締.仕入先CD "
	apStrSql = apStrSql & "                            AND M企業選択.企業CD   = S買掛締.企業CD, "
	apStrSql = apStrSql & "       M_企業仕入先 M企業仕入先, "
	apStrSql = apStrSql & "       M_店舗 M店舗, "
	apStrSql = apStrSql & "       M_仕入先 M仕入先, "
	apStrSql = apStrSql & "       M_店舗仕入先選択 M店舗仕入先選択 "
	apStrSql = apStrSql & "WHERE  M企業選択.仕入先CD = M企業仕入先.仕入先CD "
	apStrSql = apStrSql & "AND    M企業選択.企業CD   = M企業仕入先.企業CD "
	apStrSql = apStrSql & "AND    M企業選択.企業CD   = M店舗.企業CD "
	apStrSql = apStrSql & "AND    M企業仕入先.仕入先CD = M仕入先.仕入先CD "
	apStrSql = apStrSql & "AND    M企業選択.企業CD   = M店舗仕入先選択.企業CD "
	apStrSql = apStrSql & "AND    M企業選択.仕入先CD = M店舗仕入先選択.仕入先CD "
	apStrSql = apStrSql & "AND    M店舗.店舗CD       = M店舗仕入先選択.店舗CD "
	apStrSql = apStrSql & "AND    M店舗.FCｻﾞｰ企業CD = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "AND    M仕入先.発注区分 NOT IN (3,4) "
	apStrSql = apStrSql & "ORDER  BY 企業CD, "
	apStrSql = apStrSql & "          仕入先CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(apStrSql, aglngSiiresakiCnt, agstrSiiesakiMData, false)

	select case agblnResultFlg
	'データ無し処理
	case SQL_DATA_NONE,SQL_DATA_DEL
		agstrMsg = "仕入先"
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	'Dbエラー時処理
	case SQL_NG
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description, "Error", agstrProcID)
		call asErrorHTML(SQL_NG)
		exit function
	end select

	'正常終了
	afSelect_ShiiresakiFC = True

end function
%>

<%
function afSelect_TenpoFC()
'************************************************************************
'*  関数名　　: afSelect_TenpoFC() 
'*  版数　　　: 001
'*  機能概要　: 店舗(FCザー企業込み)を検索する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'************************************************************************
	Dim apStrSql		'SQL文字列

	afSelect_TenpoFC = False

	'ｼｽﾃﾑ日付初期化
    agstrSysDate = left(cfSetDatetime(),10)

	'店舗取得(第三階層)
	apStrSql = "" 
	apStrSql = apStrSql & "SELECT 0 店舗CD, "
	apStrSql = apStrSql & "       '選択なし' 店舗名称, "
	apStrSql = apStrSql & "       0 仕入先CD, "
	apStrSql = apStrSql & "       -1 企業CD "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT 0 店舗CD, "
	apStrSql = apStrSql & "       '選択なし' 店舗名称, "
	apStrSql = apStrSql & "       0 仕入先CD, "
	apStrSql = apStrSql & "       0 企業CD "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT DISTINCT "
	apStrSql = apStrSql & "       0 店舗CD, "
	apStrSql = apStrSql & "       '選択なし' 店舗名称, "
	apStrSql = apStrSql & "       M店舗仕入先選択.仕入先CD 仕入先CD, "
	apStrSql = apStrSql & "       0 企業CD "
	apStrSql = apStrSql & "FROM   M_店舗 M店舗, "
	apStrSql = apStrSql & "       M_店舗仕入先選択 M店舗仕入先選択, "
	apStrSql = apStrSql & "       M_仕入先 M仕入先 "
	apStrSql = apStrSql & "WHERE  M店舗.企業CD             = M店舗仕入先選択.企業CD "
	apStrSql = apStrSql & "AND    M店舗.店舗CD             = M店舗仕入先選択.店舗CD "
	apStrSql = apStrSql & "AND    M店舗仕入先選択.仕入先CD = M仕入先.仕入先CD "
	apStrSql = apStrSql & "AND    M店舗.企業CD             = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "AND    M仕入先.発注区分         NOT IN (3,4) "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT DISTINCT "
	apStrSql = apStrSql & "       M店舗.店舗CD 店舗CD, "
	apStrSql = apStrSql & "       M店舗.店舗名称 店舗名称, "
	apStrSql = apStrSql & "       0 仕入先CD, "
	apStrSql = apStrSql & "       0 企業CD "
	apStrSql = apStrSql & "FROM   M_店舗 M店舗 "
	apStrSql = apStrSql & "LEFT JOIN M_店舗詳細 M_店舗詳細 WITH(NOLOCK) ON "
	apStrSql = apStrSql & "(M店舗.企業CD = M_店舗詳細.企業CD) "
	apStrSql = apStrSql & "AND    (M店舗.店舗CD = M_店舗詳細.店舗CD) "
	apStrSql = apStrSql & "LEFT JOIN M_企業修正 M_企業修正 WITH(NOLOCK) ON "
	apStrSql = apStrSql & "(M店舗.企業CD = M_企業修正.企業CD) "
	apStrSql = apStrSql & "WHERE  M店舗.企業CD = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "AND    (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付<>'9999/99/99' "
	apStrSql = apStrSql & "THEN   CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.ASPITﾃﾞｰﾀ終了日付), 111) "
	apStrSql = apStrSql & "ELSE   '9999/99/99' END) >= " & " '"& agstrSysDate &"' "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT DISTINCT "
	apStrSql = apStrSql & "       M店舗.店舗CD 店舗CD, "
	apStrSql = apStrSql & "       M店舗.店舗名称 店舗名称, "
	apStrSql = apStrSql & "       M店舗仕入先選択.仕入先CD 仕入先CD, "
	apStrSql = apStrSql & "       0 企業CD "
	apStrSql = apStrSql & "FROM   M_店舗 M店舗 "
	apStrSql = apStrSql & "LEFT JOIN M_店舗詳細 M_店舗詳細 WITH(NOLOCK) ON "
	apStrSql = apStrSql & "(M店舗.企業CD = M_店舗詳細.企業CD) "
	apStrSql = apStrSql & "AND    (M店舗.店舗CD = M_店舗詳細.店舗CD) "
	apStrSql = apStrSql & "LEFT JOIN M_企業修正 M_企業修正 WITH(NOLOCK) ON "
	apStrSql = apStrSql & "(M店舗.企業CD = M_企業修正.企業CD), "
	apStrSql = apStrSql & "       M_店舗仕入先選択 M店舗仕入先選択, "
	apStrSql = apStrSql & "       M_仕入先 M仕入先 "
	apStrSql = apStrSql & "WHERE  M店舗.企業CD             = M店舗仕入先選択.企業CD "
	apStrSql = apStrSql & "AND    M店舗.店舗CD             = M店舗仕入先選択.店舗CD "
	apStrSql = apStrSql & "AND    M店舗仕入先選択.仕入先CD = M仕入先.仕入先CD "
	apStrSql = apStrSql & "AND    M店舗.企業CD             = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "AND    M仕入先.発注区分         NOT IN (3,4) "
	apStrSql = apStrSql & "AND    (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付<>'9999/99/99' "
	apStrSql = apStrSql & "THEN   CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.ASPITﾃﾞｰﾀ終了日付), 111) "
	apStrSql = apStrSql & "ELSE   '9999/99/99' END) >= " & " '"& agstrSysDate &"' "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT DISTINCT "
	apStrSql = apStrSql & "       0 店舗CD, "
	apStrSql = apStrSql & "       '選択なし' 店舗名称, "
	apStrSql = apStrSql & "       0 仕入先CD, "
	apStrSql = apStrSql & "       M店舗.企業CD "
	apStrSql = apStrSql & "FROM   M_店舗 M店舗 "
	apStrSql = apStrSql & "WHERE  M店舗.FCｻﾞｰ企業CD = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT 0 店舗CD, "
	apStrSql = apStrSql & "       '選択なし' 店舗名称, "
	apStrSql = apStrSql & "       M店舗仕入先選択.仕入先CD 仕入先CD, "
	apStrSql = apStrSql & "       M店舗.企業CD 企業CD "
	apStrSql = apStrSql & "FROM   M_店舗 M店舗, "
	apStrSql = apStrSql & "       M_店舗仕入先選択 M店舗仕入先選択, "
	apStrSql = apStrSql & "       M_仕入先 M仕入先 "
	apStrSql = apStrSql & "WHERE  M店舗.企業CD             = M店舗仕入先選択.企業CD "
	apStrSql = apStrSql & "AND    M店舗.店舗CD             = M店舗仕入先選択.店舗CD "
	apStrSql = apStrSql & "AND    M店舗仕入先選択.仕入先CD = M仕入先.仕入先CD "
	apStrSql = apStrSql & "AND    M店舗.FCｻﾞｰ企業CD        = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "AND    M仕入先.発注区分         NOT IN (3,4) "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT M店舗.店舗CD 店舗CD, "
	apStrSql = apStrSql & "       M店舗.店舗名称 店舗名称, "
	apStrSql = apStrSql & "       0 仕入先CD, "
	apStrSql = apStrSql & "       M店舗.企業CD 企業CD "
	apStrSql = apStrSql & "FROM   M_店舗 M店舗 "
	apStrSql = apStrSql & "LEFT JOIN M_店舗詳細 M_店舗詳細 WITH(NOLOCK) ON "
	apStrSql = apStrSql & "(M店舗.企業CD = M_店舗詳細.企業CD) "
	apStrSql = apStrSql & "AND    (M店舗.店舗CD = M_店舗詳細.店舗CD) "
	apStrSql = apStrSql & "LEFT JOIN M_企業修正 M_企業修正 WITH(NOLOCK) ON "
	apStrSql = apStrSql & "(M店舗.企業CD = M_企業修正.企業CD),  "
	apStrSql = apStrSql & "       M_店舗仕入先選択 M店舗仕入先選択, "
	apStrSql = apStrSql & "       M_仕入先 M仕入先 "
	apStrSql = apStrSql & "WHERE  M店舗.企業CD             = M店舗仕入先選択.企業CD "
	apStrSql = apStrSql & "AND    M店舗.店舗CD             = M店舗仕入先選択.店舗CD "
	apStrSql = apStrSql & "AND    M店舗仕入先選択.仕入先CD = M仕入先.仕入先CD "
	apStrSql = apStrSql & "AND    M店舗.FCｻﾞｰ企業CD        = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "AND    M仕入先.発注区分         NOT IN (3,4) "
	apStrSql = apStrSql & "AND  (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付<>'9999/99/99' "
	apStrSql = apStrSql & "THEN   CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.ASPITﾃﾞｰﾀ終了日付), 111) "
	apStrSql = apStrSql & "ELSE   '9999/99/99' END) >= " & " '"& agstrSysDate &"' "
	apStrSql = apStrSql & "UNION "
	apStrSql = apStrSql & "SELECT M店舗.店舗CD 店舗CD, "
	apStrSql = apStrSql & "       M店舗.店舗名称 店舗名称, "
	apStrSql = apStrSql & "       M店舗仕入先選択.仕入先CD 仕入先CD, "
	apStrSql = apStrSql & "       M店舗.企業CD 企業CD "
	apStrSql = apStrSql & "FROM   M_店舗 M店舗 "
	apStrSql = apStrSql & "LEFT JOIN M_店舗詳細 M_店舗詳細 WITH(NOLOCK) ON "
	apStrSql = apStrSql & "(M店舗.企業CD = M_店舗詳細.企業CD) "
	apStrSql = apStrSql & "AND (M店舗.店舗CD = M_店舗詳細.店舗CD) "
	apStrSql = apStrSql & "LEFT JOIN M_企業修正 M_企業修正 WITH(NOLOCK) ON "
	apStrSql = apStrSql & "(M店舗.企業CD = M_企業修正.企業CD), "
	apStrSql = apStrSql & "       M_店舗仕入先選択 M店舗仕入先選択, "
	apStrSql = apStrSql & "       M_仕入先 M仕入先 "
	apStrSql = apStrSql & "WHERE  M店舗.企業CD             = M店舗仕入先選択.企業CD "
	apStrSql = apStrSql & "AND    M店舗.店舗CD             = M店舗仕入先選択.店舗CD "
	apStrSql = apStrSql & "AND    M店舗仕入先選択.仕入先CD = M仕入先.仕入先CD "
	apStrSql = apStrSql & "AND    M店舗.FCｻﾞｰ企業CD        = " & Session("wk_ComCD") & " "
	apStrSql = apStrSql & "AND    M仕入先.発注区分         NOT IN (3,4) "
	apStrSql = apStrSql & "AND    (CASE WHEN M_店舗詳細.ASPITﾃﾞｰﾀ終了日付<>'9999/99/99' "
	apStrSql = apStrSql & "THEN   CONVERT(VARCHAR, DATEADD(MONTH, M_企業修正.終了店舗表示期間, M_店舗詳細.ASPITﾃﾞｰﾀ終了日付), 111) "
	apStrSql = apStrSql & "ELSE   '9999/99/99' END) >= " & " '"& agstrSysDate &"' "
	apStrSql = apStrSql & "ORDER  BY 企業CD, "
	apStrSql = apStrSql & "          仕入先CD, "
	apStrSql = apStrSql & "          店舗CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(apStrSql, aglngTenpoCnt, agstrTenpoMData, false)

	select case agblnResultFlg
	'データ無し処理
	case SQL_DATA_NONE,SQL_DATA_DEL
		agstrMsg = "店舗"
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	'Dbエラー時処理
	case SQL_NG
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description, "Error", agstrProcID)
		call asErrorHTML(SQL_NG)
		exit function
	end select

	'正常終了
	afSelect_TenpoFC = True

end function
%>

<%
function afGetKigyoShime()
'************************************************************************
'*  関数名　　: afGetKigyoShime() 
'*  版数　　　: 001
'*  機能概要　: 企業の締日(初期値)を検索
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/09/09 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apStrSql		'SQL文字列
Dim apResult		'検索結果

	afGetKigyoShime = True

	'HTML作成		
	apStrSql = " SELECT 締日 FROM M_企業 WHERE 企業CD=" & Clng(Session("wk_ComCD")) 

	'検索データの取得
	apResult = cfGetSearchData(apStrSql,agstrKigyoShime,false)

	select case apResult
	'データ無し処理
	case SQL_DATA_NONE,SQL_DATA_DEL
		afGetKigyoShime = False
		agstrMsg = "企業"
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	'Dbエラー時処理
	case SQL_NG
		afGetKigyoShime = False
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description, "Error", agstrProcID)
		call asErrorHTML(SQL_NG)
		exit function
	end select
	
end function
%>

<%
Function afInnerHTMLS()
'************************************************************************
'*  関数名      : Function afInnerHTMLS()
'*  版数        : 001
'*  機能概要    : 起動時innerHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'************************************************************************
%>
<script Language="JavaScript">
<!--

function afInnerHTML(xSelect)
{
	var apstrTenpoHTML = "";
	var apstrShiireHTML = "";
	var apIndex = xSelect;
	
	//選択なしの時
	if(apIndex==0){

		//仕入検索削除
		apstrShiireHTML = "　";
		idShiireKensaku.innerHTML = apstrShiireHTML;

		//店舗検索削除
		apstrTenpoHTML = "　";
		idTenpoKensaku.innerHTML = apstrTenpoHTML;
		}
	else{

		//仕入先検索
		apstrShiireHTML = "<INPUT type='button' value='仕入先検索' name='btnSearch' style='WIDTH: 80px' "
		//企業コードが自企業の時はセッションから取得
		if (frmSearch.selKigyo.value == 0) {
			apstrShiireHTML = apstrShiireHTML + "onclick=asOpenSiireSubWinFC('frmSearch.selShiiresaki',<%= aglngKigyoCd %>); "
			}
		else{
			apstrShiireHTML = apstrShiireHTML + "onclick=asOpenSiireSubWinFC('frmSearch.selShiiresaki',frmSearch.selKigyo.value); "
			}
		apstrShiireHTML = apstrShiireHTML + "onblur=afSet_FromTo();csChgThirdListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,frmSearch.selShiiresaki.selectedIndex,null,false,false,false,valTenpo,txtTenpo,cntTenpo,0,true);>"
		idShiireKensaku.innerHTML = apstrShiireHTML;

		//店舗検索
		apstrTenpoHTML = "<INPUT type='button' value='店舗検索' name='btnSearch' style='WIDTH: 80px' "
		//企業コードが自企業の時はセッションから取得
		if (frmSearch.selKigyo.value == 0) {
			apstrTenpoHTML = apstrTenpoHTML + "onclick=asOpenTenpoSubWinFC('frmSearch.selTenpo',<%= aglngKigyoCd %>)>"
			}
		else{
			apstrTenpoHTML = apstrTenpoHTML + "onclick=asOpenTenpoSubWinFC('frmSearch.selTenpo',frmSearch.selKigyo.value)>"
			}
		idTenpoKensaku.innerHTML = apstrTenpoHTML;
		}
}
-->
</script>

<%
End Function
%>

<%
Sub asErrorHTML(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー、マスタデータ無しの時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
	
%>
	<script language="JavaScript">
	<!--
	function asErrorHTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=" + '<%=agstrMsg%>' + "マスタにデータがありませんでした";
		}else{
			parent.location.href="data_none.asp?xMsg=処理がタイムアウトになりました<br>時間をおいて再度実行してください";
		}
	}
	-->
	</script>
	<body onload="asErrorHTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

