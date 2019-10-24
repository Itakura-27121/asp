<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : nyuryoku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/06/12 Ver 001 版数を001とする  by 中本
'*                : 2005/07/15 Rev5.7.15 配送パターン追加対応 by 安倍
'*                : 2008/01/08 Rev8.1.8 新環境バグ対応 by M.Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//曜日名表示
function afGetYoubi_Hiduke()
{
	<% csGetDayname "document.frmNyuryoku.selHacchubi_Year","document.frmNyuryoku.selHacchubi_Month","document.frmNyuryoku.selHacchubi_Day","Youbi_Hiduke" %>
	return true;
}


//登録前チェック(更新ボタン押下時)
function afAddChk()
{
	//妥当チェック
	<% csChkDate "document.frmNyuryoku.selHacchubi_Year","document.frmNyuryoku.selHacchubi_Month","document.frmNyuryoku.selHacchubi_Day" %>
	var apstrHiduke = parent.fraCommand.afFormat_Date(document.frmNyuryoku.selHacchubi_Year.value,document.frmNyuryoku.selHacchubi_Month.value,document.frmNyuryoku.selHacchubi_Day.value); 
	if (apstrHiduke<frmNyuryoku.hidNow.value){
		alert("過去日付は設定できません");
		return false;
	}

	//締時間チェック
	if (asChkShimeTime()==false){return false;}

	return true;
}

//更新前チェック(更新ボタン押下時)
function afUpdChk()
{
	if (frmNyuryoku.hidHacchubi.value<frmNyuryoku.hidNow.value){
		alert("過去日付は修正できません");
		return false;
	}

	//締時間チェック
	if (asChkShimeTime()==false){return false;}

	return true;

}


//締時間チェック
function asChkShimeTime()
{

	if (document.frmNyuryoku.selShimeTime_HH.value=='05' && document.frmNyuryoku.selShimeTime_NN.value=='30'){
		alert("締時間『05:30』は設定できません");
		return false;
	}

	//当日納品可か？
	if (document.frmNyuryoku.selTodayShimeTime_HH.disabled==false){ 
		var apvcrShimeTime =document.frmNyuryoku.selShimeTime_HH.value + ":" + document.frmNyuryoku.selShimeTime_NN.value;
		var apvcrTodayShimeTime =document.frmNyuryoku.selTodayShimeTime_HH.value + ":" + document.frmNyuryoku.selTodayShimeTime_NN.value;
		var apvcrKirikaeTime =document.frmNyuryoku.hidKirikaeTime.value;
		if (document.frmNyuryoku.selShimeTime_HH.value=='' || document.frmNyuryoku.selShimeTime_NN.value==''){
			alert("正しい通常締時間を設定してください");
			return false;
		}
		if (document.frmNyuryoku.selTodayShimeTime_HH.value=='05' && document.frmNyuryoku.selTodayShimeTime_NN.value=='30'){
			alert("締時間『05:30』は設定できません");
			return false;
		}
		if (apvcrTodayShimeTime!=':'){
			if (apvcrKirikaeTime >= apvcrShimeTime){	//日をまたぐとき
				if ((apvcrKirikaeTime < apvcrTodayShimeTime && apvcrTodayShimeTime < "24:00")||
					("00:00" <= apvcrTodayShimeTime && apvcrTodayShimeTime < apvcrShimeTime)){
					return true;
				}else{
					alert("当日締時間は、通常締時間より早い時間を設定してください");
					return false;
				}
			}else{ 
				if (apvcrKirikaeTime < apvcrTodayShimeTime && apvcrTodayShimeTime < apvcrShimeTime){
					return true;
				}else{
					alert("当日締時間は、通常締時間より早い時間を設定してください");
					return false;
				}
			}	
		}
	}

	return true;

}

//営業所名取得失敗時、明細画面の変更処理
function afRedraw_fraMeisai()
{
	parent.fraMeisai.location.href="../null.asp";
}

var agTenpoArray = new Array;
var agTenpoDataCnt;
var	agHaisoArray = new Array;
var agHaisoDataCnt;

//入力部に店舗名をセット
function afSetTenpoList(apFlg)
{
	var htmlstr="";
	var aplngIdx;
	var apstrKyujituKbn;
	var apstrListTenpoCd;
	var apstrListKigyoCd;
	
	if(apFlg == 1){ 
	
		htmlstr = "<select id='selTenpo' name='selTenpo' style='WIDTH:150px'>";

		for (aplngIdx = 0; aplngIdx < agTenpoDataCnt; aplngIdx++) {
			apstrListKigyoCd = document.frmNyuryoku.selKigyoList.value;
			if (apstrListKigyoCd ==  agTenpoArray[aplngIdx][0]){
				htmlstr = htmlstr + "<option value='" + agTenpoArray[aplngIdx][1] + "'>" + agTenpoArray[aplngIdx][2] + "</option>";
			}
		}

		htmlstr = htmlstr + "</select>";

	}else{
		htmlstr = "<select id='selTenpo' name='selTenpo' style='WIDTH:150px;' disabled>";
		htmlstr = htmlstr + "</select>";
	}

	//店舗リストをセット
	parent.fraUpdate.divTenpo.innerHTML= htmlstr;
	
	return true;
}

//店舗または営業所のListBox制御
function afchngSentaku()
{
	if(frmNyuryoku.radSentaku.value=="1"){
		frmNyuryoku.selEigyoshoList.disabled=false;
		if(parent.fraUpdate.afSetTenpoList(0)==false){
			return false;
		}

	}else{
		frmNyuryoku.selEigyoshoList.selectedIndex = 0;
		frmNyuryoku.selEigyoshoList.disabled=true;
		if(parent.fraUpdate.afSetTenpoList(1)==false){
			return false;
		}
	}
	return true;
}

function afSetHaisoList()
{
	var htmlstr = "";
	var aplngIdx;

	// 配送パターンセレクトボックスを作成
	htmlstr = "<select id='selHaiso_N' name='selHaiso_N' style='WIDTH:100%'>";
	for(aplngIdx = 0; aplngIdx < agHaisoDataCnt; aplngIdx++){
		// 保持している配送パターン配列の中から選択中の企業CDと一致するものをセレクトボックスの要素に設定
		if(document.frmNyuryoku.selKigyoList.value == agHaisoArray[aplngIdx][0]){
			htmlstr = htmlstr + "<option value='" + agHaisoArray[aplngIdx][1] + "'>" + agHaisoArray[aplngIdx][2] + "</option>";
		}
	}
	htmlstr = htmlstr + "</select>"

	// 配送パターンセレクトボックスをセット
	parent.fraUpdate.divHaiso.innerHTML = htmlstr;
	return true;
}

-->
</script>
</head>

<%
	Dim agstrEigyoshoMData()	'M_仕入先営業所データ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agblnResultFlg			'検索結果フラグ
	Dim agstrKigyoMData()		'M_企業データ
	Dim agstrTenpoMData()		'M_店舗データ
	
	Dim aglngHyojiKensu			'検索結果表示件数
	Dim agstrFrom				'検索FROM
	Dim agstrTo					'検索To
	Dim aglngKensakuHoukou		'明細部検索方向
	Dim aglngShiiresakiCd		'仕入先コード	
	
	Dim agintPhase				'更新フェイズ（登録／更新）		
	Dim agintUpdPhase			'明細行の状態（0:未更新行 1:追加行 2:更新行 3:削除行 4:追加した行を削除）		
	Dim aglngEigyoshoCd			'営業所コード
	Dim agstrEigyoshoNM			'営業所名
	Dim aglngTenpoCd			'店舗コード
	Dim agstrTenpoNM			'店舗名
	Dim aglngKigyoCd			'企業コード
	Dim agstrKigyoNM			'企業名
	Dim agstrHacchubi			'発注日
	Dim agstrShimeTime			'締時間
	Dim agstrTodayShimeTime		'当日締時間
	dim aglngRecCnt				'明細表示行数
	Dim apEigyoushoTotalData	'営業所マスタ取得件数
	Dim agKigyoTotalData		'企業マスタ取得件数
	Dim agTenpoTotalData		'店舗マスタ取得件数
	Dim agstrKirikaeTime		'発注日切替時間
	Dim agintTodayUpdFlg		'当日分更新ﾌﾗｸﾞ
	
	Dim agstrHaisoMTbl()		'検索配送パターン格納配列
	Dim aglngHaisoCount			'配送パターン検索結果件数
	Dim agintHaisoResult		'配送パターン検索結果
	Dim agstrHaisoCd			'配送パターンコード
	Dim agstrHaisoNm			'配送パターン名称

	Const agSHORI_ADD = 0		'登録モード時
	Const agSHORI_UPD = 1		'更新モード時
	
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngShiiresakiCd	= Session("wk_ComCD")
	agintPhase			= cint(Request("hidPhase"))
	aglngHyojiKensu		= Request("hidHyoujikensu")
	agstrFrom			= Request("hidTaishoFrom")
	agstrTo				= Request("hidTaishoTo")

	if Request("hidKensakuHoukou") = "" then
		aglngKensakuHoukou	= "0"
	else
		aglngKensakuHoukou	= Request("hidKensakuHoukou")
	end if

	aglngEigyoshoCd = Request("hidEigyoshoCd")		
	agstrEigyoshoNm = Request("hidEigoshoNm")		
	aglngKigyoCd = Request("hidKigyoCd")		
	agstrKigyoNm = Request("hidKigyoNm")		
	aglngTenpoCd = Request("hidTenpoCd")
	agstrTenpoNm = Request("hidTenpoNm")
	agstrHacchubi = Request("hidHacchubi")			 
	agstrShimeTime = Request("hidShimeTime")
	agstrTodayShimeTime = Request("hidTodayShimeTime")
	agintUpdPhase = cint(Request("hidUpdPhase"))	
	agstrHaisoCd = Request("hidHaisoCd")
	agstrHaisoNm = Request("hidHaisoNm")

	'Listbox用のデータを取得(登録時のみ）
	if agintPhase <> agSHORI_UPD then
		'営業所データ
		if afSelect_EigyoushoM = false then exit sub
		'企業データ
		if afSelect_KigyoM = false then exit sub
		'店舗データ
		if afSelect_TenpoM = false then exit sub
		'配送パターン
		If afSelect_HaisoM = false Then Exit Sub
	else
		'当日分更新可能チェック
		if afGetNohinbi() = false then exit sub
	end if
	
	'発注切替時間取得
	if afGetControlM() = false then exit sub
%>
	<center>
<%	select case agintPhase
	case agSHORI_ADD%>	
		<body onload="frmNyuryoku.selEigyoshoList.focus();afGetYoubi_Hiduke();frmNyuryoku.radSentaku.value=1;afchngSentaku();afSetHaisoList();">
<%	case agSHORI_UPD%>
		<body onload="">
<%	end select%>
	<form action="meisai_shime.asp" method="post" name="frmNyuryoku" target="fraMeisai" onsubmit="return false">
<%	'明細画面からの引継情報%>
	<INPUT type="hidden" name="hidPhase" value="0">									<%'更新フェイズ%>
	<INPUT type="hidden" name="hidUpdPhase" value="1">								<%'明細行の状態フェイズ%>
	<INPUT type="hidden" name="hidPhase_Tuika" value="0">							<%'追加フェイズ%>
	<INPUT type="hidden" name="hidUpFlg" value="1">
	<INPUT type="hidden" name="hidHyoujikensu" value="<%=aglngHyojiKensu%>">		<%'明細部表示件数%>
	<INPUT type="hidden" name="hidTaishoFrom" value="<%=agstrFrom%>">				<%'引継対象期間From%>
	<INPUT type="hidden" name="hidTaishoTo" value="<%=agstrTo%>">					<%'引継対象期間To%>
	<INPUT type="hidden" name="hidKensakuHoukou" value="<%=aglngKensakuHoukou%>">	<%'検索方向%>
	<INPUT type="hidden" name="hidKirikaeTime"	value="<% = agstrKirikaeTime %>">
	<INPUT type="hidden" name="hidTodayUpdFlg"	value="<% = agintTodayUpdFlg %>">
	<INPUT type="hidden" name="hidNow" value="<%=format(now,"yyyy/mm/dd")%>">	<%'検索方向%>
	<input type="hidden" name="selHaiso_L" value="<% = Request("selHaiso_L") %>">
	<input type="hidden" name="selKigyoList_L" value="<% = Request("selKigyoList_L") %>">

	<table align ="center">
	<tr>
	<td>
		<table WIDTH="320px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<%	'入力部編集 %>
			<tr><%	
					'選択条件	
					call asEditHTML_Joken 
					'営業所 
					call asEditHTML_EigyoshoM
					'発注日	
					call asEditHTML_Hacchubi 
				%>
			</tr>
			<tr>
				<%
					' 配送パターン
					Call asEditHTML_HaisoM
				%>
				<%	
					'企業 
					call asEditHTML_KigyoM
					'発注締時間	
					call asEditHTML_ShimeTime(0) 
				%>
			</tr>
			<tr>	
				<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">&nbsp;</td>
				<td noWrap width="150px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;</td>
				<%	
					'店舗	
					call asEditHTML_TenpoM
					'当日発注締時間	
					call asEditHTML_ShimeTime(1) 
				%>	
			</tr>

		</table>
	</td>
	<td colspan=2 WIDTH="50px">
<%	if agintPhase = agSHORI_ADD then%>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
			<TR>
			<TD width="50px" height="20px">
				<input type="button" value="登録" style="WIDTH: 50px" onclick="javascript:if(afAddChk()==false){return false;}else{if (confirm('更新しますか？')){frmNyuryoku.hidUpdPhase.value='1';frmNyuryoku.submit();}}" id="btnUpd" name="btnUpd">
			</TD>
			</TR>
		</TABLE>
<%	else%>
		<TABLE align="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%">
			<TR>
			<TD width="50px" height="20px">
				<input type="button" value="更新" style="WIDTH: 50px" onclick="javascript:if(afUpdChk()==false){return false;}else{if (confirm('更新しますか？')){frmNyuryoku.hidUpdPhase.value='2';frmNyuryoku.submit();}}" id="btnUpd" name="btnUpd">
			<br></TD>
			<TD width="2px" height="20px"></TD></tr>
			<tr>
			<TD width="50px" height="20px">
<%			if agintUpdPhase >= "3" then%> 
				<input type="button" value="削除" style="WIDTH: 50px" id="btnDelete2" name="btnDelete" disabled>
<%			else%>
				<input type="button" value="削除" style="WIDTH: 50px" onclick="javascript:if (confirm('削除しますか？')==false){return false;}else{frmNyuryoku.hidUpdPhase.value='3';frmNyuryoku.submit();}" id="btnDelete2" name="btnDelete">
<%			end if%>
			</TD>
			</TR>
		</TABLE>
<%	end if%>
	</td>
	</tr>
	</table>
	</form>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
Sub asEditHTML_EigyoshoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_EigyoshoM() 
'*  版数　　　: 001
'*  機能概要　: 営業所名表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/13 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx	'ループカウンタ
	Dim aplngCd		'
	
%>
	<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">営業所名</font>
	</td>
<%
	'登録モード時
	if agintPhase = agSHORI_ADD then%>
		<td NOWRAP WIDTH="160px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select id="selEigyoshoList" name="selEigyoshoList" style="WIDTH:150px">
<%				'営業所名称セット%>
				<option value='0' selected>全営業所</option>
<%				aplngIdx = 0
				if apEigyoushoTotalData > 0 then
					Do until aplngIdx > ubound(agstrEigyoshoMData,2) %>
						<option value="<% = agstrEigyoshoMData(0,aplngIdx) %>"><% = agstrEigyoshoMData(1,aplngIdx) %></option>
	<%					aplngIdx = aplngIdx + 1
					Loop
				end if%>
			</select>
		</td>
<%	else
	'更新モード時%>
<%		if aglngEigyoshoCd = 0 then 
			agstrEigyoshoNm = "全営業所"
		end if	
%>		
		<td NOWRAP WIDTH="160px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<INPUT type="hidden" name="hidEigyoshoCd" value="<% = aglngEigyoshoCd %>">
			<label name="lblEigyoshoNm"><%=agstrEigyoshoNm%></label>
		</td>
<%	end if
end sub
%>

<%
Sub asEditHTML_Hacchubi()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Hacchubi() 
'*  版数　　　: 001
'*  機能概要　: 入力部の発注日データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/06/13 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ
	dim apstrHiduke			'更新時の日付

	Dim apstrHiduke_Y		'日付(年)		 
	Dim	apstrHiduke_M		'日付(月) 
	Dim	apstrHiduke_D		'日付(日) 

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))

	'登録モード時
%>
	<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">発注日</font>
	</td>
<%
	if agintPhase = agSHORI_ADD then
		apstrHiduke = now
%>
		<td noWrap width="230px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<%'年%>
			<select id="selHacchubi_Year" name="selHacchubi_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi_Hiduke();">
		   <%for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",apstrHiduke) then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			年
		<%'月%>
			<select id="selHacchubi_Month" name="selHacchubi_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_Hiduke();">
		   <%for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",apstrHiduke) then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			月
		<%'日%>
			<select id="selHacchubi_Day" name="selHacchubi_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi_Hiduke();">
		   <%for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",apstrHiduke) then	'システム日か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			 next%>
			</select>
			日
			<FONT id="Youbi_Hiduke"></FONT>
		</td>
<%	else
	'更新モード時
		apstrHiduke_Y = DatePart("yyyy",agstrHacchubi)	'日付(年)		 
		apstrHiduke_M = DatePart("m",agstrHacchubi)		'日付(月) 
		apstrHiduke_D = DatePart("d",agstrHacchubi)		'日付(日) 
	
		'日付編集
		apstrHiduke = apstrHiduke_Y & "年"
		if apstrHiduke_M < 10 then
			apstrHiduke = apstrHiduke & "0" & apstrHiduke_M & "月"  
		else
			apstrHiduke = apstrHiduke & apstrHiduke_M & "月"  
		end if
		if apstrHiduke_D < 10 then
			apstrHiduke = apstrHiduke & "0" & apstrHiduke_D & "日"  
		else
			apstrHiduke = apstrHiduke & apstrHiduke_D & "日"  
		end if
%>		
		<td noWrap width="230px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<INPUT type="hidden" name="hidHacchubi" value="<% = agstrHacchubi %>">
			<label name="lblhidHacchubi"><%=apstrHiduke%><%=afGet_WeekDay(apstrHiduke)%></label>
		</td>
<%  end if%>		
		
<%
end sub
%>

<%
Sub asEditHTML_ShimeTime(apintTodayFlg)
'************************************************************************
'*  関数名　　: Sub asEditHTML_ShimeTime() 
'*  版数　　　: 001
'*  機能概要　: 入力部の発注締時間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/06/13 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintCnt
	Dim apstrDefaultHH
	Dim apstrDefaultNN
	Dim apstrTitleNm
	Dim apstrFieldNm_HH
	Dim apstrFieldNm_NN
	Dim apstrDisabled
	
	apstrDisabled = ""	

	'登録時
	if agintPhase = agSHORI_ADD then
		apstrDefaultHH = ""
		apstrDefaultNN = ""
	else
		if apintTodayFlg = 0 then
			apstrDefaultHH = LEFT(afSetShimeTime(agstrShimeTime),2)
			apstrDefaultNN = RIGHT(afSetShimeTime(agstrShimeTime),2)
		else
			apstrDefaultHH = LEFT(afSetShimeTime(agstrTodayShimeTime),2)
			apstrDefaultNN = RIGHT(afSetShimeTime(agstrTodayShimeTime),2)
			if agintTodayUpdFlg = 0 then
				apstrDisabled = "disabled"	
			end if
		end if
	end if

	if apintTodayFlg = 0 then
		apstrTitleNm = "通常"
		apstrFieldNm_HH = "selShimeTime_HH"
		apstrFieldNm_NN = "selShimeTime_NN"
	else
		apstrTitleNm = "当日"
		apstrFieldNm_HH = "selTodayShimeTime_HH"
		apstrFieldNm_NN = "selTodayShimeTime_NN"
	end if
	
%>
	<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white"><%=apstrTitleNm%></font>
	</td>
		<td noWrap width="230px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select name="<%=apstrFieldNm_HH%>" style="WIDTH: 37px" <%=apstrDisabled%>>
					<option value=""></option>
			<% for apintCnt = 0 to 23
				if not(apintCnt = 6) then%>
				<% if right("00" & apintCnt,2) = cstr(apstrDefaultHH) then %>
					<option value="<%=apstrDefaultHH%>" selected><%=apstrDefaultHH%></option>
				<% else %>
					<option value="<%=RIGHT("00" & apintCnt,2)%>"><%=RIGHT("00" & apintCnt,2)%></option>
				<% end if 
				end if%>
			<% next %>
			</select>：<select name="<%=apstrFieldNm_NN%>" style="WIDTH: 37px" <%=apstrDisabled%>>
					<option value=""></option>
			<% select case apstrDefaultNN
			   case "00"%>
					<option value="00" selected>00</option>
					<option value="30">30</option>
			<% case "30"%>	
					<option value="00">00</option>
					<option value="30" selected>30</option>
			<% case else%>	
					<option value="00">00</option>
					<option value="30">30</option>
			<% end select%>	
			</select>
		</td>
<%
end sub
%>

<%
Sub asEditHTML_KigyoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_KigyoM() 
'*  版数　　　: 001
'*  機能概要　: 企業名表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx	'ループカウンタ
	Dim aplngCd		'
	
%>
	<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">企業名</font>
	</td>
<%	'登録モード時
	if agintPhase = agSHORI_ADD then%>
		<td NOWRAP WIDTH="160px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<select name="selKigyoList" style="WIDTH:150px" size="1"
				onchange="JavaScript:if(frmNyuryoku.selTenpo.disabled==false){csChgSecondListValue(frmNyuryoku.selTenpo,frmNyuryoku.selKigyoList.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);}afSetHaisoList();">						   
<% call csMakeList(agstrKigyoMData,0,1,null,false,agKigyoTotalData) %>
			</select>
		</td>
<%	else
	'更新モード時%>
<%		if aglngKigyoCd = "0" then 
			agstrKigyoNm = "全企業"
		end if%>		
		<td NOWRAP WIDTH="160px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<INPUT type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
			<label name="lblKigyoNm"><%=agstrKigyoNm%></label>
		</td>
<%	end if
end sub
%>

<%
Sub asEditHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 店舗名表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/10 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim aplngIdx	'ループカウンタ
	Dim aplngCd		'
%>
	<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">店舗名</font>
	</td>
<%	'登録モード時
	if agintPhase = agSHORI_ADD then%>
		<td NOWRAP WIDTH="160px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<div id="divTenpo">
		</td>
<%	else
	'更新モード時%>
<%		if aglngTenpoCd = "0" then 
			agstrTenpoNm = "全店舗"
		end if%>		
		<td NOWRAP WIDTH="160px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" >
			<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<label name="lblTenpoNm"><%=agstrTenpoNm%></label>
		</td>
<%	end if
end sub
%>

<%
Sub asEditHTML_Joken()
'************************************************************************
'*  関数名　　: Sub asEditHTML_Joken() 
'*  版数　　　: 001
'*  機能概要　: 選択条件（営業所／店舗）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2002/06/12 Ver 001 版数を001とする  by 中本
'************************************************************************
%>
	<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white">選択条件</font>
	</td>
<%
	'登録モード時
	if agintPhase = agSHORI_ADD then%>
		<td noWrap width="150px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<INPUT type='radio' name='radSentaku' value='1' checked onclick="frmNyuryoku.radSentaku.value=this.value;afchngSentaku();">営業所
			<INPUT type='radio' name='radSentaku' value='2' onclick="frmNyuryoku.radSentaku.value=this.value;afchngSentaku();">店舗
		</td>
<%	else%>
		<td noWrap width="150px" HEIGHT="20px" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;
		</td>
<%  end if
end sub
%>

<%
Function afSelect_EigyoushoM()
'************************************************************************
'*  関数名　　: Function afSelect_EigyoushoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 中本
'*			 : 2001/03/27 Ver 002 営業所のない仕入先を考慮　by 山村
'************************************************************************

'	Dim apEigyoushoTotalData	'仕入先マスタ取得件数

	afSelect_EigyoushoM = false

	'HTML作成		
	xStr = "SELECT 営業所CD, 営業所略称 FROM M_仕入先営業所"
	xStr = xStr & " WHERE (((仕入先CD)=" & aglngShiiresakiCd & "))"
	xStr = xStr & " ORDER BY 営業所CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,apEigyoushoTotalData,agstrEigyoshoMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'	call asErrorHTML_EigyoshoNM(SQL_DATA_NONE)		'Del by 山村 2001/03/27
	'	exit function									'Del by 山村 2001/03/27
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function 
	end select

	afSelect_EigyoushoM = true

end Function
%>

<%
Function afGet_WeekDay(apstrDay)
'************************************************************************
'*  関数名　　: Function afGet_WeekDay() 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/26 Ver 001 版数を001とする  by 中本
'************************************************************************
	
	select case WeekDay(apstrDay)
	case 1
		afGet_WeekDay = "（日）"
	case 2
		afGet_WeekDay = "（月）"
	case 3
		afGet_WeekDay = "（火）"
	case 4
		afGet_WeekDay = "（水）"
	case 5
		afGet_WeekDay = "（木）"
	case 6
		afGet_WeekDay = "（金）"
	case 7
		afGet_WeekDay = "（土）"
	end select		

end function
%>

<%
function afFormatDate(apstr_Y,apstr_M,apstr_D)
'************************************************************************
'*  関数名　　: function afFormatDate() 
'*  版数　　　: 001
'*  機能概要　: 日付編集
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/30 Ver 001 版数を001とする  by 中本
'************************************************************************

	dim apstrDate	'編集された日付

	if (apstr_M < 10) then
		apstrDate = apstr_Y & "/" & "0" & apstr_M
	else
		apstrDate = apstr_Y & "/" & apstr_M
	end if
	if (apstr_D < 10) then
		apstrDate = apstrDate & "/" & "0" & apstr_D
	else
		apstrDate = apstrDate & "/" & apstr_D
	end if
	
	afFormatDate = apstrDate

end function
%>

<%
Function afSelect_KigyoM()
'************************************************************************
'*  関数名　　: Function afSelect_KigyoM() 
'*  版数　　　: 001
'*  機能概要　: 条件入力部の企業名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 中本
'*            : 2008/01/08 Rev8.1.8 新環境バグ対応 by M.Iiduka
'************************************************************************

	afSelect_KigyoM = false

	'HTML作成		
	xStr = "SELECT 0 as 企業CD,'全企業' as 企業略称 FROM M_企業 "
	xStr = xStr & "UNION "
	xStr = xStr & "SELECT M_企業選択.企業CD, M_企業.企業略称 "
	xStr = xStr & "FROM M_企業選択 INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD "
	xStr = xStr & "WHERE (M_企業選択.仕入先CD=" & aglngShiiresakiCd & ") "
	'xStr = xStr & "ORDER BY M_企業選択.企業CD"
	xStr = xStr & "ORDER BY 企業CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agKigyoTotalData,agstrKigyoMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(1)
		exit function 
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function 
	end select

	afSelect_KigyoM = true

end Function
%>

<%
Sub asMK_TenpoArrow()
'************************************************************************
'*  関数名　　: Sub asMK_TenpoArrow() 
'*  版数　　　: 001
'*  機能概要　: Java用の配列に店舗マスタ情報を格納する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/13 Ver 001 版数を001とする  by 中本 
'************************************************************************
%>
		<SCRIPT LANGUAGE="JavaScript">
		<!--

<%		Dim aplngIdx	%>
		for (aplngIdx=0;aplngIdx < <%=ubound(agstrTenpoMData,2) + 1%>;aplngIdx++) {
			agTenpoArray[aplngIdx] = new Array;
		}
<%
		for aplngIdx =0 to ubound(agstrTenpoMData,2)
%>
			agTenpoArray[<%=aplngIdx%>][0] = "<%= cfSetZero(agstrTenpoMData(0,aplngIdx)) %>";
			agTenpoArray[<%=aplngIdx%>][1] = "<%= cfSetSpace(agstrTenpoMData(1,aplngIdx)) %>";
			agTenpoArray[<%=aplngIdx%>][2] = "<%= cfSetSpace(agstrTenpoMData(2,aplngIdx)) %>";
<%
		next
%>
		agTenpoDataCnt = "<%= agTenpoTotalData %>";
		-->
		</script>

<%
end sub
%>


<%
Function afSelect_TenpoM()
'************************************************************************
'*  関数名　　: Function afSelect_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 条件入力部の企業名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/16 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apIdx 'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apIdx2 'ﾙｰﾌﾟｶｳﾝﾀ
	Dim apstrKigyoMData_List

	afSelect_TenpoM = false

	'HTML作成		
	xStr = "SELECT M_店舗.企業CD,M_店舗.店舗CD, M_店舗.店舗名称" & _ 
			" FROM M_企業選択 INNER JOIN M_企業 ON M_企業選択.企業CD = M_企業.企業CD" & _
			" INNER JOIN M_店舗 ON M_企業.企業CD = M_店舗.企業CD" & _
			" WHERE M_企業選択.仕入先CD=" & aglngShiiresakiCd & _
			" UNION" & _
			" SELECT 0 as 企業CD,0 as 店舗CD,' ' as 店舗名称" & _
			" FROM M_店舗" & _
			" ORDER BY M_店舗.企業CD,M_店舗.店舗CD" 


	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agTenpoTotalData,agstrTenpoMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function 
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML(SQL_NG)
		exit function 
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valTenpo"								        '店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									        '店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								        '店舗リスト組織上位毎カウント JAVA格納配列名

	call csMoveArray(agstrKigyoMData,cgintFirst)							'配列セット(企業)
	call csMoveArray(agstrTenpoMData,cgintSecond)					        '配列セット(店舗)
	call csMakeSecondArray(SQL_SUCCESS,agKigyoTotalData,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue

	'JavaScriptの配列にデータを格納
	Call asMK_TenpoArrow()

	afSelect_TenpoM = true

end Function
%>

<%
Sub asErrorHTML(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/12 Ver 001 版数を001とする  by 中本
'************************************************************************
	'HTML作成

%>
	<body onload="afRedraw_fraMeisai();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	select case apintErrorNumber%>	
<%	case 1%>	
		<font color="red" ><strong>企業マスタに必要なデータが存在しませんでした</strong></font>
<%	case 2%>	
		<font color="red" ><strong>店舗マスタに必要なデータが存在しませんでした</strong></font>
<%	case 3%>
		<font color="red" ><strong>配送パターンマスタに必要なデータが存在しませんでした</strong></font>
<%	case SQL_NG%>	
		<font color="red" ><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください<br></strong></font>	
<%	end select%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>

<%function afSetShimeTime(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetShimeTime() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: apintNohinbi
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'************************************************************************

	select case apintNohinbi
	case Null,""," "
	    afSetShimeTime = ""
	case else
	    afSetShimeTime = apintNohinbi
	end select

end function%>

<%
function afGetControlM()
'************************************************************************
'*  関数名　　: function afGetControlM() 
'*  版数　　　: 001
'*  機能概要　: 発注日切替時間取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL

	afGetControlM = false
	
	'M_企業選択からデータ取得
	apstrSQL = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
		   
    select case cfGetSearchData(apstrSQL,agstrKirikaeTime,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asMsgHTML("基本マスタが登録されていません","")
		exit function
	case SQL_NG
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
    end select
	
	afGetControlM = true
	
End function
%>

<%
function afGetNohinbi()
'************************************************************************
'*  関数名　　: function afGetNohinbi() 
'*  版数　　　: 001
'*  機能概要　: 当日納品日存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'*            : 2005/07/21 Rev5.7.15 配送パターン追加対応 by 安倍
'************************************************************************
	Dim apobjCommand		'ｺﾏﾝﾄﾞ
	Dim apHaisoCd

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afGetNohinbi=false

	' 登録ならば
	If agintPhase = agSHORI_ADD Then
		apHaisoCd = Request("selHaiso_L")
	Else
		apHaisoCd = agstrHaisoCd
	End If

	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'M_仕入先ｶﾚﾝﾀﾞ更新処理
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PM_当日納品区分取得"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("Return_Value",3,4)							'結果戻り値
		.Parameters.Append .CreateParameter("intShiiresakiCd",3,1,,aglngShiiresakiCd)	'仕入先CD
		.Parameters.Append .CreateParameter("numKigyoCd",3,1,,aglngKigyoCd)				'企業CD
		.Parameters.Append .CreateParameter("numTenpoCd",3,1,,aglngTenpoCd)				'店舗CD
		.Parameters.Append .CreateParameter("numEigyoshoCd",3,1,,aglngEigyoshoCd)		'営業所CD
		.Parameters.Append .CreateParameter("strHacchubi",200,1,10,agstrHacchubi)		'発注日
		' 配送パターンCD (リストフレーム部から取得)
		.Parameters.Append .CreateParameter("intHaisoPattern",3,1,,apHaisoCd)
		
		'実行
		.Execute
		
		If Err.number <> 0 Then
			call asUpdErrorHTML(Err.number)
			exit function
		else	
			agintTodayUpdFlg = .Parameters("Return_Value").Value
		End If

	End With

	'ｵﾌﾞｼﾞｪｸﾄ解放
	Set apobjCommand = Nothing
	
	'DB接続解除
	call cfCloseDatabase

	afGetNohinbi=true

end  function
%>

<%
Sub asEditHTML_HaisoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_HaisoM() 
'*  版数　　　: 001
'*  機能概要　: 配送パターンセレクトボックスHTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/15 Rev5.7.15 版数を001とする  by 安倍
'************************************************************************
%>
	<td nowrap width=="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
		<font color="white">配送パターン名</font>
	</td>
<%	' 登録時
	If agintPhase = agSHORI_ADD Then
%>		<td nowrap width="150px" height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<div id="divHaiso">
		</td>
<%	Else
		If agstrHaisoCd = "0" Then
			agstrHaisoNm = "基本配送"
		End If
%>
		<td nowrap width="150px" bgcolor="<% = MASTER_TABLE_FIELD %>" align="left">
			<INPUT type="hidden" name="hidHaisoCd" value="<% = agstrHaisoCd %>">
			<!-- 配送パターンCDを表示 -->
			<LABEL name="lblHaisoNm"><% = agstrHaisoNm %></LABEL>
		</td>
<%
	End If
End Sub
%>

<%
Function afSelect_HaisoM()
'************************************************************************
'*  関数名　　: Function afSelect_HaisoM() 
'*  版数　　　: 001
'*  機能概要　: 条件入力部の配送パターン名データセット
'*  引数　　　: 無し
'*  戻り値　　: 正常: true, 失敗: false
'*  備考　　　:
'*  更新履歴　: 2005/07/21 Rev5.7.15 版数を001とする  by 安倍
'************************************************************************
	Dim xSql
	Dim apIdx
	Dim apstrKigyoMData_List

	afSelect_HaisoM = false

	' 検索クエリを作成
	xSql = " SELECT M_仕入先配送パターン.企業CD "
	xSql = xSql & " ,M_仕入先配送パターン.配送パターンCD "
	xSql = xSql & " ,M_仕入先配送パターン.配送パターン名称 "
	xSql = xSql & " FROM M_仕入先配送パターン "
	xSql = xSql & " WHERE M_仕入先配送パターン.仕入先CD = " & aglngShiiresakiCd
	xSql = xSql & " UNION SELECT M_企業.企業CD ,99999 ,'全配送' FROM M_企業 "
	xSql = xSql & " UNION SELECT M_企業.企業CD ,0 ,'基本配送' FROM M_企業 "
	xSql = xSql & " UNION SELECT 0 ,99999 ,'全配送' FROM M_企業 "
	xSql = xSql & " UNION SELECT 0 ,0 ,'基本配送' FROM M_企業 "
	xSql = xSql & " ORDER BY 企業CD ASC, M_仕入先配送パターン.配送パターンCD ASC "

	' クエリを実行して検索結果を取得する
	agintHaisoResult = cfMkArraySearchData(xSql, aglngHaisoCount, agstrHaisoMTbl, true)

	Select Case agintHaisoResult
		Case SQL_NG		' SQLエラー発生
			Call asErrorHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE	' 検索該当データ無し
			Call asErrorHTML(3)
			Exit Function
	End Select

	'親子リスト配列作成
	cgstrSecondValueNm = "valHaiso"		' 配送パターンリストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm  = "txtHaiso"		' 配送パターンリストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm = "cntHaiso"		' 配送パターンリスト組織上位毎カウント JavaScript格納配列

	' 企業データ(親側)データをセット
	Call csMoveArray(agstrKigyoMData, cgintFirst)
	' 配送パターンデータ(子側)データをセット
	Call csMoveArray(agstrHaisoMTbl, cgintSecond)
	' 親子関係を作成
	Call csMakeSecondArray(SQL_SUCCESS, agKigyoTotalData, 0, 0, 1, 2)
	Call csChgSecondListValue

	' JavaScript配列に配送パターンのデータを格納
	Call asMK_HaisoArrow

	afSelect_HaisoM = true
End Function
%>

<%
Sub asMK_HaisoArrow()
'************************************************************************
'*  関数名　　: Sub asMK_HaisoArrow
'*  版数　　　: 001
'*  機能概要　: Java用の配列に配送パターンマスタ情報を格納する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/21 Rev5.7.15 版数を001とする  by 安倍
'************************************************************************
%>
	<SCRIPT LANGUAGE="JavaScript">
	<!--
	// 配送パターン配列の要素数分JavaScript用配列を確保
	for(aplngIdx = 0; aplngIdx < <% = UBound(agstrHaisoMTbl,2) + 1 %>; aplngIdx++){
		agHaisoArray[aplngIdx] = new Array;
	}
<%
	Dim	aplngIdx
	For aplngIdx = 0 To UBound(agstrHaisoMTbl,2)
%>
		// 企業CDをJavaScript配列に格納
		agHaisoArray[<% = aplngIdx %>][0] = "<% = cfSetZero(agstrHaisoMTbl(0,aplngIdx)) %>";
		// 配送パターンCDをJavaScript配列に格納
		agHaisoArray[<% = aplngIdx %>][1] = "<% = cfSetZero(agstrHaisoMTbl(1,aplngIdx)) %>";
		// 配送パターン名称をJavaScript配列に格納
		agHaisoArray[<% = aplngIdx %>][2] = "<% = cfSetSpace(agstrHaisoMTbl(2,aplngIdx)) %>";
<%
	Next
%>
	// データ件数をJavaScript変数に格納
	agHaisoDataCnt = "<% = aglngHaisoCount %>";
	//-->
	</SCRIPT>
<%
End Sub
%>

