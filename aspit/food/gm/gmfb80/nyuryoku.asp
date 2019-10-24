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
'*  ﾌｧｲﾙ名		    : nyuryoku.asp
'*  版数			: 002
'*  機能概要		: 検索結果画面表示・更新処理
'*  備考			:
'*  更新履歴　　	: 2005/03/03 Ver 001 版数を001とする  by 元野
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
	<% csGetDayname "document.frmNyuryoku.selHiduke_Year","document.frmNyuryoku.selHiduke_Month","document.frmNyuryoku.selHiduke_Day","Youbi_Hiduke" %>
	return true;
}
function afGetYoubi_Hacchu()
{
	<% csGetDayname "document.frmNyuryoku.selHacchu_Year","document.frmNyuryoku.selHacchu_Month","document.frmNyuryoku.selHacchu_Day","Youbi_Hacchu" %>
	return true;
}

function afSetYasumi()
{
	var apstrKyujituKbn;
	
	apstrKyujituKbn = document.frmNyuryoku.selKyujituKbnList.value;
	
	if(apstrKyujituKbn == 1){ 
		//休日区分=1(:配送)のとき
		frmNyuryoku.selHacchu_Year.disabled=false;
		frmNyuryoku.selHacchu_Month.disabled=false;
		frmNyuryoku.selHacchu_Day.disabled=false;
	}else{
		//休日区分=0(:休日)のとき
		frmNyuryoku.selHacchu_Year.disabled=true;
		frmNyuryoku.selHacchu_Month.disabled=true;
		frmNyuryoku.selHacchu_Day.disabled=true;
	}
	return true;
}


//登録前チェック(更新ボタン押下時)
function afAddDateChk()
{
	//店舗選択ﾁｪｯｸ 
	if((document.frmNyuryoku.selTenpo.value!="0") && (document.frmNyuryoku.selTiku.value!="0")){
		alert("店舗と地区の両方の指定はできません");frmNyuryoku.selTiku.focus();
		return false;
	}

	//妥当チェック
	<% csChkDate "document.frmNyuryoku.selHiduke_Year","document.frmNyuryoku.selHiduke_Month","document.frmNyuryoku.selHiduke_Day" %>
	<% csChkDate "document.frmNyuryoku.selHacchu_Year","document.frmNyuryoku.selHacchu_Month","document.frmNyuryoku.selHacchu_Day" %>
	<%' csChkDate "document.frmNyuryoku.selNouhin_Year","document.frmNyuryoku.selNouhin_Month","document.frmNyuryoku.selNouhin_Day" %>

	var apstrHiduke = parent.fraCommand.afFormat_Date(document.frmNyuryoku.selHiduke_Year.value,document.frmNyuryoku.selHiduke_Month.value,document.frmNyuryoku.selHiduke_Day.value); 
	var apstrHacchu = parent.fraCommand.afFormat_Date(document.frmNyuryoku.selHacchu_Year.value,document.frmNyuryoku.selHacchu_Month.value,document.frmNyuryoku.selHacchu_Day.value); 

	<%'納品日ﾁｪｯｸ%>
	if (apstrHiduke<frmNyuryoku.hidNow.value){
		alert("過去日付は設定できません");frmNyuryoku.selHiduke_Year.focus();
		return false;
	}

	<%'発注日ﾁｪｯｸ　//発注日>納品日はエラー%>
	if(document.frmNyuryoku.selHacchu_Year.disabled == false){
		if (apstrHacchu>=apstrHiduke){alert("発注日は納品日より前の日付を設定してください");document.frmNyuryoku.selHacchu_Year.focus();return false;}
		if (apstrHacchu<frmNyuryoku.hidNow.value){alert("過去日付は設定できません");document.frmNyuryoku.selHacchu_Year.focus();return false;}
	}

	frmNyuryoku.hidNouhin.value=apstrHiduke
	if(document.frmNyuryoku.selHacchu_Year.disabled == false){
		frmNyuryoku.hidHacchu.value=apstrHacchu	
	}
	return true;
}

//更新前チェック(検索ボタン押下時)
function afUpdChk()
{
	var apstrKyujituKbn;
	
	apstrKyujituKbn = document.frmNyuryoku.hidKyujituKbnList.value;
	var apstrHiduke = parent.fraCommand.afFormat_Date(document.frmNyuryoku.hidNouhin.value); 
	var apstrHacchu = parent.fraCommand.afFormat_Date(document.frmNyuryoku.selHacchu_Year.value,document.frmNyuryoku.selHacchu_Month.value,document.frmNyuryoku.selHacchu_Day.value); 

	//休日区分が1（：配送）の場合は納品日に日付をセット
	if (apstrKyujituKbn==1){

		//妥当チェック
		<% csChkDate "document.frmNyuryoku.selHacchu_Year","document.frmNyuryoku.selHacchu_Month","document.frmNyuryoku.selHacchu_Day" %>
		<%'発注日ﾁｪｯｸ　//発注日>納品日はエラー%>
		if(document.frmNyuryoku.selHacchu_Year.disabled == false){
			if (apstrHacchu>=apstrHiduke){alert("発注日は納品日より前の日付を設定してください");document.frmNyuryoku.selHacchu_Year.focus();return false;}
			if (apstrHacchu<frmNyuryoku.hidNow.value){alert("過去日付は設定できません");document.frmNyuryoku.selHacchu_Year.focus();return false;}
		}
	}
	frmNyuryoku.hidHacchu.value=apstrHacchu	
	return true;
}


//営業所名取得失敗時、明細画面の変更処理
function afRedraw_fraMeisai()
{
	parent.fraMeisai.location.href="../null.asp";
}

var agKigyoArray = new Array;
var agTenpoArray = new Array;
var agTenpoDataCnt;

-->
</script>
</head>

<%
	Dim agstrHiduke				'日付
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim aglngKensakuHoukou		'明細部検索方向
	Dim agblnResultFlg			'検索結果フラグ
	Dim agintPhase
	
	Dim aglngKigyoCd			'所属企業コード
	Dim agstrUserId				'引継ﾕｰｻﾞID
	Dim agintTiku			    '地区ﾃﾞｰﾀ
	Dim agstrTikuNm			    '地区ﾃﾞｰﾀ
	Dim agintTenpo			    '店舗ﾃﾞｰﾀ
	Dim agstrTenpoNm		    '店舗	
	Dim aglngCenter				'配送ｾﾝﾀｰ	
	Dim agstrCenterNm		    '配送ｾﾝﾀｰ	
	Dim aglngPattern		    '配送ﾊﾟﾀｰﾝ
	Dim agstrPatternNm		    '配送ﾊﾟﾀｰﾝ
	Dim agstrKyujituKbn			'休日区分
	Dim agstrHacchu				'発注日
	Dim agstrNouhin				'納品日

	Dim agintHyoujiKensu		'表示件数
	Dim agstrFrom				'検索FROM
	Dim agstrTo					'検索To
	Dim agstrCenterMTbl()		'配送センター格納用配列
	Dim agintCenterCnt			'配送センター検索数
	Dim agbooCenterRes			'配送センター検索結果
	Dim agstrPatternMTbl()		'配送パターン格納用配列
	Dim agintPatternCnt			'配送パターン検索数
	Dim agbooPatternRes			'配送パターン検索結果
	Dim agstrTenpoDataTbl()		'店舗保存配列
	Dim agstrTenpoDataCnt		'店舗保存配列・件数
	Dim agstrTenpoData			'全店舗ｺｰﾄﾞ格納文字列
	Dim agstrTikuDataTbl()		'地区保存配列
	Dim agstrTikuDataCnt		'地区保存配列・件数
	Dim agstrTikuData			'全地区ｺｰﾄﾞ格納文字列
	Dim agintKidouFlg			'店舗区分【3:本部 4:店舗】

	Const agSHORI_ADD = 0		'登録モード時
	Const agSHORI_UPD = 1		'更新モード時

	Dim apdisabled(0,1)
	'メイン
	call Main

Sub Main()

	Dim apintIndx

	'セッションチェック
	if not cfSessionChk then exit sub

	agintPhase		= cint(Request("hidPhase"))
	aglngKigyoCd	= session("wk_comcd")	'企業CD
	agintHyoujiKensu	= Request("hidHyoujikensu")
	agstrFrom		= Request("hidTaishoFrom")
	agstrTo			= Request("hidTaishoTo")
	if Request("hidKensakuHoukou") = "" then
		aglngKensakuHoukou	= "0"
	else
		aglngKensakuHoukou	= Request("hidKensakuHoukou")
	end if
	agstrUserId		= Session("LogonID")
	agintTiku		= cfSetZero(Request("hidTIKUcd"))			'地区CD
	agstrTikuNm		= Request("hidTIKUNm")			'地区
	agintTenpo		= cfSetZero(Request("hidTenpocd"))			'店舗CD
	agstrTenpoNm	= Request("hidTenpoNm")	'店舗
	aglngCenter		= Request("selCenterList")			'配送ｾﾝﾀｰCD
	agstrCenterNm	= cfSetSpace(Request("hidCenterNm"))	'配送ｾﾝﾀｰ	
	aglngPattern	= cfSetZero(Request("selPatternList"))	'配送ﾊﾟﾀｰﾝCD
	agstrPatternNm	= cfSetSpace(Request("hidPatternNm"))	'配送ﾊﾟﾀｰﾝ
	agstrKyujituKbn	= cfSetZero(Request("hidKyujituKbn"))	'休日区分
	agstrNouhin		= Request("hidNouhin")					'納品日
	agstrHacchu		= Request("hidHacchu")					'発注日

	'本部起動【3:本部 4:店舗】
	agintKidouFlg=Session("wk_ComType")
	if cstr(agintKidouFlg) = "4" then
		agintTenpo   = session("wk_BrcCD")	'店舗CD
	End if	
	'ボタンの制御
	If agintPhase=agSHORI_UPD And agstrKyujituKbn="1" Then
		apdisabled(0,agintPhase)=""
	Else	
		apdisabled(0,agintPhase)="disabled"
	End If
	
	If agintPhase=agSHORI_ADD Then	
		'配送センター取得
		if afGetCenter = false then exit sub
		'配送パターン取得
		if afGetPattern = false then exit sub
		'地区ﾃﾞｰﾀ取得
		if afGetTiku=false then exit sub
		'店舗ﾃﾞｰﾀ取得
		if afGetTenpo=false then exit sub

		'本部時のみ親子コンボ作成
		if cstr(agintKidouFlg) = "3" then
			cgstrSecondValueNm	= "valPattern"									'リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm	= "txtPattern"									'リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntPattern"									'リスト店舗毎カウント JAVA格納配列名
			call csMoveArray(agstrCenterMTbl,cgintFirst)						'配列セット(センター)
			call csMoveArray(agstrPatternMTbl,cgintSecond)						'配列セット(パターン)
			call csMakeSecondArray(agbooPatternRes,agintCenterCnt,0,0,1,2)		'Java配列セット
			call csResetSel
			call csChgSecondListValue()
		end if
	End If
	
Dim xYasumi(1)
	xYasumi(0)="休日"	
	xYasumi(1)="配送"	
%>
	<center>
		<body OnLoad="if(<%=agstrKyujituKbn%>=='1'&&<%=agintPhase%>==<%=agSHORI_UPD%>){afGetYoubi_Hacchu()};if(<%=agintPhase%>==<%=agSHORI_ADD%>){if(<%=cstr(agintKidouFlg)%>=='3'){csChgSecondListValue(
				  frmNyuryoku.selPatternList,frmNyuryoku.selCenterList.selectedIndex,<%=aglngPattern%>,false,false,valPattern,txtPattern,cntPattern);}afGetYoubi_Hiduke();afSetYasumi()};" >
			<form action="up.asp" method="post" name="frmNyuryoku" target="_self" onsubmit="return false">
				<INPUT type="hidden" name="hidUpdPhase">		<%'明細行の状態フェイズ%>
				<INPUT type="hidden" name="hidHyoujikensu" value="<%=agintHyoujiKensu%>">		<%'明細部表示件数%>
				<INPUT type="hidden" name="hidTaishoFrom" value="<%=agstrFrom%>">				<%'引継対象期間From%>
				<INPUT type="hidden" name="hidTaishoTo" value="<%=agstrTo%>">					<%'引継対象期間To%>
				<INPUT type="hidden" name="hidKensakuHoukou" value="<%=aglngKensakuHoukou%>">	<%'検索方向%>
				<INPUT type="hidden" name="hidKyujituKbnList" value="<% = agstrKyujituKbn %>">
				<INPUT type="hidden" name="hidNouhin" value="<% = agstrNouhin%>">
				<INPUT type="hidden" name="hidHacchu"  value="<% = agstrHacchu%>">
				<INPUT type="hidden" name="hidTIKUcd" value="<% = agintTiku %>">
				<INPUT type="hidden" name="hidTenpocd" value="<% = agintTenpo %>">
				<INPUT type="hidden" name="hidCenterList" value="<% = aglngCenter %>">
				<INPUT type="hidden" name="hidPatternList" value="<% = aglngPattern %>">
				<table WIDTH="300px" align="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td>
					<table width="300px" BORDER="0" CELLSPACING="0" CELLPADDING="1" height="26px">
						<tr>
							<td width="50%">
								<input type="button"value="配送登録へ" style="WIDTH:100%" onclick="frmHaiso.submit();" id="btnChg" name="btnChg">
							</TD>
							<td width="50%">
								<input type="button"value="締時間登録へ" style="WIDTH:100%" onclick="frmShime.submit();" id="btnChg" name="btnChg">
							</TD>
						</tr>
						</TD>
					</table>
					<p>	
					<table WIDTH="100%" HEIGHT="26px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
					<%if agintKidouFlg = 3 then	'本部起動時
					'配送センター名 %>
					<tr>
						<td NOWRAP WIDTH="15%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">配送部門名</font>
						</td>
						<%If agintPhase=agSHORI_ADD	Then'登録時%>
							<td NOWRAP WIDTH="100%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
								<select size="1" name="selCenterList" style="WIDTH:100%"
								 onchange="csChgSecondListValue(
								 frmNyuryoku.selPatternList,frmNyuryoku.selCenterList.selectedIndex,<%=aglngPattern%>,false,false,valPattern,txtPattern,cntPattern);">
										<%call csMakeList(agstrCenterMTbl,0,1,aglngCenter,false,agintCenterCnt)%>
								</select>
						<%Else	'更新時%>
							<td NOWRAP WIDTH="85%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrCenterNm%>
						<%End If%>
					<%else%>
						<input type="hidden" name="selCenterList" value="<%=agintTenpo%>">			
					<%end if%>
						</td>
					</tr>
				<%	'配送パターン名 %>
					<tr>
						<td NOWRAP WIDTH="5%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">配送パターン</font>
						</td>
						<%If agintPhase=agSHORI_ADD	Then'登録時%>
							<td NOWRAP WIDTH="5%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
								<select size="1" name="selPatternList" style="WIDTH:100%">
								<%if agintKidouFlg = 4 then	'店舗起動時
									call csMakeList(agstrPatternMTbl,1,2,aglngPattern,false,agintPatternCnt)
								end if%>	
								</select>
						<%Else	'更新時%>
							<td NOWRAP WIDTH="85%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrPatternNm%>
						<%End If%>
							</td>
					</tr>
				<%	'休日区分%>
					<tr>
						<td NOWRAP WIDTH="5%" bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
							<font color="white">休日区分</font>
						</td>
						<%If agintPhase=agSHORI_ADD	Then'登録時%>
							<td noWrap width="5%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
								<select id="selKyujituKbnList" name="selKyujituKbnList" onchange="afSetYasumi();afGetYoubi_Hacchu();" style="HEIGHT:20px;WIDTH:40%">
									<option value="0" selected>休日</option>
									<option value="1">配送</option>
								</select>
						<%Else	'更新時%>
							<td NOWRAP WIDTH="85%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=xYasumi(agstrKyujituKbn)%>
						<%End If%>
							</td>
					</tr>
					<%'地区%>
					<tr>
						<td width="5%" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
							<font color="white">地区名</font>
						</td>
						<%If agintPhase=agSHORI_ADD	Then'登録時%>
							<td width="5%" HEIGHT="26px" nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
								<select name="selTiku" style="WIDTH:100%">
									<option value="0">全地区</option>
									<%call csMakeList(agstrTikuDataTbl,0,1,agintTiku,false,agstrTikuDataCnt)%>
								</select>	
						<%Else	'更新時%>
							<td NOWRAP WIDTH="85%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrTikuNm%>
						<%End If%>
							</td>
					</tr>
					<%'店舗 %>
					<tr>
						<td width="5%" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
							<font color="white">店舗名</font>
						</td>
						<%If agintPhase=agSHORI_ADD	Then'登録時%>
							<td width="5%" HEIGHT="26px" nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
								<select name="selTenpo" style="WIDTH:100%">
									<option value="0">全店舗</option>
									<%call csMakeList(agstrTenpoDataTbl,0,1,agintTenpo,false,agstrTenpoDataCnt)%>
								</select>	
						<%Else	'更新時%>
							<td NOWRAP WIDTH="85%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrTenpoNm%>
						<%End If%>
							</td>
					</tr>
				<%	'日付%> 
				<tr>
					<%call asEditHTML_DefaultHiduke %>
				</tr>
				<%	'発注日%> 
				<tr>
					<%call asEditHTML_DefaultHacchu %>
				</tr>
					</table>
					<p>
					<table WIDTH="100%" HEIGHT="20px" BORDER="0" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
					<tr>
						<%If agintPhase=agSHORI_ADD	Then'登録時%>
							<td NOWRAP WIDTH="50 %" HEIGHT="20px" align="center">
								<input type="button" value="登録" style="WIDTH: 50%" <%=apdisabled(0,agSHORI_UPD)%> onclick="if(afAddDateChk()){javascript:if(confirm('登録しますか？')==true){frmNyuryoku.hidUpdPhase.value='1';frmNyuryoku.submit();}}" id="btnIns" name="btnIns">
							</td>
						<%Else	'更新時%>
							<td NOWRAP WIDTH="50 %" HEIGHT="20px" align="center">
								<input type="button" value="更新" style="WIDTH: 50%" <%=apdisabled(0,agSHORI_UPD)%> onclick="if(afUpdChk()){javascript:if(confirm('更新しますか？')==true){frmNyuryoku.hidUpdPhase.value='3';frmNyuryoku.submit();}}" id="btnUpd" name="btnUpd">
							</td>
						<%End If%>
						<td NOWRAP WIDTH="50%" HEIGHT="20px" align="center">
							<input type="button" value="削除" style="WIDTH: 50%" <%=apdisabled(0,agSHORI_ADD)%> onclick="javascript:if(confirm('削除しますか？')==true){frmNyuryoku.hidUpdPhase.value='2';frmNyuryoku.submit();}" id="btnDel" name="btnDel">
						</td>
					</tr><p>
					</table>	
				</table>
			<INPUT type="hidden" name="hidNow" value="<%=format(now,"yyyy/mm/dd")%>">	
			</form>
			<form action="nyuryoku_shime.asp" method="post" name="frmShime" target="_self" onsubmit="return false"></form>
			<form action="nyuryoku.asp" method="post" name="frmHaiso" target="_self" onsubmit="return false"></form>
		</body>
	</center>
</html>
<%
end sub
%>

<%
Sub asEditHTML_DefaultHiduke()
'************************************************************************
'*  関数名　　: Sub asEditHTML_DefaultHiduke() 
'*  版数　　　: 001
'*  機能概要　: 入力部の日付データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim aplngIdx			'ループカウンタ
	Dim apstrHiduke			'更新時の日付
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり

	Dim apstrHiduke_Y		'日付(年)		 
	Dim	apstrHiduke_M		'日付(月) 
	Dim	apstrHiduke_D		'日付(日) 

	'年コンボ　開始/終了
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",0,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))%>


	<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
		<font color="white">日付(納品日)</font>
	</td>
	
<%	If agintPhase=agSHORI_ADD Then	'登録時
		apstrHiduke = dateadd("d",1,now)%>
		
			<td noWrap width="5%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan=2">
			<%'年%>
				<select name="selHiduke_Year" style="HEIGHT: 26px" onChange="afGetYoubi_Hiduke();">
			   <%for aplngIdx = aplngYear_First to  aplngYear_Last
					if aplngIdx = DatePart("yyyy",apstrHiduke) then	'システム年か？%>
						<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
					end if			
				 next%>
				</select>年
			<%'月%>
				<select name="selHiduke_Month" style="HEIGHT: 26px" onChange="afGetYoubi_Hiduke();">
			   <%for aplngIdx = 1 to  12
					if aplngIdx = DatePart("m",apstrHiduke) then	'システム月か？%>
						<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
					end if			
				 next%>
				</select>月
			<%'日%>
				<select name="selHiduke_Day" style="HEIGHT: 26px" onChange="afGetYoubi_Hiduke();">
			   <%for aplngIdx = 1 to  31
					if aplngIdx = DatePart("d",apstrHiduke) then	'システム日か？%>
						<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
					end if			
				 next%>
				</select>日<font id="Youbi_Hiduke"></font>
			</td>
<%	Else	'更新モード時
		apstrHiduke_Y = DatePart("yyyy",agstrNouhin)	'日付(年)		 
		apstrHiduke_M = DatePart("m",agstrNouhin)		'日付(月) 
		apstrHiduke_D = DatePart("d",agstrNouhin)		'日付(日) 
	
		'日付編集
		agstrNouhin = apstrHiduke_Y & "年"
		if apstrHiduke_M < 10 then
			agstrNouhin = agstrNouhin & "0" & apstrHiduke_M & "月"  
		else
			agstrNouhin = agstrNouhin & apstrHiduke_M & "月"  
		end if
		if apstrHiduke_D < 10 then
			agstrNouhin = agstrNouhin & "0" & apstrHiduke_D & "日"  
		else
			agstrNouhin = agstrNouhin & apstrHiduke_D & "日"  
		end if	%>	
		<td NOWRAP HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrNouhin%>&nbsp;<%=afGet_WeekDay(agstrNouhin)%></td></td>
<%	End If
end sub
%>

<%
Sub asEditHTML_DefaultHacchu()
'************************************************************************
'*  関数名　　: Sub asEditHTML_DefaultHacchu() 
'*  版数　　　: 001
'*  機能概要　: 入力部の対象期間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ
	dim apstrHiduke			'更新時の日付
	
	Dim apDefault_Hacchu	'発注日のデフォルト値 

	Dim apstrHiduke_Y		'日付(年)		 
	Dim	apstrHiduke_M		'日付(月) 
	Dim	apstrHiduke_D		'日付(日) 
	
	Dim xSyoriFlg

	xSyoriFlg=0
	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",0,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))

	If agintPhase=agSHORI_UPD AND agstrKyujituKbn="0" Then
		xSyoriFlg=1
	End If		

	'発注日セット%>
	<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
		<font color="white">発注日</font>
	</td>
	<%If xSyoriFlg=0 Then	'登録時
		If agintPhase=agSHORI_ADD Then
			apDefault_Hacchu = now
		Else
			apDefault_Hacchu = agstrHacchu
		End If%>

		<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"  colspan=2">
		<%'年%>
			<select id="selHacchu_Year" name="selHacchu_Year" style="HEIGHT: 26px" onChange="afGetYoubi_Hacchu();">
			<%for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",apDefault_Hacchu) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next%>
			</select>年
		<%'月%>
			<select id="selHacchu_Month" name="selHacchu_Month" style="HEIGHT: 26px" onChange="afGetYoubi_Hacchu();">
			<%for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",apDefault_Hacchu) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next%>
			</select>月
		<%'日%>
			<select id="selHacchu_Day" name="selHacchu_Day" style="HEIGHT: 26px;" onChange="afGetYoubi_Hacchu();">
			<%for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",apDefault_Hacchu) then	'設定値であれば選択行に%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next%>
			</select>日<font id="Youbi_Hacchu"></font>&nbsp;
		</td>
<%	Else	'更新モード時
		If agstrKyujituKbn="0" Then%>
			<td NOWRAP width="5%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td>
<%		Else
			apstrHiduke_Y = DatePart("yyyy",agstrHacchu)	'日付(年)		 
			apstrHiduke_M = DatePart("m",agstrHacchu)		'日付(月) 
			apstrHiduke_D = DatePart("d",agstrHacchu)		'日付(日) 
	
			'日付編集
			agstrHacchu = apstrHiduke_Y & "年"
			if apstrHiduke_M < 10 then
				agstrHacchu = agstrHacchu & "0" & apstrHiduke_M & "月"  
			else
				agstrHacchu = agstrHacchu & apstrHiduke_M & "月"  
			end if
			if apstrHiduke_D < 10 then
				agstrHacchu = agstrHacchu & "0" & apstrHiduke_D & "日"  
			else
				agstrHacchu = agstrHacchu & apstrHiduke_D & "日"  
			end if	%>	
			<td NOWRAP width="5%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrHacchu%>&nbsp;<%=afGet_WeekDay(agstrHacchu)%></td>
<%		End If	
	End If
end sub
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
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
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
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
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
function afGetCenter()
'************************************************************************
'*  関数名　　: function afGetCenter() 
'*  版数　　　: 001
'*  機能概要　: 配送センターデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************

	afGetCenter = false
	
	'M_店舗からデータ取得
	xStr = " SELECT 店舗CD,店舗名称"
	xStr = xStr & "  FROM M_店舗"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & "   AND 店舗区分=2"
	xStr = xStr & " ORDER BY 店舗CD"
	
	agbooCenterRes=cfMkArraySearchData(xStr,agintCenterCnt,agstrCenterMTbl,True)
	
   	select case agbooCenterRes
	case SQL_NG
	'エラー
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asMessageHTML(0)
		exit function
	end select
	
	afGetCenter = true
	
End function
%>

<%
function afGetPattern()
'************************************************************************
'*  関数名　　: function afGetPattern() 
'*  版数　　　: 001
'*  機能概要　: 配送パターンデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************

	afGetPattern = false
	
	'M_配送パターンからデータ取得
	xStr = " SELECT 配送部門CD,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
	xStr = xStr & "  FROM M_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
	if agintKidouFlg = 4 then
		xStr = xStr & "   AND 配送部門CD=" & agintTenpo
	end if
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT 店舗CD,0,'基本配送'"
	xStr = xStr & "   FROM M_店舗"
	xStr = xStr & "  WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & "    AND 店舗区分=2"
	if agintKidouFlg = 4 then
		xStr = xStr & "   AND 店舗CD=" & agintTenpo
	end if	
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT 店舗CD,99999,'全配送'"
	xStr = xStr & "   FROM M_店舗"
	xStr = xStr & "  WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & "    AND 店舗区分=2"
	if agintKidouFlg = 4 then
		xStr = xStr & "   AND 店舗CD=" & agintTenpo
	end if	
	xStr = xStr & " ORDER BY 配送部門CD,配送ﾊﾟﾀｰﾝCD"	

	agbooPatternRes=cfMkArraySearchData(xStr,agintPatternCnt,agstrPatternMTbl,True)
	
   	select case agbooPatternRes
	case SQL_SUCCESS '正常
	case SQL_NG    	 'エラー
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asMessageHTML(1)
		exit function
	end select
	
	afGetPattern = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/04 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	apstrSql = " SELECT 店舗CD,店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 店舗区分<>2"
			   
	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG'ｴﾗｰ
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE'検索ﾃﾞｰﾀ無し
		call asMessageHTML(2)
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function
%>

<%
function afGetTiku()
'************************************************************************
'*  関数名　　: function afGetTiku() 
'*  版数　　　: 001
'*  機能概要　: 地区ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/04 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTikuCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTiku = false
	
	apstrSql = " SELECT 地区CD,地区名称" & _
			   " FROM M_地区" & _
			   " WHERE 企業CD=" & aglngKigyoCd 
			   
	select case cfMkArraySearchData(apstrSql,agstrTikuDataCnt,agstrTikuDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asMessageHTML(3)
		exit function
	case SQL_SUCCESS
	end select

	afGetTiku = true

End function
%>

<%
sub asMessageHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 0
			apstrMsg = "配送センターが登録されていません"
		case 1
			apstrMsg = "配送パターンが登録されていません"
		case 2
			apstrMsg = "店舗マスタが登録されていません"
		case 3
			apstrMsg = "地区マスタが登録されていません"
		case 5
			apstrMsg = "更新しました"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>	
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>
