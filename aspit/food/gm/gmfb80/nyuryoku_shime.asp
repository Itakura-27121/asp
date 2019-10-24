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
'*  ﾌｧｲﾙ名		    : nyuryoku_shime.asp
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
function afGetYoubi_Hacchu()
{
	<% csGetDayname "document.frmNyuryoku.selHacchu_Year","document.frmNyuryoku.selHacchu_Month","document.frmNyuryoku.selHacchu_Day","Youbi_Hacchu" %>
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
	<% csChkDate "document.frmNyuryoku.selHacchu_Year","document.frmNyuryoku.selHacchu_Month","document.frmNyuryoku.selHacchu_Day" %>

	var apstrHacchu = parent.fraCommand.afFormat_Date(document.frmNyuryoku.selHacchu_Year.value,document.frmNyuryoku.selHacchu_Month.value,document.frmNyuryoku.selHacchu_Day.value); 
	if (apstrHacchu<frmNyuryoku.hidNow.value){alert("過去日付は設定できません");document.frmNyuryoku.selHacchu_Year.focus();return false;}

	frmNyuryoku.hidHacchu.value=apstrHacchu	

	//締時間チェック
	if (asChkShimeTime()==false){return false;}

	return true;
}

//更新前チェック(更新ボタン押下時)
function afUpdChk()
{
	if (frmNyuryoku.hidHacchu.value<frmNyuryoku.hidNow.value){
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
	var apvcrShimeTime =document.frmNyuryoku.selShimeTime_HH.value + ":" + document.frmNyuryoku.selShimeTime_NN.value;
	var apvcrTodayShimeTime =document.frmNyuryoku.selTodayShimeTime_HH.value + ":" + document.frmNyuryoku.selTodayShimeTime_NN.value;
	var apvcrKirikaeTime =document.frmNyuryoku.hidKirikaeTime.value;

	frmNyuryoku.hidShimeTime.value=apvcrShimeTime	
	frmNyuryoku.hidTodayShimeTime.value=apvcrTodayShimeTime	

	//当日納品可か？
	if (document.frmNyuryoku.selTodayShimeTime_HH.disabled==false){ 
		
		<%'締時間必須ﾁｪｯｸ%>
		if((apvcrShimeTime==':')&&(apvcrTodayShimeTime==':')){
			alert("どちらか締時間を設定してください");frmNyuryoku.selShimeTime_HH.focus();return false;
		}

		<%'通常締時間妥当ﾁｪｯｸ%>
		if(apvcrShimeTime!=':'){
			if(document.frmNyuryoku.selShimeTime_HH.value==''||document.frmNyuryoku.selShimeTime_NN.value==''){
				alert("正しい締時間を設定してください");frmNyuryoku.selShimeTime_HH.focus();return false;
			}
		}
		
		<%'当日締時間妥当ﾁｪｯｸ%>
		if(apvcrTodayShimeTime!=':'){
			if(document.frmNyuryoku.selTodayShimeTime_HH.value==''||document.frmNyuryoku.selTodayShimeTime_NN.value==''){
				alert("正しい締時間を設定してください");frmNyuryoku.selTodayShimeTime_HH.focus();return false;
			}
		}

		if((apvcrShimeTime!=':')&&(apvcrTodayShimeTime!=':')){
			if (apvcrKirikaeTime >= apvcrShimeTime){	//日をまたぐとき
				if ((apvcrKirikaeTime < apvcrTodayShimeTime && apvcrTodayShimeTime < "24:00")||
					("00:00" <= apvcrTodayShimeTime && apvcrTodayShimeTime < apvcrShimeTime)){
					return true;
				}else{
					alert("当日締時間は、通常締時間より早い時間を設定してください");return false;
				}
			}else{ 
				if (apvcrKirikaeTime < apvcrTodayShimeTime && apvcrTodayShimeTime < apvcrShimeTime){
					return true;
				}else{
					alert("当日締時間は、通常締時間より早い時間を設定してください");return false;
				}
			}	
		}
	}
	return true;
}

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
	Dim agstrShimeTime			'通常発注締時間
	Dim agstrTodayShimeTime		'当日発注締時間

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

	Dim apdisabled(0,1)

	Dim agintTodayUpdFlg		'当日分更新ﾌﾗｸﾞ
	Dim agstrKirikaeTime		'発注日切替時間

	Const agSHORI_ADD = 0		'登録モード時
	Const agSHORI_UPD = 1		'更新モード時
	
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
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
	agstrTenpoNm	= Request("hidTenpoNm")				'店舗
	aglngCenter		= Request("selCenterList")			'配送ｾﾝﾀｰCD
	agstrCenterNm	= cfSetSpace(Request("hidCenterNm"))	'配送ｾﾝﾀｰ	
	aglngPattern	= cfSetZero(Request("selPatternList"))	'配送ﾊﾟﾀｰﾝCD
	agstrPatternNm	= cfSetSpace(Request("hidPatternNm"))	'配送ﾊﾟﾀｰﾝ
	agstrHacchu		= Request("hidHacchu")					'発注日
	agstrShimeTime		= Request("hidShimeTime")			'通常発注締時間
	agstrTodayShimeTime	= Request("hidTodayShimeTime")		'当日発注締時間

	'本部起動【3:本部 4:店舗】
	agintKidouFlg=Session("wk_ComType")
	if cstr(agintKidouFlg) = "4" then
		agintTenpo   = session("wk_BrcCD")	'店舗CD
	End If	
	'ボタンの制御
	If agintPhase=agSHORI_UPD Then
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
	else
		'当日分更新可能チェック
		if afGetTodayChk() = false then exit sub
	End If

	'発注切替時間取得
	if afGetControlM() = false then exit sub
%>
	<center>
		<body OnLoad="if(<%=agintPhase%>==<%=agSHORI_ADD%>){if(<%=cstr(agintKidouFlg)%>=='3'){csChgSecondListValue(
				  frmNyuryoku.selPatternList,frmNyuryoku.selCenterList.selectedIndex,<%=aglngPattern%>,false,false,valPattern,txtPattern,cntPattern);}afGetYoubi_Hacchu()};" >
			<form action="up_shime.asp" method="post" name="frmNyuryoku" target="_self" onsubmit="return false">
			<%'明細画面からの引継情報%>
			<input type="hidden" name="hidPhase" value="0">									<%'更新フェイズ%>
			<input type="hidden" name="hidUpdPhase" value="1">								<%'明細行の状態フェイズ%>
			<input type="hidden" name="hidPhase_Tuika" value="0">							<%'追加フェイズ%>
			<input type="hidden" name="hidUpFlg" value="1">
			<input type="hidden" name="hidHyoujikensu" value="<%=agintHyoujiKensu%>">		<%'明細部表示件数%>
			<input type="hidden" name="hidTaishoFrom" value="<%=agstrFrom%>">				<%'引継対象期間From%>
			<input type="hidden" name="hidTaishoTo" value="<%=agstrTo%>">					<%'引継対象期間To%>
			<input type="hidden" name="hidKensakuHoukou" value="<%=aglngKensakuHoukou%>">	<%'検索方向%>
			<input type="hidden" name="hidKirikaeTime" value="<% = agstrKirikaeTime %>">
			<input type="hidden" name="hidTodayUpdFlg" value="<% = agintTodayUpdFlg %>">
			<INPUT type="hidden" name="hidHacchu"  value="<% = agstrHacchu%>">
			<INPUT type="hidden" name="hidTIKUcd" value="<% = agintTiku %>">
			<input type="hidden" name="hidCenterList" value="<%=aglngCenter%>">			
			<INPUT type="hidden" name="hidPatternList" value="<% = aglngPattern %>">
			<INPUT type="hidden" name="hidTenpocd" value="<% = agintTenpo %>">
			<INPUT type="hidden" name="hidShimeTime"  value="<% = agstrShimeTime%>">
			<INPUT type="hidden" name="hidTodayShimeTime"  value="<% = agstrTodayShimeTime%>">
			<input type="hidden" name="hidNow" value="<%=format(now,"yyyy/mm/dd")%>">	<%'検索方向%>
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
					<%'発注日%> 
					<tr>
						<%If agintPhase=agSHORI_ADD	Then'登録時%>
							<%call asEditHTML_DefaultHacchu %>
						<%Else	'更新時
						
							Dim apstrHiduke_Y		'日付(年)		 
							Dim	apstrHiduke_M		'日付(月) 
							Dim	apstrHiduke_D		'日付(日) 
						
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
						<td width="5%" nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
							<font color="white">発注日</font>
						</td>
						<td NOWRAP WIDTH="80%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrHacchu%>&nbsp;<%=afGet_WeekDay(agstrHacchu)%></td>
						<%End If%>
					</tr>
					<%'通常%> 
					<tr>
						<%call asEditHTML_ShimeTime(0) %>
					</tr>
					<%'当日%> 
					<tr>
						<%call asEditHTML_ShimeTime(1) %>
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
Sub asEditHTML_ShimeTime(apintTodayFlg)
'************************************************************************
'*  関数名　　: Sub asEditHTML_ShimeTime() 
'*  版数　　　: 001
'*  機能概要　: 入力部の発注締時間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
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
			if Cint(agintTodayUpdFlg) = 0 then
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
	<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
	<font color="white"><%=apstrTitleNm%></font>
	</td>
		<td noWrap width="5%" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select name="<%=apstrFieldNm_HH%>" <%=apstrDisabled%>>
					<option value></option>
			<% for apintCnt = 0 to 23
				if not(apintCnt = 5 or apintCnt = 6) then%>
				<% if right("00" & apintCnt,2) = cstr(apstrDefaultHH) then %>
					<option value="<%=apstrDefaultHH%>" selected><%=apstrDefaultHH%></option>
				<% else %>
					<option value="<%=RIGHT("00" & apintCnt,2)%>"><%=RIGHT("00" & apintCnt,2)%></option>
				<% end if 
				end if%>
			<% next %>
			</select>：<select name="<%=apstrFieldNm_NN%>" style="WIDTH: 40px" <%=apstrDisabled%>>
					<option value></option>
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

<%function afSetShimeTime(apintNohinbi)
'************************************************************************
'*  関数名　　: function afSetShimeTime() 
'*  版数　　　: 001
'*  機能概要　: 曜日をセットする
'*  引数　　　: apintNohinbi
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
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
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL

	afGetControlM = false
	
	'M_企業選択からデータ取得
	apstrSQL = "SELECT 発注日切替時間 FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
		   
    select case cfGetSearchData(apstrSQL,agstrKirikaeTime,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asMessageHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit function
    end select
	
	afGetControlM = true
	
End function
%>

<%
function afGetTodayChk()
'************************************************************************
'*  関数名　　: function afGetTodayChk() 
'*  版数　　　: 001
'*  機能概要　: 当日納品日存在チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apintCnt	'検索件数
	Dim apstrSQL
	Dim apTbl()
	Dim xYobi
	Dim xWhere
	
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
'On Error Resume Next
	
	afGetTodayChk = false
	
	'配送ﾊﾟﾀｰﾝが全配送の時は、当日納品はできない
	if aglngPattern="99999" Then 
		agintTodayUpdFlg = "0" 
		afGetTodayChk=true
		Exit function
	end if	
	
	xYobi=WeekDay(agstrHacchu)
	
	'条件設定
	If agintTenpo<>"0" And agintTiku="0" Then		'店舗
		xWhere =" AND ((地区CD=0 AND 店舗CD=" & agintTenpo & ")" & _
				"  OR  (地区CD=(Select 地区CD from M_店舗" & _
				"                Where 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & agintTenpo & ") AND 店舗CD=0)" & _
				"  OR  (地区CD=0 AND 店舗CD=0))"
	Elseif agintTenpo="0" And agintTiku<>"0" Then	'地区
		xWhere =" AND ((地区CD=" & agintTiku & " AND 店舗CD=0) OR (地区CD=0 AND 店舗CD=0))"
	Elseif agintTenpo="0" And agintTiku="0" Then	'基本
		xWhere =" AND 地区CD=0 AND 店舗CD=0"
	End If
	
	apstrSQL = " SELECT 当日納品区分,納品日" & xYobi & " FROM M_配送ﾊﾟﾀｰﾝ設定"
	apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
	apstrSQL = apstrSQL & "   AND 配送部門CD=" & aglngCenter
	apstrSQL = apstrSQL & "   AND 配送ﾊﾟﾀｰﾝCD=" & aglngPattern & xWhere
	apstrSQL = apstrSQL & " ORDER BY 店舗CD desc,地区CD desc,当日納品区分 desc"
 
 	select case cfMkArraySearchData(apstrSQL,apintCnt,apTbl,True)
	case SQL_SUCCESS
		if Cstr(apTbl(0,0))="1" And Cstr(WeekDay(agstrHacchu)) = Cstr(apTbl(1,0)) Then
			agintTodayUpdFlg = "1"
		Else
			agintTodayUpdFlg = "0"
		End if	
	case SQL_DATA_NONE
		agintTodayUpdFlg = "0"
'		call asMessageHTML(SQL_DATA_NONE)
'		exit function
	case SQL_NG
		call asMessageHTML(SQL_NG)
		exit function
	end select

	afGetTodayChk=true

end  function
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
		call asMessageHTML(SQL_DATA_NONE)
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
		call asMessageHTML(SQL_DATA_NONE)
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
		call asMessageHTML(SQL_DATA_NONE)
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
		call asMessageHTML(SQL_DATA_NONE)
		exit function
	case SQL_SUCCESS
	end select

	afGetTiku = true

End function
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
			<td NOWRAP HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;</td>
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
			<td NOWRAP HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>"><%=agstrHacchu%>&nbsp;<%=afGet_WeekDay(agstrHacchu)%></td>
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
		case SQL_DATA_NONE
			apstrMsg = "検索データがありませんでした"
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
