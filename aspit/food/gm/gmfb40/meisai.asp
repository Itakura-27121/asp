<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面の作成
'*  備考　　　　　:
'*  更新履歴　　　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'*  更新履歴　    : 2008/10/07 Ver 8.10.7 ICｶｰﾄﾞ対応　　  by:北原
'************************************************************************
%>
<%
'共通変数
	dim agintPhase			'ﾌｪｰｽﾞ
	dim agblnResultFlg		'検索結果
	dim aglngUriKbnCnt		'売上区分M検索結果カウント
	dim agstrUriKbnData()	'売上区分M検索結果格納配列
    Dim agStrDataTbl()		'データ保存配列
    Dim agDataTbl()			'データ保存配列
    Dim agPosFlg
	Dim agOriCnt

	Dim agTicketMData()		'売上チケットマスタデータ
	Dim aglngTotalData		'検索データ総数
	
'ﾌｨｰﾙﾄﾞ変数
	Dim aglngKigyoCd		'企業CD
	Dim aglngTenpoCd		'店舗CD
	Dim aglngTenpoNm		'店舗名
	Dim	aglngUriCd			'売上区分CD
	Dim	aglngUriKbn			'売上区分
	Dim agstrKbn(1,5)
	Dim	agstrSihaNm			'支払項目名
	Dim	agstrPosKbn			'POS区分

	'メイン
	call asMain
	
sub asMain()

	'ﾌｨｰﾙﾄﾞ項目取得
	aglngKigyoCd = Session("WK_ComCD")
	aglngTenpoCd = Request("hidTenpoCd")		'店舗CD
	aglngTenpoNm = Request("hidTenpoNm")		'店舗名
	agintPhase = Request("hidPhase")			'フェーズ設定
	agPosFlg=1	
	'セッションチェック
	if not cfSessionChk then exit sub

	agstrKbn(0,0)=1
	agstrKbn(1,0)="ｸﾚｼﾞｯﾄ"
	agstrKbn(0,1)=2
	agstrKbn(1,1)="金券"
	agstrKbn(0,2)=3
	agstrKbn(1,2)="ｸｰﾎﾟﾝ(釣銭有)"
	agstrKbn(0,3)=4
	agstrKbn(1,3)="ｸｰﾎﾟﾝ(釣銭無)"
	agstrKbn(0,4)=5
	agstrKbn(1,4)="掛売"
	agstrKbn(0,5)=6
	agstrKbn(1,5)="その他"
	
	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 7
	'データ削除終了
		call asDelHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
sub asHTML_Headder()
'************************************************************************
'*  関数名　　: asHTML_Headder() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTMLﾍｯﾀﾞｰ部作成
'*  備考　　　:
'*  更新履歴　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'*  更新履歴　: 2008/10/07 Ver 8.10.7 ICｶｰﾄﾞ対応　　  by:北原
'************************************************************************
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet %>">
	</head>
<%
	call csChgSecondListValue
	call csGetCookie
	call csSetCookie
%>
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
//POS区分セット
function asSetCookie(apPosKbn)
{
	csSetCookie("DefaultPosKbn",apPosKbn);
}

//デフォルトPOS区分の取得
function asSetPosKbn()
{
	var apPosKbn = csGetCookie("DefaultPosKbn");
	if (apPosKbn==""){
		apPosKbn=0;
		}
		
	frmKakunin.selPosKbn.value=apPosKbn;
	frmKakunin.hidPosKbn.value=apPosKbn;
}

//売上区分での入力制御
function ajDisable(jIdx)
{
//	if(frmKakunin.selUriKbnList[jIdx].value=="6"){
//		frmKakunin.txtUriKbnNm[jIdx].disabled=false;
//	}else{
//		frmKakunin.txtUriKbnNm[jIdx].value="";
//		frmKakunin.txtUriKbnNm[jIdx].disabled=true;
//	}
}

//POS区分での入力制御
function ajPosCheck()
{
	var xIdx;
	
	xMeisyo = new Array
	
	xMeisyo[0]="現金";
	xMeisyo[1]="現金";
	xMeisyo[2]="掛売";
	xMeisyo[3]="ｸﾚｼﾞｯﾄ";

	switch (frmKakunin.hidPosKbn.value){
	case "0" : 
		for(xIdx=0;xIdx<22;xIdx++){
			if (xIdx==0||xIdx==21){
				frmKakunin.selUriKbnList[xIdx].value="NOSELECT";
				frmKakunin.selTicketList[xIdx].value="NOSELECT";
				frmKakunin.selUriKbnList[xIdx].disabled=true;
				frmKakunin.selTicketList[xIdx].disabled=true;
				frmKakunin.txtUriKbnNm[xIdx].disabled=true;
				frmKakunin.txtJyuni[xIdx].disabled=true;
				idUriCd[xIdx].innerText="使用不可";
			}else if (xIdx==1||xIdx==2||xIdx==3){
				frmKakunin.selUriKbnList[xIdx].value="NOSELECT";
				frmKakunin.selTicketList[xIdx].value="NOSELECT";
				frmKakunin.selUriKbnList[xIdx].disabled=true;
				frmKakunin.selTicketList[xIdx].disabled=true;
				frmKakunin.txtUriKbnNm[xIdx].disabled=true;
				frmKakunin.txtJyuni[xIdx].disabled=true;
				idUriCd[xIdx].innerText=xMeisyo[xIdx];
			}else{
				frmKakunin.selUriKbnList[xIdx].disabled=false;
				frmKakunin.selTicketList[xIdx].disabled=false;
				frmKakunin.txtUriKbnNm[xIdx].disabled=false;
				frmKakunin.txtJyuni[xIdx].disabled=false;
				idUriCd[xIdx].innerText=frmKakunin.hidUriCd[xIdx].value;
			}
		}	
        break;
   	case "1" :
		for(xIdx=0;xIdx<22;xIdx++){
			if (xIdx==0){
				frmKakunin.selUriKbnList[xIdx].value="NOSELECT";
				frmKakunin.selTicketList[xIdx].value="NOSELECT";
				frmKakunin.selUriKbnList[xIdx].disabled=true;
				frmKakunin.selTicketList[xIdx].disabled=true;
				frmKakunin.txtUriKbnNm[xIdx].disabled=true;
				frmKakunin.txtJyuni[xIdx].disabled=true;
				idUriCd[xIdx].innerText="使用不可";
			}else{
				frmKakunin.selUriKbnList[xIdx].disabled=false;
				frmKakunin.selTicketList[xIdx].disabled=false;
				frmKakunin.txtUriKbnNm[xIdx].disabled=false;
				frmKakunin.txtJyuni[xIdx].disabled=false;
				idUriCd[xIdx].innerText=frmKakunin.hidUriCd[xIdx].value;
			}
		}
		break;    
	case "2" :
	    for(xIdx=0;xIdx<22;xIdx++){
            if (xIdx==0){
				frmKakunin.selUriKbnList[xIdx].value="NOSELECT";
				frmKakunin.selTicketList[xIdx].value="NOSELECT";
				frmKakunin.selUriKbnList[xIdx].disabled=true;
				frmKakunin.selTicketList[xIdx].disabled=true;
				frmKakunin.txtUriKbnNm[xIdx].disabled=true;
				frmKakunin.txtJyuni[xIdx].disabled=true;
				idUriCd[xIdx].innerText=xMeisyo[xIdx];	
			}else{
				frmKakunin.selUriKbnList[xIdx].disabled=false;
				frmKakunin.selTicketList[xIdx].disabled=false;
				frmKakunin.txtUriKbnNm[xIdx].disabled=false;
				frmKakunin.txtJyuni[xIdx].disabled=false;
				idUriCd[xIdx].innerText=frmKakunin.hidUriCd[xIdx].value;
		    }
		}
	    break;
	}	
}

//コンボボックスのReset
function ajComboReset()
{
	var xIdx;
	
	for(xIdx=0;xIdx<22;xIdx++){
		csChgSecondListValue(frmKakunin.selTicketList[xIdx],frmKakunin.selUriKbnList[xIdx].selectedIndex,frmKakunin.hidTicketCd[xIdx].value,true,true,apintTicCD,apstrTicNm,apintTicCnt);
		ajDisable(xIdx);
	}
}

//InputCheck
function afInputCheck()
{
	var xIdx;
	for(xIdx=0;xIdx<22;xIdx++){
		if (afChkStrBlk(frmKakunin.txtUriKbnNm[xIdx],'売上区分名称',20,false,false,false,false)==false){return false};	//売上区分名称チェック
		if (afChkStrBlk(frmKakunin.txtJyuni[xIdx],'優先順位',2,false,true,true,true)==false){return false};		//優先順位チェック
   		if (frmKakunin.hidPosKbn.value=="2"){							
			if ((frmKakunin.selUriKbnList[xIdx].value!="NOSELECT")&&(frmKakunin.selUriKbnList[xIdx].value!="6")){
				alert("券売機の場合、売上区分は｢その他｣のみ設定可能です。");
				frmKakunin.selUriKbnList[xIdx].focus();
				return false;
			}																	            //券売機のとき売上区分チェック
		}
    }
	return true;
}

//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen,apblnStr)
{

	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
	}
	if (apblnStr==true && apCtlNm.value!=""){
		if (cfChgStrToNum(apCtlNm.value)==null){alert("正しい数値を入力してください");apCtlNm.focus();return false;}
	}
}

<% call csFuncChkSQL	 %>
<% call csFuncIsBlank	 %>
<% call csFuncChkLength  %>
<% call csFuncToHankaku  %>
<% call csFuncChkZenkaku %>

var popHelp;
function ajPop()
{
	asWindowChk();
	
	var url
	var option
	url = 'pop.asp'

	option = 'width=680,height=180,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	popHelp = window.open(url,'Help',option)

}

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (popHelp==null){
		return true;	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();}
}

	//-->
	</script>
<%
end sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'*  更新履歴　: 2008/10/07 Ver 8.10.7 ICｶｰﾄﾞ対応　　  by:北原
'************************************************************************
Dim xTemp
Dim xIdx
Dim xPosData()

on error resume next
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	ReDim agStrDataTbl(4,21)
	
	xStr = "SELECT 売上区分CD,売上区分,支払項目名,POS区分,ﾁｹｯﾄCD,"
	xStr = xStr & " CASE WHEN 優先順位=99 THEN null ELSE 優先順位 END"
	xStr = xStr & " FROM M_売上区分"
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
	
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl,false)
	case SQL_SUCCESS

		for xIdx=0 to ubound(agDataTbl,2)
			agStrDataTbl(0,cint(agDataTbl(0,xIdx)))=agDataTbl(1,xIdx)	'売上区分
			agStrDataTbl(1,cint(agDataTbl(0,xIdx)))=agDataTbl(2,xIdx)	'支払項目名
			agStrDataTbl(2,cint(agDataTbl(0,xIdx)))=agDataTbl(3,xIdx)	'POS区分
			agStrDataTbl(3,cint(agDataTbl(0,xIdx)))=agDataTbl(4,xIdx)	'ﾁｹｯﾄCD
			agStrDataTbl(4,cint(agDataTbl(0,xIdx)))=agDataTbl(5,xIdx)	'優先順位
			agstrPosKbn=agStrDataTbl(2,cint(agDataTbl(0,xIdx)))
		next
	
		xStr = "SELECT POS区分 FROM M_売上区分"
		xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
		xStr = xStr & " GROUP BY POS区分"
		
		call cfMkArraySearchData(xStr,xTemp,xPosData,false)
		
		if xTemp <> 1 then
			call asDisplayMsg(2)
			exit sub
		end if
		
	case SQL_DATA_NONE
		agPosFlg=0
	case SQL_NG'エラー
	    call csOutputLogTxt(Err.Number,"asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfb40")
	    call asDisplayMsg(99)
	    exit sub
	end select
	
	call cfCloseDatabase
	
	call afSelect_TicketM
	call asMeisaiHTML

end sub
%>


<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'*  更新履歴　: 2008/10/07 Ver 8.10.7 ICｶｰﾄﾞ対応　　  by:北原
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	
on error resume next

	call cfChgStrToNum
	call asHTML_Headder
%>
	<body onload="if(<%=agPosFlg%>==0){asSetPosKbn();}ajPosCheck();ajComboReset();" onunload="asWindowChk();">
		<center>
		<form action="meisai.asp" method="post" name="frmKakunin" target="_self" onsubmit="return false">
			<table WIDTH="620px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="15%" height="20px" bgcolor="<%=MASTER_TABLE_TITLE %>"><font color="white">店舗名</font></td>
						<td noWrap width="47%" height="20px" bgcolor="<%=MASTER_TABLE_FIELD %>">&nbsp;<label><%=aglngTenpoNm%></label>
					<td width="10%" height="20px" bgcolor="<%=MASTER_TABLE_TITLE %>"><font color="white">POS</font></td>
					<td nowrap bgcolor="<%=MASTER_TABLE_FIELD %>">
						<select size="1" name="selPosKbn" style="HEIGHT:22px;WIDTH:100%" 
						        onchange="frmKakunin.hidPosKbn.value=frmKakunin.selPosKbn.value;ajPosCheck();
						                  asSetCookie(frmKakunin.selPosKbn.value);">
							<%
							Dim apstrSelected(1,2) '配列削除
							apstrSelected(0,agstrPosKbn)="selected"
							apstrSelected(1,agstrPosKbn)=""
							%>
							<option value="0" <%=apstrSelected(0,0)%>>TEC</option>
							<option value="1" <%=apstrSelected(0,1)%>>NEC</option>
							<option value="2" <%=apstrSelected(0,2)%>>券売機</option>
						</select>
					<td noWrap ALIGN="Center" width="10%" height="20px" bgcolor="<%=MASTER_TABLE_FIELD%>">
						<font color="red"><a href='javascript:ajPop();'>注意事項</a></font>
					</td>
					<input type="hidden" name="hidPosKbn" value="<%=agstrPosKbn%>"></td></td>
			</table>
			<table WIDTH="620px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%=MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="15%" height="20px" bgcolor="<%=MASTER_TABLE_TITLE %>"><font color="white">売上区分コード</font></td>
					<td width="19%" height="20px" bgcolor="<%=MASTER_TABLE_TITLE %>"><font color="white">売上区分</font></td>
					<td width="28%" height="20px" bgcolor="<%=MASTER_TABLE_TITLE %>"><font color="white">売上区分名称</font></td>
					<td width="28%" height="20px" bgcolor="<%=MASTER_TABLE_TITLE %>"><font color="white">チケット名称</font></td>
					<td width="10%" height="20px" bgcolor="<%=MASTER_TABLE_TITLE %>"><font color="white">優先順位</font></td>
					<% agOriCnt = 0
						for agOriCnt=0 to 21
							call asFieldHTML 
						next	
					%>
			</table>
			<p>
			<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
			<tr>
				<td>
					<input type="button" value="更新" name="txt" style="HEIGHT:25px;WIDTH:110px"
					 onclick="if(afInputCheck()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
				<td>
					<input type="button" value="入力リセット" style="HEIGHT:25px;WIDTH:110px" id="reset1" name="reset1"
					       onclick="reset();frmKakunin.hidPosKbn.value=frmKakunin.selPosKbn.value;ajPosCheck();ajComboReset();">
				<td>
					<input type="button" value="削除" style="HEIGHT:25px;WIDTH:110px" onclick="frmKakunin.hidPhase.value=7;frmKakunin.submit();" id="button2" name="button2" <%=apstrEnable%>></td>
			</table>
			<input type="hidden" name="hidTenpoCd" value="<%=aglngTenpoCd%>">
			<input type="hidden" name="hidTenpoNm" value="<%=aglngTenpoNm%>">
			<input type="hidden" name="hidPhase"></td>
		</form></center>
	</body>
	</html>
		<%
End sub
%>

<%
Sub asFieldHTML()
'************************************************************************
'*  関数名　　: asFieldHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細部HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'*  更新履歴　: 2008/10/07 Ver 8.10.7 ICｶｰﾄﾞ対応　　  by:北原
'************************************************************************
	Dim apstrEnable
	
%>
	<tr height="20px">
<%'売上区分ｺｰﾄﾞ%>
		<td noWrap ALIGN="Right" bgcolor="<%=MASTER_TABLE_FIELD %>">&nbsp;<label id="idUriCd"><%=agOriCnt%></label>
		<input type="hidden" name="hidUriCd" value="<%=agOriCnt%>"></td>
<%'売上区分%>
		<td nowrap bgcolor="<%=MASTER_TABLE_FIELD %>">
			<select size="1" name="selUriKbnList" style="HEIGHT:20px;WIDTH:100%"
			onchange="csChgSecondListValue(frmKakunin.selTicketList[<%=agOriCnt%>],this.selectedIndex,null,true,true,apintTicCD,apstrTicNm,apintTicCnt);
					  ajDisable(<%=agOriCnt%>);frmKakunin.hidPhase.value=0;">
		<%
			call csMakeList(agstrKbn,0,1,agStrDataTbl(0,agOriCnt),true,5)
		%>
		</select></td>
<%	apstrEnable=""%>
		<td noWrap bgcolor="<%=MASTER_TABLE_FIELD %>">
			<input name="txtUriKbnNm" <%=apstrEnable%> style="HEIGHT:20px;WIDTH:100%" maxlength="20"
			       onfocus="this.select();" value="<%=agStrDataTbl(1,agOriCnt)%>"></td>
<%'チケット名称%>
		<td NOWRAP HEIGHT="20px" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<select size="1" id="HyoujiKensuList" name="selTicketList" style="WIDTH:100%" onchange="frmKakunin.hidPhase.value=0;">
				<option value="NOSELECT">選択なし</option>
			</select>
			<input type="hidden" name="hidTicketCd" value="<%=agStrDataTbl(3,agOriCnt)%>"></td>
<%'優先順位%>
		<td noWrap bgcolor="<%=MASTER_TABLE_FIELD %>">
			<input name="txtJyuni" <%=apstrEnable%> style="HEIGHT:20px;WIDTH:100%;text-align:right" maxlength="2"
			       onfocus="this.select();" value="<%=agStrDataTbl(4,agOriCnt)%>"></td>
	</tr>
<%
end sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/31 Ver 1.0.0 版数を001とする  by:元野
'*  更新履歴　: 2008/10/07 Ver 8.10.7 ICｶｰﾄﾞ対応　　  by:北原
'************************************************************************
dim xTemp
Dim apintRecCont	'更新レコード件数
Dim xUriKbnCD
Dim xUriKbn
Dim xUriKbnNm
Dim xTicketCD
Dim xJyuni
Dim xIdx
Dim xNmIdx
Dim xCnt

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	if afSelect_NebikiM()=false then exit sub
	
	objConn.BeginTrans'ﾄﾗﾝｻﾞｸｼｮﾝ
				
	xStr = "DELETE FROM M_売上区分 WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
	objconn.execute xStr,apintRecCont
	
	if err<>0 then'異常終了
		xErrFlg = 1
		objConn.RollbackTrans'ﾛｰﾙﾊﾞｯｸ
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit sub
	end if

	xUriKbnCD = Split(Request("hidUriCd"),",")
	xUriKbn = Split(Request("selUriKbnList"),",")
	xUriKbnNm = Split(Request("txtUriKbnNm"),",")
	xTicketCD = Split(Request("selTicketList"),",")
	xJyuni = Split(Request("txtJyuni"),",")
	
'	xNmIdx=0
	if Request("selPosKbn")="0" then
		xCnt=4
	else
	    xCnt=1
	end if
		
'	Response.Write ubound(xUriKbn)
	for xIdx=0 to ubound(xUriKbn)
	
		if trim(xUriKbn(xIdx))<>"NOSELECT" then
		
			xStr = "INSERT INTO M_売上区分 ("
			xStr = xStr & "企業CD," 
			xStr = xStr & "店舗CD," 
			xStr = xStr & "売上区分CD," 
			xStr = xStr & "売上区分," 
			xStr = xStr & "支払項目名," 
			xStr = xStr & "POS区分," 
			xStr = xStr & "ﾁｹｯﾄCD," 
			xStr = xStr & "優先順位," 
			xStr = xStr & "ﾕｰｻﾞID,更新日付"
			xStr = xStr & ") VALUES ("
			xStr = xStr & aglngKigyoCd & "," 
			xStr = xStr & aglngTenpoCd & ","
			xStr = xStr & trim(xUriKbnCD(xIdx))+xCnt & ","
			xStr = xStr & trim(xUriKbn(xIdx)) & ","
'∞∞∞∞∞ 05/02/03 名称入力可に伴い修正 Start ∞∞∞∞∞∞∞∞∞∞∞∞∞		
'			if trim(xUriKbn(xIdx))="6"then
'					xStr = xStr & "'" & trim(xUriKbnNm(xNmIdx)) & "',"
'					xNmIdx=xNmIdx+1
'			else
'				xStr = xStr & "'',"
'			end if
			xStr = xStr & "'" & trim(xUriKbnNm(xIdx)) & "',"
'∞∞∞∞∞ 05/02/03 名称入力可に伴い修正 End ∞∞∞∞∞∞∞∞∞∞∞∞∞∞		
			xStr = xStr & Request("selPosKbn") & ","
			if trim(xTicketCD(xIdx))="NOSELECT" then
				xStr = xStr & "0,"
			else	
				xStr = xStr & trim(xTicketCD(xIdx)) & ","
			end if			
			if trim(xJyuni(xIdx))="" then
				xStr = xStr & "'99',"
			else	
				xStr = xStr & "'" & trim(xJyuni(xIdx)) & "',"
			end if
			xStr = xStr & "'" & Session("LogonID") & "',"
			xStr = xStr & "'" & cfSetDatetime() & "')"

			objConn.EXECUTE xStr,apintRecCont
		
			if err<>0 then'異常終了
				objConn.RollbackTrans'ﾛｰﾙﾊﾞｯｸ
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call csOutputLogTxt(Err.Number,"asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfb40")
				call asDisplayMsg(99)
				exit sub
			else'正常終了
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if

		end if	
		
	Next
	
	objConn.CommitTrans'ｺﾐｯﾄ
	call asDisplayMsg(6)

	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Function afSelect_NebikiM()
'************************************************************************
'*  関数名　　: Function afSelect_NebikiM() 
'*  版数　　　: 002
'*  機能概要　: 値引区分マスタﾁｪｯｸ
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'************************************************************************

	Dim apNbkData()	'値引区分マスタ取得件数
	Dim apNbkTotal	'値引区分マスタ取得件数
	Dim apstrSql				

	afSelect_NebikiM = False

	apstrSql = " SELECT POS区分"
	apstrSql = apstrSql & " FROM M_値引区分"
	apstrSql = apstrSql & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
	apstrSql = apstrSql & " GROUP BY POS区分"

	'値引区分マスタデータの取得
	select case cfMkArraySearchData(apstrSql,apNbkTotal,apNbkData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
	case SQL_NG
	'Dbエラー時処理
	    call csOutputLogTxt(Err.Number,"afSelect_NebikiM(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfb40")
		call asDisplayMsg(99)
		exit Function
	case SQL_SUCCESS
		if cstr(apNbkData(0,0)) <> Request("selPosKbn") then
			call asDisplayMsg(5)
			exit Function
		end if
	end select
	
	afSelect_NebikiM = True

end Function
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'************************************************************************
	Dim apintRecCont	'更新レコード件数
	
on error resume next

	'売上区分マスタデータ存在チェック
	xStr = "SELECT 売上区分CD,売上区分,支払項目名,POS区分,ﾁｹｯﾄCD"
	xStr = xStr & " FROM M_売上区分"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd

	select case cfMkArraySearchData(xStr,xTemp,agDataTbl,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	    call asDisplayMsg(3)
	    exit sub
	case SQL_NG'エラー
	    call csOutputLogTxt(Err.Number,"asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfb40")
	    call asDisplayMsg(99)
	    exit sub
	end select
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	objConn.BeginTrans
	
	xStr ="DELETE from M_売上区分" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd
	objConn.execute xStr,apintRecCont
		
	if err<>0 then
	    call csOutputLogTxt(Err.Number,"asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfb40")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		objConn.RollbackTrans
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示				
		call asDisplayMsg(4)
		objConn.CommitTrans
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Function afSelect_TicketM()
'************************************************************************
'*  関数名　　: Function afSelect_TicketM() 
'*  版数　　　: 002
'*  機能概要　: Ticket名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'************************************************************************

	Dim aplngTicTotalData		'売上チケットマスタ取得件数
	Dim apstrSql				'ループカウンタ

	afSelect_TicketM = False

	'HTML文作成
	apstrSql = " SELECT "
	apstrSql = apstrSql & " CASE WHEN ﾁｹｯﾄ区分 = '0' THEN '2'"
	apstrSql = apstrSql & "      WHEN ﾁｹｯﾄ区分 = '1' THEN '4'"
	apstrSql = apstrSql & "      WHEN ﾁｹｯﾄ区分 = '2' THEN '3' ELSE ﾁｹｯﾄ区分 END as 相互ﾁｹｯﾄ区分,ﾁｹｯﾄCD,名称"
	apstrSql = apstrSql & " FROM M_売上ﾁｹｯﾄ"
	apstrSql = apstrSql & " WHERE ﾁｹｯﾄ区分<>3"
    apstrSql = apstrSql & " AND 企業CD = " & aglngKigyoCd
    apstrSql = apstrSql & " ORDER BY 1,ﾁｹｯﾄCD"

	'売上チケットマスタデータの取得
	agblnResultFlg = cfMkArraySearchData(apstrSql,aplngTicTotalData,agTicketMData,true)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
	case SQL_NG
	'Dbエラー時処理
	    call csOutputLogTxt(Err.Number,"afSelect_TicketM(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfb40")
		call asDisplayMsg(99)
		exit Function
	case SQL_SUCCESS
	end select
	
	cgstrSecondValueNm = "apintTicCD"		'売上チケットリストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "apstrTicNm"		'売上チケットリストボックスTEXT  JAVA格納配列名
	cgstrSecondCountNm = "apintTicCnt"		'売上チケットリスト親毎カウント  JAVA格納配列名
	'GLOBAL変数にセットする
	Call csMoveArray(agstrKbn,cgintFirst)
	Call csMoveArray(agTicketMData,cgintSecond)
	Call csMakeSecondArray(agblnResultFlg,Ubound(agstrKbn,2)+1,0,0,1,2)
	
	afSelect_TicketM = True

end Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/01/26 Ver 1.0.0 版数を001とする  by:元野
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "売上区分マスタが登録されていません"
	case 2
		apstrMsg = "2種類のPOS区分が設定されています"
	case 3
		apstrMsg = "企業コード「" & aglngKigyoCd & "」と店舗コード「" & aglngTenpoCd & "」は、他のユーザにより<br>	データが削除されています"
	case 4
		apstrMsg = "削除が終了しました"
	case 5
		apstrMsg = "値引区分マスタのPOS区分と一致しません"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
<%
	if apintMsgCd=7 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidTenCd" value="<%=aglngTenpoCd %>">
					<input type="hidden" name="hidTenpoNm" value="<%=agstrTenpoNm %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form>
<%
	end if
%>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
