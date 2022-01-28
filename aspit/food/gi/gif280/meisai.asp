<%@ Language=VBScript %>
<% Option Explicit %>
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
'*  機能概要　　　: DL項目画面表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/12/11 Rev 7.12.11 新規作成 by 田村
'*  更新履歴　　　: 2011/08/21 Rev 11.8.21 未来日チェックを無効化  by 山村
'*                : Rev 22.1.25 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）・No1 by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

<% call csFuncIsBlank%>
<% call csFuncChkLength%>

//検索条件チェック
function afKensakuJokenChk(){
	var xDate_E
	<% if cint(request("hidTukihiKbn"))=0 then	%>
	//日付妥当性ﾁｪｯｸ
		if (csChkDate(frmMeisai.hidSelYear_S.value,frmMeisai.hidSelMonth_S.value,frmMeisai.hidSelDay_S.value)==false){
			return false;
		}
		if (csChkDate(frmMeisai.hidSelYear_E.value,frmMeisai.hidSelMonth_E.value,frmMeisai.hidSelDay_E.value)==false){
			return false;
		}
		//未来日付ﾁｪｯｸ
		xDate_E = frmMeisai.hidSelYear_E.value + '/' + frmMeisai.hidSelMonth_E.value + '/' + frmMeisai.hidSelDay_E.value;
	//	if (frmMeisai.hidDate.value<xDate_E){
	//		alert("未来データの入力できません");
	//		return false;
	//	}
		//開始日<=終了日ﾁｪｯｸ
		<% csDatecompare "frmMeisai.hidSelYear_S","frmMeisai.hidSelMonth_S","frmMeisai.hidSelDay_S","frmMeisai.hidSelYear_E","frmMeisai.hidSelMonth_E","frmMeisai.hidSelDay_E" %>
	<% else	%>
		var xDate_S
		var xDate_E
	
			xDate_E = frmMeisai.hidSelYear_E.value + '/' + frmMeisai.hidSelMonth_E.value;
			xDate_S = frmMeisai.hidSelYear_S.value + '/' + frmMeisai.hidSelMonth_S.value;
			if(xDate_S>xDate_E){
				alert("日付の範囲指定が誤っています");
				return false;
			}
	<% end if	%>

	//郵便番号
	if (parent.fraSearch.frmSearch.txtYubinTail.value!=''){
		if (parent.fraSearch.frmSearch.txtYubinHead.value==''){
			alert("郵便番号を入力してください")
			parent.fraSearch.frmSearch.txtYubinHead.focus();
			return false;
		}
	}

	<% if cint(request("hidPhase"))=1 then	%>
		if (frmMeisai.chkPatternToroku.checked==true){
			if (csFuncIsBlank(frmMeisai.txtDLPatternNm,'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ名')==false){return false;}	//ﾌﾞﾗﾝｸﾁｪｯｸ
			if (csFuncChkLength(frmMeisai.txtDLPatternNm,50)==false){return false;}					//文字数制限
		}
	<% end if	%>
	if (csFuncIsBlank(frmMeisai.txtDLFileNm,'ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ名')==false){return false;}
	if (csFuncChkLength(frmMeisai.txtDLFileNm,50)==false){return false;}

	return true;
}

//検索条件ﾃﾞｰﾀｾｯﾄ（search.aspより)
function afSearchDataSet(){
	var apSelKigyo=""
	var xjIdx=""
	var apSelGyotai=""
	var apSelTiku=""
	var apSelTenpo=""
	var apSelKenmei=""
	
	//対象期間
	//開始、終了年
	for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selYear_S.length;xjIdx++){
		if (parent.fraSearch.frmSearch.selYear_S[xjIdx].selected==true){
			frmMeisai.hidSelYear_S.value=parent.fraSearch.frmSearch.selYear_S[xjIdx].value
			break;
		}
		
	}
	for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selYear_E.length;xjIdx++){
		if (parent.fraSearch.frmSearch.selYear_E[xjIdx].selected==true){
			frmMeisai.hidSelYear_E.value=parent.fraSearch.frmSearch.selYear_E[xjIdx].value
			break;
		}
	}
	//開始、終了月
	for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selMonth_S.length;xjIdx++){
		if (parent.fraSearch.frmSearch.selMonth_S[xjIdx].selected==true){
			frmMeisai.hidSelMonth_S.value=parent.fraSearch.frmSearch.selMonth_S[xjIdx].value
			break;
		}
	}
	for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selMonth_E.length;xjIdx++){
		if (parent.fraSearch.frmSearch.selMonth_E[xjIdx].selected==true){
			frmMeisai.hidSelMonth_E.value=parent.fraSearch.frmSearch.selMonth_E[xjIdx].value
			break;
		}
	}
	//開始、終了日
	<% if cint(request("hidTukihiKbn"))=0 then	%>
		for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selDay_S.length;xjIdx++){
			if (parent.fraSearch.frmSearch.selDay_S[xjIdx].selected==true){
				frmMeisai.hidSelDay_S.value=parent.fraSearch.frmSearch.selDay_S[xjIdx].value
				break;
			}
		}
		for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selDay_E.length;xjIdx++){
			if (parent.fraSearch.frmSearch.selDay_E[xjIdx].selected==true){
				frmMeisai.hidSelDay_E.value=parent.fraSearch.frmSearch.selDay_E[xjIdx].value
				break;
			}
		}
	<% end if	%>
	//郵便番号
	frmMeisai.hidYubinHead.value=parent.fraSearch.frmSearch.txtYubinHead.value
	frmMeisai.hidYubinTail.value=parent.fraSearch.frmSearch.txtYubinTail.value
	
	//市区町村
	frmMeisai.hidSikutyouson.value=parent.fraSearch.frmSearch.txtSikutyouson.value
	
	//町域
	frmMeisai.hidTyouiki.value=parent.fraSearch.frmSearch.txtTyouiki.value

	//都道府県
	if (parent.fraSearch.frmSearch.selKenmei.value!=undefined){
		if (parent.fraSearch.frmSearch.selKenmei.length!=1){
			for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selKenmei.length;xjIdx++){
				if (parent.fraSearch.frmSearch.selKenmei[xjIdx].selected==true){
					apSelKenmei = apSelKenmei + ',' + parent.fraSearch.frmSearch.selKenmei[xjIdx].value
				}
			}
			frmMeisai.hidSelKenmei.value=apSelKenmei.substr(1)
		}else{
			if (parent.fraSearch.frmSearch.selKenmei.selected==true){
				frmMeisai.hidSelKenmei.value=parent.fraSearch.frmSearch.selKenmei.value
			}
		}	
	}

	//企業
	<% if cint(Session("wk_ComType"))<>4 then	%>
		<% select case Session("PROCID")	%>
			<% case "GIF281","GIF282"	%>
				if (parent.fraSearch.frmSearch.selKigyo.value!=undefined){
					if (parent.fraSearch.frmSearch.selKigyo.length!=1){
						for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selKigyo.length;xjIdx++){
							if (parent.fraSearch.frmSearch.selKigyo[xjIdx].selected==true){
								apSelKigyo = apSelKigyo + ',' + parent.fraSearch.frmSearch.selKigyo[xjIdx].value
							}
						}			
						frmMeisai.hidSelKigyo.value=apSelKigyo=apSelKigyo.substr(1)
					}else{
						frmMeisai.hidSelKigyo.value=parent.fraSearch.frmSearch.selKigyo.value
					}
				}				
		<% end select	%>
	//業態
		if (parent.fraSearch.frmSearch.selGyotai.value!=undefined){
			if (parent.fraSearch.frmSearch.selGyotai.length!=1){
				for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selGyotai.length;xjIdx++){
					if (parent.fraSearch.frmSearch.selGyotai[xjIdx].selected==true){
						apSelGyotai = apSelGyotai + ',' + parent.fraSearch.frmSearch.selGyotai[xjIdx].value
					}
				}
				frmMeisai.hidSelGyotai.value=apSelGyotai.substr(1)
			}else{
				if (parent.fraSearch.frmSearch.selGyotai.selected==true){
					frmMeisai.hidSelGyotai.value=parent.fraSearch.frmSearch.selGyotai.value
				}
			}
		}
	//地区
		if (parent.fraSearch.frmSearch.selTiku.value!=undefined){
			if (parent.fraSearch.frmSearch.selTiku.length!=1){
				for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selTiku.length;xjIdx++){
					if (parent.fraSearch.frmSearch.selTiku[xjIdx].selected==true){
						apSelTiku = apSelTiku + ',' + parent.fraSearch.frmSearch.selTiku[xjIdx].value
					}
				}
				frmMeisai.hidSelTiku.value=apSelTiku.substr(1)
			}else{
				if (parent.fraSearch.frmSearch.selTiku.selected==true){
					frmMeisai.hidSelTiku.value=fraSearch.frmSearch.selTiku.value
				}
			}
		}
		
	//店舗
		if (parent.fraSearch.frmSearch.selTenpo.value!=undefined){
			if (parent.fraSearch.frmSearch.selTenpo.length!=1){
				for (xjIdx=0;xjIdx<parent.fraSearch.frmSearch.selTenpo.length;xjIdx++){
					if (parent.fraSearch.frmSearch.selTenpo[xjIdx].selected==true){
						apSelTenpo = apSelTenpo + ',' + parent.fraSearch.frmSearch.selTenpo[xjIdx].value
					}
				}
				frmMeisai.hidSelTenpo.value=apSelTenpo.substr(1)
			}else{
				if (parent.fraSearch.frmSearch.selTenpo.selected==true){
					frmMeisai.hidSelTenpo.value=parent.fraSearch.frmSearch.selTenpo.value
				}
			}	
		}		
	
	<% end if	%>
}



//日付妥当性ﾁｪｯｸ
function csChkDate(xYear,xMonth,xDay){

var xDate = new Date(xYear,xMonth - 1,xDay);
var chkMonth
	
	if (xYear==''){
		alert("日付の設定が誤っています");
		return false;
	}
	
	chkMonth = xDate.getMonth();
	if (xMonth - 1 != chkMonth){
		alert("日付の設定が誤っています");
		return false;
	}
}

//ﾀﾞｳﾝﾛｰﾄﾞﾎﾞﾀﾝ押下
function afbtnDLPush(){

	parent.fraCommand.ajWindowClose();
	<% if cint(request("hidPhase"))<>2 then	%>
		if (frmMeisai.chkPatternToroku.checked==true){
			frmMeisai.hidPatternToroku.value=1
		}else{
			frmMeisai.hidPatternToroku.value=0
		}
		frmMeisai.hidPhase.value=1
	<% else	%>
		frmMeisai.hidPhase.value=2
	<% end if	%>
	frmMeisai.action="download.asp";
	frmMeisai.target="StatusWin";
	parent.fraCommand.ajOpenWin();
	frmMeisai.btnDL.disabled=true;
	frmMeisai.submit();
	if (parent.fraList.frmlist!=undefined){
		parent.fraList.frmlist.action="../null.asp"
		parent.fraList.frmlist.target="fraList"
		parent.fraList.frmlist.submit();
	}
}


-->
</script>
<%

Dim aglngKigyoCd				'企業CD
Dim agstrSysDate				'ｼｽﾃﾑ日付(対象期間チェック用)
Dim agintComType				'(0:共通,1:管理者,2:業者,3:企業本部,4:店舗,5:SVR)
Dim agintDLTblID				'DLﾃｰﾌﾞﾙID
Dim xintKoumokuTotal			'DLﾃｰﾌﾞﾙ項目数
Dim xintKoumokusu()				'DLﾃｰﾌﾞﾙ項目配列(使用なし)
Dim agintPhase					'ﾌｪｰｽﾞ(0:表示項目数取得用 1:ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀより遷移 2:ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝより遷移)
Dim agintKoumokusu				'DL項目数
Dim agKoumokuRetuban			'DL項目列番
Dim agKoumokuRetubanTbl			'DL項目列番ﾃｰﾌﾞﾙ
Dim agKoumokuNm					'DL項目名称
Dim agKoumokuNmTbl				'DL項目名称ﾃｰﾌﾞﾙ
Dim agSyukeiKbnTbl				'DL項目集計区分(0:集計無 1:集計有)
Dim agintRiyoKbn				'利用区分(kensaku.aspより遷移)
Dim aglngDLKigyoCd				'DL企業CD
Dim agintTukihiKbn				'月日区分(kensaku.aspより遷移)
Dim agstrDLPatternNm			'ﾊﾟﾀｰﾝ名称(kensaku.aspより遷移)
Dim aglngDLPatternID			'ﾊﾟﾀｰﾝID(kensaku.aspより遷移)
Dim agGetPatternTotal			'DLﾊﾟﾀｰﾝ項目数
Dim agGetPatternData()			'DLﾊﾟﾀｰﾝ項目ﾃｰﾌﾞﾙ
Dim agintDLTenpoCd				'DL店舗CD
Dim agstrDispKomoku()			'項目配列(表示順取得用)
Dim agReqIdx					'選択有無
Dim apstrDLTblNm				'DLﾃｰﾌﾞﾙ名称

const CON_SUBKBN =2						'(GIS分析用)
const COL_SYUKEICOLOR = "#B9D3EE"		'集計ﾃﾞｰﾀの色

	call Main
	
Sub Main()
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xWkIdx
Dim xWkNo
Dim xWkKbn
Dim xTempAry()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")
	agintDLTblID = request("hidDLTblID")
	agintComType = Session("wk_ComType")
	agKoumokuRetuban = request("hidKoumokuRetuban")
	agKoumokuNm = request("hidKoumokuNm")
	agSyukeiKbnTbl = split(request("hidSyukeiKbn"),",")
	agReqIdx = Split(request("hidCheck"),",")
	agintRiyoKbn = request("hidRiyoKbn")
	aglngDLKigyoCd = request("hidDLKigyoCd")
	agintDLTenpoCd = request("hidDLTenpoCd")
	agintTukihiKbn = request("hidTukihiKbn")
	agintKoumokusu=request("hidDLKoumokusu")
	if request("txtDLFileNm")<>"" then
		apstrDLTblNm=request("txtDLFileNm")
	else
		apstrDLTblNm=request("hidDLTblNm")
	end if
	'システム日付取得(対象期間チェック用)
	agstrSysDate=cfSetDatetime	
	
	if request("hidPhase")<>"" then
		agintPhase=request("hidPhase")
	else
		agintPhase=0
	end if

	if cint(agintPhase)=1 then
		agstrDLPatternNm=request("txtDLPatternNm")
		aglngDLPatternID=request("hidDLPatternID")
	else
		agstrDLPatternNm=request("hidDLPatternNm")
		aglngDLPatternID=request("hidDLPatternID")
	end if


'メイン	
	select case agintPhase
		case 0
			'DLﾃｰﾌﾞﾙ項目数取得
			if not(afGetKoumokuSu()) then
				exit sub
			end if
			
			call asEditHtml
			
		case 1
			'ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ表示
			agKoumokuRetubanTbl=split(request("hidKoumokuRetuban"),",")
			agKoumokuNmTbl=split(request("hidKoumokuNm"),",")
			
			redim xTempAry(agintKoumokusu,2)
			redim agstrDispKomoku(agintKoumokusu,3)
			
			if request("hidCheck")<>"" then
			'項目設定時
				for xIdx=0 to agintKoumokusu
					xTempAry(xIdx,1)=xIdx
					xTempAry(xIdx,2)=Trim(agSyukeiKbnTbl(xIdx))
					if trim(agReqIdx(xIdx))="" then
						xTempAry(xIdx,0)=99
					else
						xTempAry(xIdx,0)=trim(agReqIdx(xIdx))
					end if
				next
				for xIdx=0 to agintKoumokusu
					for xIdx2=agintKoumokusu to 1 step -1
					'小さい順に並び替え
						if cint(xTempAry(xIdx2,0))<cint(xTempAry(xIdx2-1,0)) then
							xWkNo=xTempAry(xIdx2,0)
							xTempAry(xIdx2,0)=xTempAry(xIdx2-1,0)
							xTempAry(xIdx2-1,0)=xWkNo
							xWkIdx=xTempAry(xIdx2,1)
							xTempAry(xIdx2,1)=xTempAry(xIdx2-1,1)
							xTempAry(xIdx2-1,1)=xWkIdx
							xWkKbn=xTempAry(xIdx2,2)
							xTempAry(xIdx2,2)=xTempAry(xIdx2-1,2)
							xTempAry(xIdx2-1,2)=xWkKbn
						end if
					next
					agstrDispKomoku(xIdx,0)=agKoumokuNmTbl(xTempAry(xIdx,1))
					agstrDispKomoku(xIdx,1)=xTempAry(xIdx,0)
					agstrDispKomoku(xIdx,2)=xTempAry(xIdx,1)
					agstrDispKomoku(xIdx,3)=xTempAry(xIdx,2)
				next
			end if
			
			call asEditHtml
			
		case 2		'ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ表示
			
			if not(afGetPatternData()) then
				exit sub
			end if
			
			call asEditHtml
	
	end select	
end sub
%>
<%
function afGetKoumokuSu()
'************************************************************************
'*  関数名　　: afGetKoumokuSu() 
'*  版数　　　: 001
'*  機能概要　: ﾃｰﾌﾞﾙ項目数取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xIdx

	afGetKoumokuSu=false

	xStr = " select 項目列番,DL項目名,正式名称 from M_DL管理 "
	xStr = xStr & " left join M_ﾃｰﾌﾞﾙ管理 "
	xStr = xStr & " on M_DL管理.DLﾃｰﾌﾞﾙID=M_ﾃｰﾌﾞﾙ管理.DLﾃｰﾌﾞﾙID "
	xStr = xStr & " where M_DL管理.DLﾃｰﾌﾞﾙID = " & agintDLTblID
	xStr = xStr & " and M_DL管理.企業CD = " & aglngDLKigyoCd
	xStr = xStr & " and M_DL管理.利用区分 = " & agintRiyoKbn
	xStr = xStr & " order by 項目列番 "

	select case cfMkArraySearchData(xStr,xintKoumokuTotal,xintKoumokusu,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKoumokuSu(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asDisplayMsg(99,0)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(11,0)
		exit function
	end select
	
	agintKoumokusu = xintKoumokuTotal-1
	
	for xIdx=0 to agintKoumokusu
		if xIdx<>0 then
			agKoumokuRetuban=agKoumokuRetuban & "," & xintKoumokusu(0,xIdx)
			agKoumokuNm=agKoumokuNm & "," & xintKoumokusu(1,xIdx)
		else
			agKoumokuRetuban=xintKoumokusu(0,xIdx)
			agKoumokuNm=xintKoumokusu(1,xIdx)
		end if
	next

	apstrDLTblNm=xintKoumokusu(2,0)

	afGetKoumokuSu=true
	
end function
%>
<%
Sub asEditHtml
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xIdx

%>
<body>

	<form action="meisai.asp" method="POST" name="frmMeisai" target="_self">

	<% if agintPhase<>0 then	%>
		<table align="center" width="370px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr align="left" height="10px">
				<td width="15px" bgcolor = "<%=COL_SYUKEICOLOR%>">
				</td>
				<td>
					&nbsp;集計項目
				</td>
			</tr>
		</table>
		<table width="370px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
			<tr height="22px" bgcolor="<% = GI_TABLE_TITLE %>"> 
				<td width="370px" nowrap align="center">
					<font color="white">ダウンロード項目</font>
				</td> 
			</tr>
	
		<% if cint(agintPhase)=1 then	%>
			<%	for xIdx=0 to agintKoumokusu  
					if agstrDispKomoku(xIdx,1)<>"99" and agstrDispKomoku(xIdx,1)<>"" then	%>  
					<% if cint(agstrDispKomoku(xIdx,3))<>1 then	%>
						<tr height="22px" bgcolor="<% = GI_TABLE_FIELD %>">
					<% else	%>
						<tr height="22px" bgcolor="<% = COL_SYUKEICOLOR %>">
					<% end if	%>
							<td nowrap align="left"><%=agstrDispKomoku(xIdx,0)%></td> 
						</tr>
						<input type="hidden" name="hidDispKomoku" value="<%=agstrDispKomoku(xIdx,0)%>">
						<input type="hidden" name="hidDispJyun" value="<%=agstrDispKomoku(xIdx,1)%>">
						<input type="hidden" name="hidDispRetuban" value="<%=agstrDispKomoku(xIdx,2) + 1%>">					
						<input type="hidden" name="hidDispSyukeiKbn" value="<%=agstrDispKomoku(xIdx,3)%>">
			<%		end if
				next	%>
			</table>
			<br>
			<br>
			<table width="370px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr height="22px" bgcolor="<% = GI_TABLE_TITLE %>">
					<td width="230px" nowrap align="center">
						<font color="white">ﾀﾞｳﾝﾛｰﾄﾞﾊﾟﾀｰﾝ名</font>
					</td>
					<td align="center">
						<font color="white">登録</font>
					</td>
				</tr>
				<tr height="22px" bgcolor="<% = GI_TABLE_FIELD %>">
					<td width="230px" nowrap >
						<input type="text" name="txtDLPatternNm" maxlength="50" style="width:100%; height:100%;" value="<%=request("txtDLPatternNm")%>">
					</td>
					<td align="center">
						<input type="checkbox" name="chkPatternToroku" >
						<input type="hidden" name="hidPatternToroku" value="0">
					</td>
				</tr>
		<% else	%>
			<%	for xIdx=0 to agGetPatternTotal -1  %>  
					<% if cint(agGetPatternData(2,xIdx))<>1 then	%>
						<tr height="22px" bgcolor="<% = GI_TABLE_FIELD %>">
					<% else	%>
						<tr height="22px" bgcolor="<% = COL_SYUKEICOLOR %>">
					<% end if	%>
							<td nowrap align="left"><%=agGetPatternData(1,xIdx)%></td> 
						</tr>
			<%	next	%>
			</table>
			<br>
			<br>
			<table width="370px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<% end if	%>
			<tr height="22px" bgcolor="<% = GI_TABLE_TITLE %>">
				<td width="230px" nowrap align="center">
					<font color="white">ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙ名</font>
				</td>
				<td align="center">
					<font color="white">出力ﾌｫｰﾏｯﾄ</font>
				</td>
			</tr>
			<tr height="22px" bgcolor="<% = GI_TABLE_FIELD %>">
				<td width="230px" nowrap >
					<input type="text" name="txtDLFileNm" maxlength="50" style="width:100%; height:100%;" value="<%=apstrDLTblNm%>">					
				</td>
				<td align="center">
					<input type="radio" name="rdoFormat"  checked value="1">
					CSV		
					<input type="radio" name="rdoFormat" value="2">
					固定長
				</td>
			</tr>
		</table>
		<br>
		<div style="text-align: center">
			<input type="button" name="btnDL" value="ダウンロード" onclick="afSearchDataSet();if(afKensakuJokenChk()){afbtnDLPush();}">
		</div>
	<% end if	%>

	<% if agintPhase<>2 then	%>
		<%	for xIdx=0 to agintKoumokusu  %>  
			<% if request("hidCheck")<>"" then	%>
				<input type="hidden" name="hidCheck" value="<%=Trim(agReqIdx(xIdx))%>">			
			<% else	%>
				<input type="hidden" name="hidCheck" value="">	
			<% end if	%>
			<% if request("hidSyukeiKbn")<>"" then	%>
					<input type="hidden" name="hidSyukeiKbn" value="<%=Trim(agSyukeiKbnTbl(xIdx))%>">
			<% else	%>
					<input type="hidden" name="hidSyukeiKbn" value="0">
			<% end if	%>				
		<%	next	%>
	<% end if	%>
	<input type="hidden" name="hidDLTblID" value="<%=agintDLTblID%>">
	<input type="hidden" name="hidPhase" >
	<input type="hidden" name="hidDLKoumokusu" value="<%=agintKoumokusu%>">
	<input type="hidden" name="hidKoumokuRetuban" value="<%=agKoumokuRetuban%>">
	<input type="hidden" name="hidKoumokuNm" value="<%=agKoumokuNm%>">
	<input type="hidden" name="hidRiyoKbn" value="<%=agintRiyoKbn%>">
	<input type="hidden" name="hidDLKigyoCd" value="<%=aglngDLKigyoCd%>">
	<input type="hidden" name="hidTukihiKbn" value="<%=agintTukihiKbn%>">	
	<input type="hidden" name="hidDate" value="<%=agstrSysDate%>">	
	<input type="hidden" name="hidDLPatternNm" value="<%=agstrDLPatternNm%>">
	<input type="hidden" name="hidDLPatternID" value="<%=aglngDLPatternID%>">
	<input type="hidden" name="hidDLTblNm" value="<%=apstrDLTblNm%>">
	
<!--検索条件-->
	<input type="hidden" name="hidSelKigyo">
	<input type="hidden" name="hidSelGyotai">
	<input type="hidden" name="hidSelTiku">
	<input type="hidden" name="hidSelTenpo">
	<input type="hidden" name="hidSelYear_S">
	<input type="hidden" name="hidSelMonth_S">
	<input type="hidden" name="hidSelDay_S">
	<input type="hidden" name="hidSelYear_E">
	<input type="hidden" name="hidSelMonth_E">
	<input type="hidden" name="hidSelDay_E">
	<input type="hidden" name="hidYubinHead">
	<input type="hidden" name="hidYubinTail">
	<input type="hidden" name="hidSikutyouson">
	<input type="hidden" name="hidTyouiki">
	<input type="hidden" name="hidSelKenmei">
 	</form>

</body>
</html>
<%
end sub
%>
<%
function afGetPatternData()
'************************************************************************
'*  関数名　　: agGetPatternData() 
'*  版数　　　: 001
'*  機能概要　: 表示目の表示順取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim xStr

	afGetPatternData=false

	xStr = " select M_DLﾊﾟﾀｰﾝ詳細.項目列番,DL項目名,集計対象区分,表示順位,ﾊﾟﾀｰﾝ名称 "
	xStr = xStr & " from M_DLﾊﾟﾀｰﾝ詳細 "
	xStr = xStr & " inner join M_DLﾊﾟﾀｰﾝ "
	xStr = xStr & " on M_DLﾊﾟﾀｰﾝ詳細.ﾊﾟﾀｰﾝID = M_DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝID "
	xStr = xStr & " inner join M_DL管理 "
	xStr = xStr & " on M_DLﾊﾟﾀｰﾝ詳細.項目列番=M_DL管理.項目列番 "
	xStr = xStr & " and M_DLﾊﾟﾀｰﾝ.DLﾃｰﾌﾞﾙID=M_DL管理.DLﾃｰﾌﾞﾙID "
	xStr = xStr & " and M_DLﾊﾟﾀｰﾝ.利用区分=M_DL管理.利用区分 "
	xStr = xStr &   " and M_DL管理.企業CD = (SELECT MAX(企業CD) FROM M_DL管理"
	xStr = xStr &                           " WHERE 企業CD IN (" & aglngKigyoCd & ",0) AND ｻﾌﾞ区分=" & CON_SUBKBN
	xStr = xStr &                             " AND M_DL管理.利用区分 IN (0," & agintComType & "))"
	xStr = xStr & " where M_DLﾊﾟﾀｰﾝ.ﾊﾟﾀｰﾝID = " & aglngDLPatternID


	if cint(agintComType) <> 4 then
'		xStr = xStr & " and 店舗CD = 0 "
	else
		xStr = xStr & " and 店舗CD in (0," & agintDLTenpoCd & ") "
	end if
	xStr = xStr & " group by M_DLﾊﾟﾀｰﾝ詳細.項目列番,DL項目名,集計対象区分,表示順位,ﾊﾟﾀｰﾝ名称 "
	xStr = xStr & " order by 表示順位 "

	select case cfMkArraySearchData(xStr,agGetPatternTotal,agGetPatternData,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetPatternData(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error",Session("PROCID"))
		call asDisplayMsg(99,0)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(11,0)
		exit function
	end select
	
	apstrDLTblNm=agGetPatternData(4,0)

	afGetPatternData=true

end function
%>
<%
Sub asDisplayMsg(apintMsgCd,apintMsgCd2)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/11 Rev 7.12.11 新規作成 by 田村
'************************************************************************
Dim apstrMsg
Dim apstrMsg2

	select case apintMsgCd
	case 11
		apstrMsg = "検索データがありませんでした"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	select case apintMsgCd2
	case 0
		apstrMsg2 =""
	end select
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%><br><br><%=apstrMsg2%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
<% 
end sub
%>