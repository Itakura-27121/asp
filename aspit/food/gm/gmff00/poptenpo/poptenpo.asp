<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : poptenpo.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗個別設定
'*  備考　　　　　:
'*  更新履歴　	  : 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<% call csFuncIsBlank%>
<% call csFuncIsNumeric2%>
<% call csFuncToHankaku%>	

function afKyanpenKakakuChk()
{var xjIdx=""
	for (xjIdx=0;xjIdx < (frmTenpoSentaku.txtpopKyanpenKakaku.length);xjIdx++){
		<% csIsNumeric "frmTenpoSentaku.txtpopKyanpenKakaku[xjIdx]" %>	
		if (csFuncToHankaku(frmTenpoSentaku.txtpopKyanpenKakaku[xjIdx])==false){return false;}			//全角→半角						//全角→半角
		if (ChkMinus(frmTenpoSentaku.txtpopKyanpenKakaku[xjIdx])==false){return false;}					//マイナス値チェック
		if (csFuncIsNumeric2(frmTenpoSentaku.txtpopKyanpenKakaku[xjIdx],6,0)==false){return false;}		
	}
	return true;
}

//マイナス値チェック
function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}
//全角→半角
function Hankaku(){
var xjIdx
	if (frmTenpoSentaku.txtpopKyanpenKakaku.length>1){
		for (xjIdx=0;xjIdx < frmTenpoSentaku.txtpopKyanpenKakaku.length ;xjIdx++){
			csFuncToHankaku(frmTenpoSentaku.txtpopKyanpenKakaku[xjIdx])
		}
	}else{
		csFuncToHankaku(frmTenpoSentaku.txtpopKyanpenKakaku)
	}
}

-->
</script>

<%
Dim agintMenuCd
Dim agstrMenuNm
Dim agintTujoKakaku
Dim agstrSakuseiNitiji
Dim agstrSessionID
Dim agstrGetData()
Dim aglngTotalCnt
Dim agintResultFlg
Dim aglngKigyoCd
Dim agintPhase
Dim xIdx
Dim agintKyanpenKakaku
Dim agintTenpoCd
Dim agintPopSentakuBasyo
Dim agintError
Dim agintSetteiTaisyo
Dim agstrSelTaisyo


	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	agintMenuCd=request("hidMenuCd")
	agstrMenuNm=request("hidMenuNm")
	agintTujoKakaku=request("hidTujoKakaku")
	agstrSakuseiNitiji=request("hidSakuseiNitiji")
	agstrSessionID = session.SessionID							'ｾｯｼｮﾝID
	agintPhase = request("hidPhasePopTenpo")
	aglngKigyoCd = Session("wk_ComCD")							'ログイン企業CD
	agintKyanpenKakaku=split(request("txtpopKyanpenKakaku"),", ")
	agintPopSentakuBasyo=request("hidPopSentakuBasyo")
	agintTenpoCd=split(request("hidTenpoCd"),", ")
	agintSetteiTaisyo=request("hidSetteiKbn")
	agstrSelTaisyo=request("hidSelTaisyo")

	if Ubound(agintTenpoCd)<>0 then
		agintKyanpenKakaku=split(request("txtpopKyanpenKakaku"),", ") 
	else
		agintKyanpenKakaku=request("txtpopKyanpenKakaku")
	end if
	
		'データベース接続
	if not(cfConnectDatabase) then
		exit sub
	end if
	
	select case agintPhase
		case 0
			if not (afGetTenpoData()) then
				exit sub
			end if

			call asEditHTML
		case 1			
			if not (afInsWork()) then
				exit sub
			end if
			
			call asExit
			
	end select
end sub

function afGetTenpoData()
'************************************************************************
'*  関数名　　: afGetTenpoData() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成 by 田村
'************************************************************************

	afGetTenpoData=false
	
	xStr = "select WM_ｷｬﾝﾍﾟｰﾝ.店舗CD,店舗名称,ｷｬﾝﾍﾟｰﾝ価格 "
	xStr = xStr & " from WM_ｷｬﾝﾍﾟｰﾝ "
	xStr = xStr & " left join M_店舗 "
	xStr = xStr & " on WM_ｷｬﾝﾍﾟｰﾝ.企業CD=M_店舗.企業CD "
	xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.店舗CD=M_店舗.店舗CD "
	xStr = xStr & " where WM_ｷｬﾝﾍﾟｰﾝ.企業CD=" & aglngKigyoCd
	xStr = xStr & " and ﾒﾆｭｰCD=" & agintMenuCd  
	xStr = xStr & " and ﾒﾆｭｰ名称='" & replace(replace(agstrMenuNm,"chr(38)",chr(38)),"chr(43)",chr(43)) & "'"
	xStr = xStr & " and 通常価格=" & agintTujoKakaku
	xStr = xStr & " and SESSIONID ='" & agstrSessionID & "'"
	xStr = xStr & " and 作成日時 ='" & agstrSakuseiNitiji & "' "
	if cint(agintSetteiTaisyo)=0 then
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.業態CD in (" & agstrSelTaisyo & ") "
	else
		xStr = xStr & " and WM_ｷｬﾝﾍﾟｰﾝ.店舗CD in (" & agstrSelTaisyo & ") "
	end if
	xStr = xStr & " order by WM_ｷｬﾝﾍﾟｰﾝ.店舗CD "
	
	agintResultFlg=cfMkArraySearchData(xStr,aglngTotalCnt,agstrGetData,false)
	select case agintResultFlg
		case SQL_DATA_NONE
		'データ無し処理
			agintError = 3
			call asErrorHTML()
			exit function
		case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			agintError = 4
			call asErrorHTML()
			exit function
		case SQL_NG
		'エラー時の処理
			call csOutputLogTxt(Err.Number,"afGetTenpoData(poptenpo.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
			agintError = 99
			call asErrorHTML()
			exit function
	end select	
	
	afGetTenpoData=true
	
end function

Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
	'HTML作成
	
	
%>
<body>
	<form action="poptenpo.asp" method="post" name="frmTenpoSentaku" target="_self" onsubmit="return false">
		<table WIDTH="570px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<input type="hidden" name="hidPhasePopTenpo" value="1">
			<colgroup width="80px"></colgroup>
			<colgroup width="140px" ></colgroup> 
			<colgroup width="170px"></colgroup>
			<colgroup width="50px"></colgroup>
			<colgroup width="70px"></colgroup>
			<tr height="25px">
				<td colspan="1" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ﾒﾆｭｰ名称</font>
				</td>
				<td colspan="3" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<%=replace(replace(agstrMenuNm,"chr(38)",chr(38)),"chr(43)",chr(43))%>
				</td>
				<td align="right">
					<input type="button" value="確定" name="buttonKakutei" "確定" style="width:100%; height:100%;" onclick="frmTenpoSentaku.buttonKakutei.disabled=true;if(afKyanpenKakakuChk()){frmTenpoSentaku.submit();}">
				</td>
			</tr>
			<tr height="25px">
				<td colspan="2" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">店舗</font>
				</td>
				<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">通常価格</font>
				</td>
				<td colspan="2" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">ｷｬﾝﾍﾟｰﾝ価格</font>
				</td>
			</tr>
		<% for xIdx=0 to aglngTotalCnt-1	%>
			<tr height="25px">
				<td colspan="2" align="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<input type="hidden" name="hidTenpoCd" value="<%=agstrGetData(0,xIdx)%>">
					<%=agstrGetData(1,xIdx)%>
				</td>
				<td align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<%=ccur(request("hidTujoKakaku"))%>
				</td>
				<td colspan="2" align="right" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<% if agstrGetData(2,xIdx)<>"" then %>
						<input type="text" name="txtpopKyanpenKakaku" onblur="Hankaku()" value="<%=ccur(agstrGetData(2,xIdx))%>" style="width:100%;height:100%;text-align:right;" maxlength="6">
					<% else	%>
						<input type="text" name="txtpopKyanpenKakaku" onblur="Hankaku()" value="" style="width:100%;height:100%;text-align:right;" maxlength="6">
					<% end if %>
				</td>
			</tr>
		<% next	%>	
		<input type="hidden" name="hidMenuCd" value="<%=request("hidMenuCd")%>">
		<input type="hidden" name="hidMenuNm" value="<%=request("hidMenuNm")%>">
		<input type="hidden" name="hidTujoKakaku" value="<%=request("hidTujoKakaku")%>">
		<input type="hidden" name="hidSakuseiNitiji" value="<%=request("hidSakuseiNitiji")%>">
		<input type="hidden" name="hidPopSentakuBasyo" value="<%=agintPopSentakuBasyo%>">
		</table>
	</form>
</body>
</html>
<%
end sub
%>
<%
function afInsWork()
'************************************************************************
'*  関数名　　: afInsWork() 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙにﾃﾞｰﾀ挿入
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成 by 田村
'************************************************************************

Dim xCnt

	afInsWork=false
	
	on error resume next
	
	if Ubound(agintTenpoCd)<>0 then
		for xIdx=0 to Ubound(agintTenpoCd)	
			
			xStr = "update WM_ｷｬﾝﾍﾟｰﾝ set "		
			if Trim(agintKyanpenKakaku(xIdx))<>"" and Trim(agintKyanpenKakaku(xIdx))<>"0" then
				xStr = xStr & " ｷｬﾝﾍﾟｰﾝ価格=" & agintKyanpenKakaku(xIdx)
			else
				xStr = xStr & " ｷｬﾝﾍﾟｰﾝ価格=null "
			end if
			xStr = xStr & " where 企業CD=" & aglngKigyoCd
			xStr = xStr & " and 店舗CD=" & agintTenpoCd(xIdx)
			xStr = xStr & " and SESSIONID='" & agstrSessionID & "'"
			xStr = xStr & " and 作成日時='" & agstrSakuseiNitiji & "'"
			xStr = xStr & " and ﾒﾆｭｰCD=" & agintMenuCd
			xStr = xStr & " and ﾒﾆｭｰ名称='" & replace(replace(agstrMenuNm,"@and",chr(38)),"@Plus","+") & "'"
			xStr = xStr & " and 通常価格=" & agintTujoKakaku
			
			objConn.execute xStr,xCnt
							
			if err<>0 then
				Call csOutputLogTxt(Err.Number,"afInsWork(poptenpo.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
				objConn.RollbackTrans
				agintError = 99
				call asErrorHTML()
				exit function
			else
				Call csInsLog(1,xStr,xCnt,Err.number,Err.description,False)
			end if	
		next
	else
		xStr = "update WM_ｷｬﾝﾍﾟｰﾝ set "		
		if Trim(agintKyanpenKakaku)<>"" and Trim(agintKyanpenKakaku)<>"0" then
			xStr = xStr & " ｷｬﾝﾍﾟｰﾝ価格=" & agintKyanpenKakaku
		else
			xStr = xStr & " ｷｬﾝﾍﾟｰﾝ価格 = null "
		end if
		xStr = xStr & " where 企業CD=" & aglngKigyoCd
		xStr = xStr & " and 店舗CD=" & agintTenpoCd(0)
		xStr = xStr & " and SESSIONID='" & agstrSessionID & "'"
		xStr = xStr & " and 作成日時='" & agstrSakuseiNitiji & "'"
		xStr = xStr & " and ﾒﾆｭｰCD=" & agintMenuCd
		xStr = xStr & " and ﾒﾆｭｰ名称='" & replace(replace(agstrMenuNm,"chr(38)",chr(38)),"chr(43)",chr(43)) & "'"
		xStr = xStr & " and 通常価格=" & agintTujoKakaku
				
		objConn.execute xStr,xCnt
								
		if err<>0 then
			Call csOutputLogTxt(Err.Number,"afInsWork(poptenpo.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmff00")
			objConn.RollbackTrans
			agintError = 99
			call asErrorHTML()
			exit function
		else
			Call csInsLog(1,xStr,xCnt,Err.number,Err.description,False)
		end if	
	end if

	afInsWork=true

end function
%>
<%
Sub asExit
'************************************************************************
'*  関数名　　: Sub asExit() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成  by 田村
'************************************************************************
	'HTML作成
Dim apintFlg
Dim apintOldKyanpenKakaku
Dim xIdx
	
'	if Ubound(agintTenpoCd)<>0 then
'		for xIdx=0 to Ubound(agintKyanpenKakaku)
'			if xIdx=0 then
'				apintOldKyanpenKakaku=agintKyanpenKakaku(xIdx)
			'	apintFlg=0
'			else
'				if apintOldKyanpenKakaku<>agintKyanpenKakaku(xIdx) then
		'			apintFlg=1
'					exit for
'				end if
'			end if
	
'		next
'	else
	
'	end if
%>
	<body>
		<form action="../popmeisai.asp" method="post" name="frmKobetuData" target="_self" onsubmit="return false">

		</form>

<script Language="JavaScript">
<!--

	if (parent.opener.parent.fraMeisai.frmMeisai.txtKyanpenKakaku[<%=request("hidPopSentakuBasyo")%>]!=undefined){
		parent.opener.parent.fraMeisai.frmMeisai.txtKyanpenKakaku[<%=request("hidPopSentakuBasyo")%>].value=""
	}else{
		parent.opener.parent.fraMeisai.frmMeisai.txtKyanpenKakaku.value=""
	}

	parent.opener.parent.fraMeisai.frmMeisai.hidPopSentakuBasyo.value=<%=request("hidPopSentakuBasyo")%>
	parent.opener.parent.fraMeisai.afDataSet(1);
	parent.opener.parent.fraMeisai.MovePage(parent.opener.parent.fraMeisai.selPage.value);
	parent.opener.asWinTenpoClose();	
-->
</script>

	</body>
</html>
<%
end sub	
%>
<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/07 Rev 7.11.7 新規作成 by 田村
'************************************************************************

	'HTML作成	
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		top.location.href = "../error.asp?errorCd=<% = agintError %>&Phase=1";
	}
	-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
	</html>
<%	
end sub
%>
