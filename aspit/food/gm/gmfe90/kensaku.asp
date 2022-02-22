<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 販促チラシの検索画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2007/10/18 Rev 001 新規作成  by 田村
'*  更新履歴　	  : 2009/06/25 Rev 9.6.25 PF2次フェーズ対応(配布区分/優先順位追加)  by 土井
'*                : Rev 22.2.17 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//明細表示用
function afDataSend(xCd,xGyotaiCD,xTenpoCD)
{
	//明細表示用
	frmMeisai.hidSikibetuCd.value = xCd;
	frmMeisai.hidGyotaiCd.value = xGyotaiCD;
	frmMeisai.hidTenpoCd.value = xTenpoCD;
	//parent.fraCommand.asWinClose();
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}


<% call csFuncIsBlank%>
<% call csFuncChkLength%>
//検索内容のチェック
function afChkSearch()
{	
	//全角から半角へ変更
	<% csToHankaku "document.frmSearch.txtFrom" %>
	<% csToHankaku "document.frmSearch.txtTo" %>
	<% csToHankaku "document.frmSearch.txtYear_S" %>
	<% csToHankaku "document.frmSearch.txtYear_E" %>
	//数値チェック
	<% csIsNumeric "document.frmSearch.txtFrom" %>
	<% csIsNumeric "document.frmSearch.txtTo" %>
	<% csIsNumeric "document.frmSearch.txtYear_S" %>
	<% csIsNumeric "document.frmSearch.txtYear_E" %>
	//マイナス値チェック
	if (ChkMinus(frmSearch.txtFrom)==false){return false;}
	if (ChkMinus(frmSearch.txtTo)==false){return false;}
	if (ChkMinus(frmSearch.txtYear_S)==false){return false;}
	if (ChkMinus(frmSearch.txtYear_E)==false){return false;}
	
	//ブランクチェック
	if (frmSearch.txtYear_S.value!="" || frmSearch.selMonth_S.value!="" || frmSearch.selDate_S.value!=""){
		if (csFuncIsBlank(frmSearch.txtYear_S,'開始日付')==false){
			frmSearch.txtYear_S.focus();
			return false;
		}
		if (csFuncIsBlank(frmSearch.selMonth_S,'開始日付')==false){
			frmSearch.selMonth_S.focus();
			return false;
		}
		if (csFuncIsBlank(frmSearch.selDate_S,'開始日付')==false){
			frmSearch.selDate_S.focus();
			return false;
		}
		//文字数チェック
		if (csFuncChkLength(frmSearch.txtKana,50)==false){return false;}	//文字数制限
		if (frmSearch.txtYear_S.value.length!=4){
			alert("開始年数が適切ではありません");
			frmSearch.txtYear_S.focus();	
			return false;
		}
		//日付チェック
		<% csChkDate "frmSearch.txtYear_S","frmSearch.selMonth_S","frmSearch.selDate_S" %>
	}
	if (frmSearch.txtYear_E.value!="" || frmSearch.selMonth_E.value!="" || frmSearch.selDate_E.value!=""){
		if (csFuncIsBlank(frmSearch.txtYear_E,'終了日付')==false){
			frmSearch.txtYear_E.focus();
			return false;
		}
		if (csFuncIsBlank(frmSearch.selMonth_E,'終了日付')==false){
			frmSearch.selMonth_E.focus();
			return false;
		}
		if (csFuncIsBlank(frmSearch.selDate_E,'終了日付')==false){
			frmSearch.selDate_E.focus();
			return false;
		}
		//文字数チェック
		if (frmSearch.txtYear_E.value.length!=4){
			alert("終了年数が適切ではありません");
			frmSearch.txtYear_E.focus();	
			return false;
		}
		//日付チェック
		<% csChkDate "frmSearch.txtYear_E","frmSearch.selMonth_E","frmSearch.selDate_E" %>
	}
	//大小比較チェック
	<% csNumcompare "document.frmSearch.txtFrom","document.frmSearch.txtTo" %>
		//開始日<=終了日ﾁｪｯｸ
	<% csDatecompare "frmSearch.txtYear_S","frmSearch.selMonth_S","frmSearch.selDate_S","frmSearch.txtYear_E","frmSearch.selMonth_E","frmSearch.selDate_E" %>

	return true;
}
//マイナス値チェック
function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}

//-->
</script>

<%
	call csSetCookie
	
	Dim aglngFrom			'検索範囲From
	Dim aglngTo				'検索範囲To
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt			'カウンタ
	Dim agstrKensakuNm		'検索条件名称
	Dim agintHyoujiKensu	'表示件数
	Dim agstrSysDate		'システム日付
	Dim agintYear			'システム日付(年)
	Dim agintMonth			'システム日付(月)
	Dim agintDate			'システム日付(日)
	Dim xIdx
	Dim agstrKensakuFromDate	'日付指定開始日
	Dim agstrKensakuToDate		'日付指定終了日
	Dim agintSetteiTaisyo		'設定対象(0:業態,1:店舗,2:全店,3:ﾁﾗｼ毎)
	Dim agstrHaihuKubunSql		'配布区分(0:配布する,1:配布しない)	** Rev 9.6.25 追加 		
	Dim agintOldCd				
	
	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
		
	'システム日付取得
	agstrSysDate=cfSetDatetime
	
	agintYear=Cint(datepart("yyyy",agstrSysDate))
	agintMonth=Cint(datepart("m",agstrSysDate))
	agintDate=Cint(datepart("d",agstrSysDate))
	
	agintSetteiTaisyo=Request("hidSetteiTaisyo")
	agintOldCd=Request("hidOldCd")
	agstrKensakuFromDate=Request("hidHidukeFrom")
	agstrKensakuToDate=Request("hidHidukeTo")
	
	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")

	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		'HTML文作成
		%>
		<body onload="document.frmSearch.txtFrom.focus();">
		<center>
			<form action="kensaku.asp" method="post" name="frmSearch" target="fraList">
				<input type="hidden" name="hidKensakuHoukou" value="0">
				<input type="hidden" name="hidRcdNumber" value="0">
				<table WIDTH="340px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
					<td ALIGN="center"><font color="white">販促チラシ検索</font></td></tr>
				</table>
				<table WIDTH="340px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">表示件数</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
						<%	
						for aglngCnt=5 to 25 step 5
							if aglngCnt=cint(agintHyoujiKensu) then	%>
							<option value="<%=aglngCnt%>" selected><%=aglngCnt%></option>
							<%else%>
							<option value="<%=aglngCnt%>"><%=aglngCnt%></option>
							<%end if
						next
						%>
						</select>件</td>	</tr>
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">識別番号</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right">
						～
						<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 63px" maxlength="8" style="text-align:right"></td></tr>
				<tr>
					<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">名称</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
					＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 200px"maxlength="50">＊</td></tr>
				<tr>
					<td NOWRAP height="44px" WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">日付</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" size="2">
						<input type="text" name="txtYear_S" value="<%=agintYear%>" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">
						年&nbsp;
						<select name="selMonth_S" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 12	%>
								<% if (xIdx = agintMonth) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;月&nbsp;
						<select name="selDate_S" style="HEIGHT: 22px; WIDTH: 40px">
							<option value=""></option>
							<% for xIdx = 1 to 31	%>
								<% if (xIdx = agintDate) then %>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;日 ～
					<br>
						<input type="text" name="txtYear_E" value="" maxlength="4" style="text-align:right; HEIGHT: 20px; WIDTH: 40px">
						年&nbsp;
						<select name="selMonth_E" style="HEIGHT: 22px; WIDTH: 40px">
							<option value="" selected></option>
							<% for xIdx = 1 to 12	%>
								<% if (xIdx = agintMonth) then %>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;月&nbsp;
						<select name="selDate_E" style="HEIGHT: 22px; WIDTH: 40px">
							<option value="" selected></option>
							<% for xIdx = 1 to 31	%>
								<% if (xIdx = agintDate) then %>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<%else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<% end if %>		
							<% next %>
						</select>&nbsp;日		
					</td>
				</tr>
				<tr>
					<td NOWRAP height="22px" WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">設定対象</font>
					</td>
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoSetteiTaisyo" value="0" onclick="hidSetteiTaisyo.value=this.value" checked>業態&nbsp;
						<input type="radio" name="rdoSetteiTaisyo" value="1" onclick="hidSetteiTaisyo.value=this.value">店舗&nbsp;
						<input type="radio" name="rdoSetteiTaisyo" value="2" onclick="hidSetteiTaisyo.value=this.value">全店&nbsp;
						<input type="radio" name="rdoSetteiTaisyo" value="3" onclick="hidSetteiTaisyo.value=this.value">チラシ(全て)
						<input type="hidden" name="hidSetteiTaisyo" value="0">
					</td>
				</tr>
			<!-- Rev 9.6.25 配布区分項目追加 Start -->
				<tr>
					<td NOWRAP height="22px" WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">配布区分</font>
					</td>
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input type="radio" name="rdoHaihuKubun" value="0" onclick="hidHaihuKubun.value=this.value">配布する&nbsp;
						<input type="radio" name="rdoHaihuKubun" value="1" onclick="hidHaihuKubun.value=this.value">配布しない&nbsp;
						<input type="radio" name="rdoHaihuKubun" value="2" onclick="hidHaihuKubun.value=this.value" checked>指定なし
						<input type="hidden" name="hidHaihuKubun" value="2">
					</td>
				</tr>
			<!-- Rev 9.6.25 End -->
				</table>
				<p>
					<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" onclick=" if (afChkSearch()){asSetCookie(frmSearch.selHyoujiKensuList.value);frmSearch.submit();}" id="button1" name="button1">
					<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="reset1"></form></center>
		</body>
		</html>
		<%
		exit sub
	end if
	

	if Request("txtFrom")="" then
		aglngFrom = 0
	else
		aglngFrom = Request("txtFrom")
	end if
	if Request("txtTo")="" then
		aglngTo = 99999999
	else
		aglngTo = Request("txtTo")
	end if
	if Request("txtKana")="" then
		agstrKensakuNm = ""
	else
		agstrKensakuNm = Request("txtKana")
	end if
	'日付条件
	if agstrKensakuFromDate = "" then
		if Request("txtYear_S")<>"" then
			agstrKensakuFromDate = Request("txtYear_S") & "/" & right("00" + Request("selMonth_S"),2) & "/" & right("00" + Request("selDate_S"),2)
		else
			agstrKensakuFromDate = "0001/01/01"
		end if
	end if
	if agstrKensakuToDate = "" then
		if Request("txtYear_E")<>"" then
			agstrKensakuToDate = Request("txtYear_E") & "/" & right("00" + Request("selMonth_E"),2) & "/" & right("00" + Request("selDate_E"),2)
		else
			agstrKensakuToDate = "9999/99/99"
		end if
	end if
  'Rev 9.6.25 配布区分条件SQL Start
	select case  Request("hidHaihuKubun")
	case "0"
		agstrHaihuKubunSql = " and 配布区分 = 0 "	'配布する
	case "1"
		agstrHaihuKubunSql = " and 配布区分 = 1 "	'配布しない
	case else
		agstrHaihuKubunSql = ""	
	end select	
  'Rev 9.6.25 End
	'SQL文
	select case agintSetteiTaisyo
		case "0"
			xStr = "select ﾁﾗｼ識別番号,ﾁﾗｼ名称,M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD,業態名称,表示優先順位 "
			xStr = xStr & " from M_販促ﾁﾗｼ "
			xStr = xStr & " left join M_業態 on "
			xStr = xStr & " M_販促ﾁﾗｼ.企業CD=M_業態.企業CD and "
			xStr = xStr & " M_販促ﾁﾗｼ.業態CD=M_業態.業態CD "
			xStr = xStr & " where M_販促ﾁﾗｼ.企業CD = " & Session("WK_ComCD")
			xStr = xStr & " and M_販促ﾁﾗｼ.業態CD<>0 and 店舗CD=0 "
			xStr = xStr & " and ﾁﾗｼ識別番号 >= " & aglngFrom & " and ﾁﾗｼ識別番号 <= " & aglngTo
			if agstrKensakuNm <> "" then
				xStr = xStr & " and ﾁﾗｼ名称 like '%" & agstrKensakuNm & "%'"
			end if
			xStr = xStr & " and ((販促開始 between '" & agstrKensakuFromDate & "' and  '" & agstrKensakuToDate & "'"
			xStr = xStr & "			or 販促終了 between '" & agstrKensakuFromDate & "' and  '" & agstrKensakuToDate & "')"
			xStr = xStr & "		or (販促開始 <= '" & agstrKensakuFromDate & "'"
			if Request("txtYear_E")<>"" then
				xStr = xStr & "		and 販促終了 >= '" & agstrKensakuToDate & "'"
			else
				xStr = xStr & "		and 販促終了 >= '" & agstrKensakuFromDate & "'"
			end if
			xStr = xStr & "))"
			xStr = xStr & agstrHaihuKubunSql	'Rev 9.6.25 Add
			xStr = xStr & " group by ﾁﾗｼ識別番号,ﾁﾗｼ名称,M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD,業態名称,表示優先順位 "
			xStr = xStr & " order by M_販促ﾁﾗｼ.業態CD,ﾁﾗｼ識別番号,表示優先順位"		'Rev 9.6.25
		case "1"
			xStr = "select ﾁﾗｼ識別番号,ﾁﾗｼ名称,M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD,店舗名称,表示優先順位 "
			xStr = xStr & " from M_販促ﾁﾗｼ "
			xStr = xStr & " left join M_店舗 on "
			xStr = xStr & " M_販促ﾁﾗｼ.企業CD=M_店舗.企業CD and "
			xStr = xStr & " M_販促ﾁﾗｼ.店舗CD=M_店舗.店舗CD "
			xStr = xStr & " where M_販促ﾁﾗｼ.企業CD = " & Session("WK_ComCD")
			xStr = xStr & " and M_販促ﾁﾗｼ.業態CD=0 and M_販促ﾁﾗｼ.店舗CD<>0 "
			xStr = xStr & " and ﾁﾗｼ識別番号 >= " & aglngFrom & " and ﾁﾗｼ識別番号 <= " & aglngTo
			if agstrKensakuNm <> "" then
				xStr = xStr & " and ﾁﾗｼ名称 like '%" & agstrKensakuNm & "%'"
			end if
			xStr = xStr & " and ((販促開始 between '" & agstrKensakuFromDate & "' and  '" & agstrKensakuToDate & "'"
			xStr = xStr & "			or 販促終了 between '" & agstrKensakuFromDate & "' and  '" & agstrKensakuToDate & "')"
			xStr = xStr & "		or (販促開始 <= '" & agstrKensakuFromDate & "'"
			if Request("txtYear_E")<>"" then
				xStr = xStr & "		and 販促終了 >= '" & agstrKensakuToDate & "'"
			else
				xStr = xStr & "		and 販促終了 >= '" & agstrKensakuFromDate & "'"
			end if
			xStr = xStr & "))"
			xStr = xStr & agstrHaihuKubunSql	'Rev 9.6.25 Add
			xStr = xStr & "	group by ﾁﾗｼ識別番号,ﾁﾗｼ名称,M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD,店舗名称,表示優先順位 "
			xStr = xStr & " order by M_販促ﾁﾗｼ.店舗CD,ﾁﾗｼ識別番号,表示優先順位"		'Rev 9.6.25
		case "2"
			xStr = "select ﾁﾗｼ識別番号,ﾁﾗｼ名称,0,0,'',表示優先順位 from M_販促ﾁﾗｼ where 企業CD = " & Session("WK_ComCD")
			if agintSetteiTaisyo=2 then
				xStr = xStr & " and 業態CD=0 and 店舗CD=0 "
			end if
			xStr = xStr & "and ﾁﾗｼ識別番号 >= " & aglngFrom & " and ﾁﾗｼ識別番号 <= " & aglngTo
			xStr = xStr & " and ﾁﾗｼ名称 like '%" & agstrKensakuNm & "%'"
			xStr = xStr & " and ((販促開始 between '" & agstrKensakuFromDate & "' and  '" & agstrKensakuToDate & "'"
			xStr = xStr & "			or 販促終了 between '" & agstrKensakuFromDate & "' and  '" & agstrKensakuToDate & "')"
			xStr = xStr & "		or (販促開始 <= '" & agstrKensakuFromDate & "'"
			if Request("txtYear_E")<>"" then
				xStr = xStr & "		and 販促終了 >= '" & agstrKensakuToDate & "'"
			else
				xStr = xStr & "		and 販促終了 >= '" & agstrKensakuFromDate & "'"
			end if
			xStr = xStr & "))"
			xStr = xStr & agstrHaihuKubunSql	'Rev 9.6.25 Add
			xStr = xStr & " group by ﾁﾗｼ識別番号,ﾁﾗｼ名称,表示優先順位 "
			xStr = xStr & " order by ﾁﾗｼ識別番号,表示優先順位"		'Rev 9.6.25
		case "3"
			xStr = "select ﾁﾗｼ識別番号,ﾁﾗｼ名称,M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD,業態名称,店舗名称,表示優先順位"
			xStr = xStr & " from M_販促ﾁﾗｼ "
			xStr = xStr & " left join M_業態 on "
			xStr = xStr & " M_販促ﾁﾗｼ.企業CD=M_業態.企業CD and "
			xStr = xStr & " M_販促ﾁﾗｼ.業態CD=M_業態.業態CD "
			xStr = xStr & " left join M_店舗 on "
			xStr = xStr & " M_販促ﾁﾗｼ.企業CD=M_店舗.企業CD and "
			xStr = xStr & " M_販促ﾁﾗｼ.店舗CD=M_店舗.店舗CD "
			xStr = xStr & " where M_販促ﾁﾗｼ.企業CD = " & Session("WK_ComCD")
			xStr = xStr & " and ﾁﾗｼ識別番号 >= " & aglngFrom & " and ﾁﾗｼ識別番号 <= " & aglngTo
			if agstrKensakuNm <> "" then
				xStr = xStr & " and ﾁﾗｼ名称 like '%" & agstrKensakuNm & "%'"
			end if
			xStr = xStr & " and ((販促開始 between '" & agstrKensakuFromDate & "' and  '" & agstrKensakuToDate & "'"
			xStr = xStr & "			or 販促終了 between '" & agstrKensakuFromDate & "' and  '" & agstrKensakuToDate & "')"
			xStr = xStr & "		or (販促開始 <= '" & agstrKensakuFromDate & "'"			
			if Request("txtYear_E")<>"" then
				xStr = xStr & "		and 販促終了 >= '" & agstrKensakuToDate & "'"
			else
				xStr = xStr & "		and 販促終了 >= '" & agstrKensakuFromDate & "'"
			end if
			xStr = xStr & "))"
			xStr = xStr & agstrHaihuKubunSql	'Rev 9.6.25 Add
			xStr = xStr & " group by ﾁﾗｼ識別番号,ﾁﾗｼ名称,M_販促ﾁﾗｼ.業態CD,M_販促ﾁﾗｼ.店舗CD,業態名称,店舗名称,表示優先順位 "
			xStr = xStr & " order by M_販促ﾁﾗｼ.店舗CD,M_販促ﾁﾗｼ.業態CD,ﾁﾗｼ識別番号,表示優先順位"		'Rev 9.6.25			
	end select
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asNullHTML
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDelHTML
	case SQL_NG
	'エラー時の処理
		call csOutputLogTxt(err.number, "asMain(kensaku.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe90")
		call asErrorHTML
	case else
	'HTML文作成
		call asEdithtml
	end select
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名	     : Sub asEdithtml() 
'*  版数	     : 001
'*  機能概要	 : 検索データ表示HTML文作成
'*  引数		 : 無し
'*  戻り値		 : 無し
'*  備考		 :
'*  更新履歴　	 : 2007/10/18 Rev 001 新規作成  by 田村
'*  更新履歴　	 : 2009/06/26 Rev 9.6.25 配布区分追加  by 土井
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body>
	<% 
	'ページ判定処理
	select case agstrResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agstrResultFlg <> BUTTON_NONE then
		%>
		<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
			<tr>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" <%=apblnBackBtn%> onclick="frmBeforedata.submit();"></td>
				<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" <%=apblnNextBtn%> onclick="frmNextdata.submit();"></td></tr>
		</table>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<!--戻るボタン用フォーム-->
	<form action="kensaku.asp" method="post" name="frmBeforedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="2">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<input type="hidden" name="hidHidukeFrom" value="<%=agstrKensakuFromDate%>">
		<input type="hidden" name="hidHidukeTo" value="<%=agstrKensakuToDate%>">
		<input type="hidden" name="hidSetteiTaisyo" value="<%=agintSetteiTaisyo%>">
		<input type="hidden" name="hidHaihuKubun" value="<%=Request("hidHaihuKubun")%>">	<!-- Rev 9.6.25 Add -->
		<input type="hidden" name="hidOldCd" value="<%=agintOldCd%>"></form>
	<!--次ボタン用フォーム-->
	<form action="kensaku.asp" method="post" name="frmNextdata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">
		<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<input type="hidden" name="hidHidukeFrom" value="<%=agstrKensakuFromDate%>">
		<input type="hidden" name="hidHidukeTo" value="<%=agstrKensakuToDate%>">
		<input type="hidden" name="hidSetteiTaisyo" value="<%=agintSetteiTaisyo%>">
		<input type="hidden" name="hidHaihuKubun" value="<%=Request("hidHaihuKubun")%>">	<!-- Rev 9.6.25 Add -->
		<input type="hidden" name="hidOldCd" value="<%=agintOldCd%>"></form>
	<form action="kensaku.asp" method="post" name="frmSelPagedata" target="fraList">
		<input type="hidden" name="hidKensakuHoukou" value="1">		
		<input type="hidden" name="hidRcdNumber">
		<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>">
		<input type="hidden" name="txtFrom" value="<% = aglngFrom %>">
		<input type="hidden" name="txtTo" value="<% = aglngTo %>">
		<input type="hidden" name="txtKana" value="<% = agstrKensakuNm %>">
		<input type="hidden" name="hidHidukeFrom" value="<%=agstrKensakuFromDate%>">
		<input type="hidden" name="hidHidukeTo" value="<%=agstrKensakuToDate%>">
		<input type="hidden" name="hidSetteiTaisyo" value="<%=agintSetteiTaisyo%>">
		<input type="hidden" name="hidHaihuKubun" value="<%=Request("hidHaihuKubun")%>">	<!-- Rev 9.6.25 Add -->
		<input type="hidden" name="hidOldCd" value="<%=agintOldCd%>"></form>
</body>
</html>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 新規作成  by 田村
'************************************************************************
Dim agintOldCd
Dim agintPage		'現在ページ
Dim agintPageSosu	'ページ総数
	agintPage=aglngRcdNum/CInt(agintHyoujiKensu)+1
	agintPageSosu=(aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu)
	%>
	<table WIDTH="340px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aglngTotalData %></strong></font>
			<font color="white">件（
				<select name="selPage" style="HEIGHT: 22px; WIDTH: 55px" onchange="MovePage(this.value);">
				<% for xIdx=1 to agintPageSosu %>
					<% if (xIdx = cint(agintPage)) then %>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option>
					<% end if %>
				<% next	%>
				</select>
			 / <% = agintPageSosu %>ページ)</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="340px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="90px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">識別番号</font></td>
		<td width="250px" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾁﾗｼ名称</font></td></tr>
	<%
	aglngCnt = 0
	agintOldCd = 0
	Do until aglngCnt > ubound(agstrTblData,2) 
			select case agintSetteiTaisyo
			'業態
			case "0"
				if Cint(agstrTblData(2,aglngCnt))<>Cint(agintOldCd) then	%>
					<tr>
						<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px" colspan="2">
							<font color="white">&nbsp;<%=agstrTblData(4,aglngCnt)%></font>
						</td>
					</tr>
			<%		agintOldCd=agstrTblData(2,aglngCnt)
				end if
			'店舗
			case "1"
				if Cint(agstrTblData(3,aglngCnt))<>Cint(agintOldCd) then	%>
					<tr>
						<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px" colspan="2">
							<font color="white">&nbsp;<%=agstrTblData(4,aglngCnt)%></font>
						</td>
					</tr>
			<%		agintOldCd=agstrTblData(3,aglngCnt)
				end if
			'全店
			case "2"
			'全チラシ
			case "3"
				'全店用
				if Cint(agstrTblData(2,aglngCnt))=0 and Cint(agstrTblData(3,aglngCnt))=0 then
					if aglngCnt = 0 then	%>
						<tr>
							<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px" colspan="2">
								<font color="white">&nbsp;全店</font>
							</td>
						</tr>					
				<%	end if
				'業態用
				elseif Cint(agstrTblData(2,aglngCnt))<>0 and Cint(agstrTblData(3,aglngCnt))=0 then
					if Cint(agstrTblData(2,aglngCnt))<>Cint(agintOldCd) then	%>
						<tr>
							<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px" colspan="2">
								<font color="white">&nbsp;<%=agstrTblData(4,aglngCnt)%></font>
							</td>
						</tr>
				<%		agintOldCd=agstrTblData(2,aglngCnt)
					end if
				'店舗用
				else
					if Cint(agstrTblData(3,aglngCnt))<>Cint(agintOldCd) then	%>
						<tr>
							<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px" colspan="2">
								<font color="white">&nbsp;<%=agstrTblData(5,aglngCnt)%></font>
							</td>
						</tr>
				<%		agintOldCd=agstrTblData(3,aglngCnt)
					end if	
				end if 			
			end select %>
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<td width="90px" align="right"><a href="javascript:afDataSend(<%=agstrTblData(0,aglngCnt)%>,<%=agstrTblData(2,aglngCnt)%>,<%=agstrTblData(3,aglngCnt)%>);frmMeisai.submit();"><% = agstrTblData(0,aglngCnt) %></a></td>
			<td width="250px"><a href="javascript:afDataSend(<%=agstrTblData(0,aglngCnt)%>,<%=agstrTblData(2,aglngCnt)%>,<%=agstrTblData(3,aglngCnt)%>);frmMeisai.submit();"><% = agstrTblData(1,aglngCnt) %></a></td></tr>

		<%	aglngCnt = aglngCnt + 1
	Loop
	%>
		<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="0">
			<input type="hidden" name="hidSetteiTaisyo" value="<%=request("hidSetteiTaisyo")%>">
			<input type="hidden" name="hidSikibetuCd">
			<input type="hidden" name="hidGyotaiCd">
			<input type="hidden" name="hidTenpoCd">
		</form>
	</table>
	
<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	frmSelPagedata.hidRcdNumber.value=<% = agintHyoujiKensu%> * (xNum - 2);
	frmSelPagedata.submit();
}
//-->
</script>
	<%
end sub
%>


<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 新規作成  by 田村
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">検索データはありませんでした</font></strong>
		<p>
		<form action="kensaku.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: ユーザからのデータ削除時の処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 新規作成  by 田村
'************************************************************************
	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">ユーザによりデータが削除されています。<br>
		検索をやり直してください。</font></strong>
		<p>
		<form action="kensaku.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="button1">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/10/18 Rev 001 新規作成  by 田村
'************************************************************************

	'HTML作成
	%>
	<body>
		<center>
		<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
		<p>
		<form action="kensaku.asp" method="post" name="frmMeisai" target="fraList">
			<input type="submit" value="検索画面に戻る" id="button1" name="subBack">
			<input type="hidden" name="selHyoujiKensuList" value="<% = agintHyoujiKensu %>"></form></center>
	</body>
	</html>
	<%
end sub
%>
