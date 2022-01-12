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
'*  ﾌｧｲﾙ名		    : list.asp
'*  機能概要		: 配送カレンダ（締時間）の画面を作成
'*  備考			:
'*  更新履歴　　	: 2005/03/03 Ver 001 版数を001とする  by 元野
'*                  : Rev 22.1.12 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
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
// ボタン有効化
function asEnableButtons() {
    parent.fraCommand.asEnableButtons();
}
//対象日チェック(検索ボタン押下時)
function afTaishobiChk()
{
	//妥当チェック
	<% csChkDate "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day" %>
	<% csChkDate "document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day" %>
	//大小比較チェック
	<% csDatecompare "document.frmSearch.TaishoFrom_Year","document.frmSearch.TaishoFrom_Month","document.frmSearch.TaishoFrom_Day","document.frmSearch.TaishoTo_Year","document.frmSearch.TaishoTo_Month","document.frmSearch.TaishoTo_Day" %>
	return true;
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
-->
</script>
</head>

<%
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agblnResultFlg			'検索結果フラグ
	
	Dim aglngKigyoCd			'所属企業コード
	Dim agstrUserId				'引継ﾕｰｻﾞID
	Dim agintTenpo			    '店舗ﾃﾞｰﾀ
	Dim agstrTenpoNm		    '店舗	
	Dim agintHyoujiKensu		'表示件数
	Dim agstrFrom				'検索FROM
	Dim agstrTo					'検索To
	Dim agstrCenterMTbl()		'配送センター格納用配列
	Dim agintCenterCnt			'配送センター検索数
	Dim agbooCenterRes			'配送センター検索結果
	Dim agstrPatternMTbl()		'配送パターン格納用配列
	Dim agintPatternCnt			'配送パターン検索数
	Dim agbooPatternRes			'配送パターン検索結果
	Dim agintKidouFlg			'店舗区分【3:本部 4:店舗】
	
	'メイン
	call Main
	
Sub Main()

	Dim apintIndx
	
	'セッションチェック
	if not cfSessionChk then exit sub

'	agintKidouFlg = 0			
	aglngKigyoCd = session("wk_comcd")	'企業CD
	agintTenpo   = session("wk_BrcCD")	'店舗CD
	agstrTenpoNm = Session("wk_BrcName")
	
	agintHyoujiKensu = Request("selKensu")
	agstrUserId  = Session("LogonID")
			
	'本部起動【3:本部 4:店舗】
	agintKidouFlg=Session("wk_ComType")

	'検索条件の配送センター取得
	if afGetCenter = false then
		exit sub
	end if

	'検索条件の配送センターパターン取得
	if afGetPattern = false then
		exit sub
	end if

	'本部時のみ親子コンボ作成
	if agintKidouFlg = 3 then
		
		cgstrSecondValueNm	= "valPattern"									'リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtPattern"									'リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntPattern"									'リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrCenterMTbl,cgintFirst)						'配列セット(センター)
		call csMoveArray(agstrPatternMTbl,cgintSecond)						'配列セット(パターン)
		call csMakeSecondArray(agbooPatternRes,agintCenterCnt,0,0,1,2)		'Java配列セット
		call csResetSel
								
		call csChgSecondListValue()
		
	end if

%>
	<center>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();afGetYoubiFrom();afGetYoubiTo();
	              if(<%=cint(agintKidouFlg)%>==3){csChgSecondListValue(
				  frmSearch.selPatternList,frmSearch.selCenterList.selectedIndex,0,false,true,valPattern,txtPattern,cntPattern)};">
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	
	<p>
	<table WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<%	'検索結果表示件数%>
		<tr>
			<td NOWRAP WIDTH="20%" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="*" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
				<tr>
					<td width="70%">
				<select size="1" name="selHyoujiKensuList" style="WIDTH:45px" onchange="asSetCookie(frmSearch.selHyoujiKensuList.value);">
		<%		for apintIndx=5 to 25 step 5
					if apintIndx=cint(agintHyoujiKensu) then
		%>
						<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
		<%			else%>
						<option value="<%=apintIndx%>"><%=apintIndx%></option>
		<%			end if
				next%>
				</select>
				<font color="black">件</font>
			</td>
			<td width="30%">
				<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="resClear" onclick="Javascript:reset();">
			</td>
		</tr>
			</table>
		</td>
	</tr>
<%	if agintKidouFlg = 3 then	'本部起動時
		'配送センター名 %>
		<tr HEIGHT="20px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送部門名</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selCenterList" style="WIDTH:100%"
				 onchange="csChgSecondListValue(
				 frmSearch.selPatternList,frmSearch.selCenterList.selectedIndex,0,false,true,valPattern,txtPattern,cntPattern);">
						<%call csMakeList(agstrCenterMTbl,0,1,0,false,agintCenterCnt)%>
				</select>
<%	else%>
			<input type="hidden" name="selCenterList" value="<%=agintTenpo%>">			
		</tr>
<%	end if%>
		<tr HEIGHT="20px" >
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送パターン</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selPatternList" style="WIDTH:100%">
				<%if agintKidouFlg = 4 then	'店舗起動時
					call csMakeList(agstrPatternMTbl,1,2,0,TRUE,agintPatternCnt)
				end if%>	
				</select>
		</tr>
<%	
	'対象期間From、対象期間To	
		call asSet_Taishokikan 
%>
		<tr height="26px">
			<td NOWRAP  bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">検索条件</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" value="0" name="rdoJoken" checked>配送
				<input type="radio" value="1" name="rdoJoken">締時間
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
Sub asSet_Taishokikan()
'************************************************************************
'*  関数名　　: Sub asSet_Taishokikan() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の対象期間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: デフォルト値：システム日付～システム日付の1ヶ月後
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",0,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))
%>	
	<tr HEIGHT="20px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="2">
		<font color="white">対象期間</font>
		</td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
	<%'年Fromセット%>
			<select id="TaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	<%'月Fromセット%>
			<select id="TaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	<%'日Fromセット%>
			<select id="TaishoFrom_Day" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiFrom();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",now) then	'システム日か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="YoubiFrom"></font>&nbsp;～　
		</td>
	</tr>
	<tr>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
	<%'年Toセット%>
			<select id="TaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",dateadd("d",-1,dateadd("m",1,now))) then	'システム日付＋1ヶ月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	<%'月Toセット%>
			<select id="TaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",dateadd("d",-1,dateadd("m",1,now))) then	'システム日付＋1ヶ月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	<%'日Toセット%>
			<select id="TaishoTo_Day" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubiTo();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",dateadd("d",-1,dateadd("m",1,now))) then	'システム日付＋1ヶ月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="YoubiTo"></font>
		</td>
	</tr>
<%
end sub
%>

<%
function afGetCenter()
'************************************************************************
'*  関数名　　: function afGetCenter() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の配送センターデータ取得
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
'*  機能概要　: 検索条件の配送パターンデータ取得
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
	case SQL_SUCCESS	
	'正常
	case SQL_NG
	'エラー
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
		case SQL_DATA_DEL
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case SQL_DATA_NONE
			apstrMsg = "検索データがありませんでした"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
%>
<script language="javascript">
<!--
    asEnableButtons();
    //-->
</script>
<%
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