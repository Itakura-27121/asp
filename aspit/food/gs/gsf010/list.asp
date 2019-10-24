<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 入荷予定照会の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2000/01/18 Ver 001 版数を001とする  by 中本
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				 : 2001/05/01 Ver 003 入力ﾘｾｯﾄの位置変更　by 田中
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">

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
	Dim agstrTenpoMData()			'店舗Mデータ
	Dim agstrShiiresakiMData()		'仕入先Mデータ
	Dim agstrTblData()				'検索結果データ
	Dim aglngRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agblnResultFlg				'検索結果フラグ
	
	Dim aglngKigyoCd				'引継企業コード
	
	Dim aglngHyojiKensu				'検索結果表示件数
	Dim agintTenpoKubun				'ユーザー店舗の店舗区分
	Dim aglngTenpoCd				'店舗コード	
	dim agstrTenpoNm				'店舗名称
	Dim agstrFrom					'検索FROM
	Dim agstrTo						'検索To
	Dim aglngShiiresakiCd			'仕入先コード	

	Dim aglngTenpoTotalData			'店舗マスタ取得件数
	Dim aglngShiiresakiTotalData	'仕入先マスタ取得件数

	Const agSHORI_TENPO = 0			'店舗処理時
	Const agSHORI_HONBU = 1			'本部処理時
	
	'メイン
	call Main

	'仕入先検索画面、店舗検索画面を使用
	call csOpenSiireSubWin()
	call csOpenTenpoSubWin()

Sub Main()

	Dim apstrTenpoM()		'店舗区分取得用配列
	
	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = clng(Session("wk_BrcCD"))

	'ユーザー店舗CDの店舗区分を取得
	xStr ="select 店舗区分,店舗名称 From M_店舗"
	xStr = xStr & " where 企業CD = " & aglngKigyoCd & " and 店舗CD = " & aglngTenpoCd  

	agblnResultFlg = cfMkArraySearchData(xStr,aglngTotalData,apstrTenpoM,True)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_UserTenpoNM(SQL_DATA_NONE,aglngTenpoCd)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_UserTenpoNM(SQL_NG,aglngTenpoCd)
		exit sub
	end select

	'ユーザー店舗名称セット
	agintTenpoKubun = cint(apstrTenpoM(0,0))
	agstrTenpoNm = apstrTenpoM(1,0)

	call csChgSecondListValue

	'店舗マスタ、仕入先マスタを検索し、データを配列に格納
	if afSelect_TenpoM() = false then exit sub
	if afSelect_ShiiresakiM() = false then exit sub

	if agintTenpoKubun = agSHORI_HONBU then
		cgstrSecondValueNm	= "valShiiresaki"								'仕入先リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtShiiresaki"									'仕入先リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntShiiresaki"								'仕入先リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrTenpoMData,cgintFirst)						'配列セット(店舗)
		call csMoveArray(agstrShiiresakiMData,cgintSecond)					'配列セット(仕入先)
		call csMakeSecondArray(agblnResultFlg,aglngTenpoTotalData,0,0,1,2)	'Java配列セット
		call csResetSel
%>		<center>
		<body onload="document.frmSearch.selHyoujiKensuList.focus();afCommandRedraw();afGetYoubiFrom();afGetYoubiTo();csChgSecondListValue(frmSearch.selShiiresakiList,frmSearch.selTenpoList.selectedIndex,null,false,true,valShiiresaki,txtShiiresaki,cntShiiresaki);">
<%	else%>	
		<center>
		<body onload="document.frmSearch.selHyoujiKensuList.focus();afCommandRedraw();afGetYoubiFrom();afGetYoubiTo();">
<%  end if%>
	<table>
	<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidUserTenpoKubun" value="<%=agintTenpoKubun%>">
	<input type="hidden" name="hidUserTenpoCd" value="<%=aglngTenpoCd%>">
	<tr>
	<td>
		<table WIDTH="330px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
	<%	'検索結果表示件数%>
			<tr>
				<td NOWRAP WIDTH="65px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" >
				<font color="white">表示件数</font>
				</td>
				<td NOWRAP WIDTH="185px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" >
					<select id="selHyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
						<option value=5>5</option>
						<option value=10 selected>10</option>
						<option value=15>15</option>
						<option value=20>20</option>
						<option value=25>25</option>
					</select>
					<font color="black">件</font>
					<label for="chkSaiFlg">
						<INPUT type="checkbox" name="chkSaiFlg" id="chkSaiFlg" value="1">
						<font color="black">差異のみ</font>
					</label>
				</td>
				
			<%'入力ﾘｾｯﾄの位置変更 Ver 003 by 田中----------------------------------------start%>
				<td nowrap bgcolor="<% = PURCHASE_TABLE_FIELD %>" width="80px">
				
					<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" 
						name="btnReset" onclick="reset();afGetYoubiFrom();afGetYoubiTo();">
						
				</td>
			<%'-------------------------------------------------------------------------end%>
			</tr>
			
	<%	'店舗 
			call asEditHTML_TenpoM

		'対象期間From、対象期間To	
			call asSet_Taishokikan 

		'仕入先
			call asEditHTML_ShiiresakiM
	%>
		</table>
	</td>
	</tr>
	</form>
	</table>
	</form>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
Sub asEditHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 店舗CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/14 Ver 001 版数を001とする  by 中本
'************************************************************************

	Dim aplngIdx
	
	'検索結果データ表示
%>
	<tr>
		<td NOWRAP WIDTH="65px" HEIGHT="20px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" >
		<font color="white">店舗名</font>
		</td>
<%'配送部門は店舗と同じ　by yamamura 2001/08/10 ---s	
		if agintTenpoKubun = agSHORI_HONBU then	
			'本部処理の場合
%>				
			<td NOWRAP WIDTH="260px" HEIGHT="20px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="2">
				<select id="selTenpoList" name="selTenpoList" style="WIDTH:160px" onchange="csChgSecondListValue(frmSearch.selShiiresakiList,this.selectedIndex,null,false,true,valShiiresaki,txtShiiresaki,cntShiiresaki);" 
					 onfocus="csChgSecondListValue(frmSearch.selShiiresakiList,this.selectedIndex,null,false,true,valShiiresaki,txtShiiresaki,cntShiiresaki);">
<%
				call csMakeList(agstrTenpoMData,0,1,null,false,aglngTenpoTotalData)
%>
				</select>
<%				'店舗検索ボタン（店舗検索共通画面へ）%>
				<INPUT type="button" value="店舗検索" id=button1 name=btnSearchTenpo style="HEIGHT: 22px; WIDTH: 80px" onclick="csOpenTenpoSubWin('frmSearch.selTenpoList',<%=aglngKigyoCd%>)">
			</td>																				 
<%		else
			'店舗処理の場合
%>
			<td NOWRAP WIDTH="260px" HEIGHT="26px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="2">
				<%=agstrTenpoNm%>
			</td>
<%		end if%>		
	</tr>
<%
end sub
%>

<%
Sub asEditHTML_ShiiresakiM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_ShiiresakiM() 
'*  版数　　　: 001
'*  機能概要　: 仕入先CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	Dim aplngIdx	'ループカウンタ
	Dim aplngCd		'
	
	'検索結果データ表示
%>
	<tr>
		<td NOWRAP WIDTH="65px" HEIGHT="20px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" >
		<font color="white">仕入先名</font>
		</td>
		<td NOWRAP WIDTH="260px" HEIGHT="20px" bgcolor="<% = PURCHASE_TABLE_FIELD %>" colspan="2">
			<select id="selShiiresakiList" name="selShiiresakiList" style="WIDTH:160px" >
<%'配送部門は店舗と同じ　by yamamura 2001/08/10 ---s	
		if agintTenpoKubun = agSHORI_HONBU then	
%>				</select>
	<%			'仕入先検索ボタン（仕入先検索共通画面へ）%> 
				<INPUT type="button" value="仕入先検索" id=button1 name=btnSearchShiiresaki style="HEIGHT: 22px; WIDTH: 80px" onclick="csOpenSiireSubWin('frmSearch.selShiiresakiList',frmSearch.selTenpoList.value)">
	<%		else
				'店舗処理の時
				call csMakeList(agstrShiiresakiMData,0,1,null,true,aglngShiiresakiTotalData)
%>
				</select>
	<%			'仕入先検索ボタン（仕入先検索共通画面へ）%>
				<INPUT type="button" value="仕入先検索" id=button1 name=btnSearchShiiresaki style="HEIGHT: 22px; WIDTH: 80px" onclick="csOpenSiireSubWin('frmSearch.selShiiresakiList',<%=aglngTenpoCd%>)">
<%			end if %>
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
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngDateTo
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-2,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",2,now))
	aplngDateTo =  DatePart("d",dateadd("m",1,now))
	if aplngDateTo = DatePart("d",now) then
		aplngDateTo = dateadd("d",-1,dateadd("m",1,now))
	else
		aplngDateTo = dateadd("m",1,now)
	end if
	
%>	
	<tr>
		<td NOWRAP WIDTH=65px HEIGHT="40px" bgcolor="<% = PURCHASE_TABLE_TITLE %>" rowspan="2" >
		<font color="white">対象期間</font>
		</td>
		<td noWrap width="260px" HEIGHT="20px" bgcolor=<% = PURCHASE_TABLE_FIELD %> colspan="2">
	<%'年Fromセット%>
			<select id="TaishoFrom_Year" name="TaishoFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange=afGetYoubiFrom();>
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then	'システム年か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	<%'月Fromセット%>
			<select id="TaishoFrom_Month" name="TaishoFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiFrom();>
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then	'システム月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	<%'日Fromセット%>
			<select id="TaishoFrom_Day" name="TaishoFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiFrom();>
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",now) then	'システム日か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<FONT id="YoubiFrom"></FONT>&nbsp;～　
		</td>
	</tr>
	<tr>
		<td noWrap width="260px" HEIGHT="20px" bgcolor=<% = PURCHASE_TABLE_FIELD %> colspan="2">
	<%'年Toセット%>
			<select id="TaishoTo_Year" name="TaishoTo_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange=afGetYoubiTo();>
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",aplngDateTo) then	'システム日付＋1ヶ月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	<%'月Toセット%>
			<select id="TaishoTo_Month" name="TaishoTo_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiTo();>
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",aplngDateTo) then	'システム日付＋1ヶ月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	<%'日Toセット%>
			<select id="TaishoTo_Day" name="TaishoTo_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange=afGetYoubiTo();>
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",aplngDateTo) then	'システム日付＋1ヶ月か？%>
					<option value=<%=aplngIdx%> selected><%=aplngIdx%></option>
				<%else%>
					<option value=<%=aplngIdx%>><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<FONT id="YoubiTo"></FONT>
		</td>
	</tr>
<%
end sub
%>

<%
Function afSelect_TenpoM()
'************************************************************************
'*  関数名　　: Function afSelect_TenpoM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の店舗名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	afSelect_TenpoM = false

	'店舗処理時は処理を抜ける
	if agintTenpoKubun <> agSHORI_HONBU then 
		afSelect_TenpoM = true
		exit function	
	end if

	'HTML作成		
	xStr = "select 店舗CD,店舗名称 From M_店舗 where 企業CD = " & aglngKigyoCd 
	xStr = xStr & " order by 店舗CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aglngTenpoTotalData,agstrTenpoMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_TenpoNM(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_TenpoNM(SQL_NG)
		exit function
	end select

	afSelect_TenpoM = true

end Function
%>

<%
Function afSelect_ShiiresakiM()
'************************************************************************
'*  関数名　　: Function afSelect_ShiiresakiM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	afSelect_ShiiresakiM = false

'配送部門は店舗と同じ　by yamamura 2001/08/10 ---s	
	'HTML作成		
	if agintTenpoKubun = agSHORI_HONBU then 	
		'本部処理の場合
		xStr = "select M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.仕入先CD,M_企業仕入先.仕入先略称,M_店舗仕入先選択.優先順位 From "
		xStr = xStr & "M_店舗仕入先選択 INNER JOIN M_企業仕入先 on "
		xStr = xStr & "M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD and M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
		xStr = xStr & " where M_店舗仕入先選択.企業CD = " & aglngKigyoCd 
		xStr = xStr & " UNION "
		xStr = xStr & " SELECT M_店舗.店舗CD ,convert(numeric,left('1'+right( '00000000'+convert(varchar,WM_配送.店舗CD) ,8),9)),WM_配送.店舗名称,9999 "
		xStr = xStr & " from M_店舗 INNER JOIN "
		xStr = xStr & " (SELECT 企業CD,店舗CD,店舗名称,店舗区分 from M_店舗 where 店舗区分=2) WM_配送 "
		xStr = xStr & " on M_店舗.企業CD=WM_配送.企業CD and M_店舗.店舗CD<>WM_配送.店舗CD "
		xStr = xStr & " where M_店舗.企業CD = " & aglngKigyoCd 
		xStr = xStr & " order by M_店舗仕入先選択.店舗CD,M_店舗仕入先選択.優先順位,M_店舗仕入先選択.仕入先CD"
	else
		'店舗処理の場合
		xStr = "select M_店舗仕入先選択.仕入先CD,M_企業仕入先.仕入先略称,M_店舗仕入先選択.優先順位 From "
		xStr = xStr & " M_店舗仕入先選択 INNER JOIN M_企業仕入先 on "
		xStr = xStr & " M_店舗仕入先選択.企業CD = M_企業仕入先.企業CD and M_店舗仕入先選択.仕入先CD = M_企業仕入先.仕入先CD"
		xStr = xStr & " where M_店舗仕入先選択.企業CD = " & aglngKigyoCd  
		xStr = xStr & " and M_店舗仕入先選択.店舗CD = " & aglngTenpoCd  
		xStr = xStr & " UNION "
		xStr = xStr & " SELECT convert(numeric,left('1'+right( '00000000'+convert(varchar,WM_配送.店舗CD) ,8),9)),WM_配送.店舗名称,9999 "
		xStr = xStr & " from M_店舗 INNER JOIN "
		xStr = xStr & " (SELECT 企業CD,店舗CD,店舗名称,店舗区分 from M_店舗 where 店舗区分=2) WM_配送 "
		xStr = xStr & " on M_店舗.企業CD=WM_配送.企業CD and M_店舗.店舗CD<>WM_配送.店舗CD "
		xStr = xStr & " where M_店舗.企業CD = " & aglngKigyoCd 
		xStr = xStr & " and M_店舗.店舗CD = " & aglngTenpoCd  
'		xStr = xStr & " order by M_店舗仕入先選択.優先順位"
		xStr = xStr & " order by M_店舗仕入先選択.優先順位,M_店舗仕入先選択.仕入先CD"
	end if
	

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aglngShiiresakiTotalData,agstrShiiresakiMData,True)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_ShiiresakiNM(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_ShiiresakiNM(SQL_NG)
		exit function
	end select

	afSelect_ShiiresakiM = true

end function
%>

<%
Sub asErrorHTML_UserTenpoNM(apintErrorNumber,aplngTenpoCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_UserTenpoNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/22 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asUserTenpoCd_NONE_HTML(apintError,aplngTenpoCd)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=ユーザー店舗CD「" + aplngTenpoCd + "」は、他のユーザによりデータが削除されています";
		}else{
			parent.location.href="data_none.asp?xMsg=処理がタイムアウトになりました<br>時間をおいて再度実行してください";
		}
	}
	-->
	</script>
	<body onload="asUserTenpoCd_NONE_HTML(<%=apintErrorNumber%>,<% = aglngTenpoCd %>);">
	</body>
	</html>
<%	
end sub
%>

<%
Sub asErrorHTML_ShiiresakiNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_UserTenpoNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/22 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asSiireM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=仕入先関連のマスタにデータがありませんでした";
		}else{
			parent.location.href="data_none.asp?xMsg=処理がタイムアウトになりました<br>時間をおいて再度実行してください";
		}
	}
	-->
	</script>
	<body onload="asSiireM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

<%
Sub asErrorHTML_TenpoNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_TenpoNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/22 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asTenpoM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=店舗マスタにデータがありませんでした";
		}else{
			parent.location.href="data_none.asp?xMsg=処理がタイムアウトになりました<br>時間をおいて再度実行してください";
		}
	}
	-->
	</script>
	<body onload="asTenpoM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

