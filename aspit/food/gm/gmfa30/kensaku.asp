<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/01/23 Ver 001 版数を001とする  by 山村
'*          　    : 2016/08/04 No.16_042 表示件数に「100、300」追加 by 佐藤
'************************************************************************
%>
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

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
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
//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisyo_Year", _
					"document.frmKensaku.Taisyo_Month", _
					"document.frmKensaku.Taisyo_Day","Youbi" %>
	return true;
}	
//対象日チェック
function afTaisyobiChk()
{	
	//システム日付以降はエラー
	if (afNengetuChk()){return true;}else{return false;};
	<%csChkDate "parent.fraKensaku.frmKensaku.Taisyo_Year","parent.fraKensaku.frmKensaku.Taisyo_Month","parent.fraKensaku.frmKensaku.Taisyo_Day"%>	 
	return true;
}
//年月チェック(検索ボタン押下時)
function afNengetuChk()
{
	var xDate;
	var xMonth = document.frmKensaku.Taisyo_Month.value;
	var xDay = document.frmKensaku.Taisyo_Day.value;
		
	xDate = document.frmKensaku.Taisyo_Year.value ;
	//月のフォーマット
	if (xMonth.length == 1){
		xDate = xDate + "0" + xMonth;
	}else{
		xDate = xDate + xMonth;
	}
	//日のフォーマット
	if (xDay.length == 1){
		xDate = xDate + "0" + xDay;
	}else{
		xDate = xDate + xDay;
	}
	//システム月以後はエラー
	if (frmKensaku.hidDate.value<xDate){
		alert("未来データの入力できません");
		return false;
	}
	return true;
}
//-->
</script>

<%
'変数宣言
Dim agstrDaibunruiDataTbl()		'大分類名保存配列
Dim agintDaibunruiDataCnt		'大分類名保存配列・件数
Dim agstrTenpoDataTbl()			'店舗保存配列
Dim agintTenpoDataCnt			'店舗保存配列・件数
Dim agstrGyotaiDataTbl()		'業態保存配列
Dim agintGyotaiDataCnt			'業態保存配列・件数
Dim agstrSessionID				'セッションID
Dim agstrUserId					'ﾕｰｻﾞID
Dim aglngKigyoCd				'企業CD
Dim aglngTenpoCd				'店舗CD
Dim agstrTenpoNm				'店舗名称
Dim agintKbn					'使用食材選択単位

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
	agstrUserId  = Session("LogonID")
	agstrSessionID	= session.SessionID
			
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		exit sub
	end if

	'検索条件の業態データ取得
	if Not (afGetGyotai()) then
		exit sub
	end if
	
	'検索条件の大分類データ取得
	if Not (afGetDaibunrui()) then
		exit sub
	end if

	'検索条件の使用食材設定単位データ取得
	if Not (afGetKbn()) then
		exit sub
	end if
	
	'HTML作成
	call asMakeHTML

End Sub
%>


<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 

	afGetTenpo= false
	
		'店舗マスタ取得
		xSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY 店舗CD"

	select case cfMkArraySearchData(xSql,agintTenpoDataCnt,agstrTenpoDataTbl,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select
	
	afGetTenpo= true
	
End function
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 

	afGetGyotai= false
	
		'業態マスタからデータ取得
		xSql = "SELECT 業態CD,業態名称 " _
			 & "FROM M_業態 " _
			 & "WHERE 企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY 業態CD"

	select case cfMkArraySearchData(xSql,agintGyotaiDataCnt,agstrGyotaiDataTbl,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	end select
	
	afGetGyotai= true
	
End function
%>

<%
function afGetKbn()
'************************************************************************
'*  関数名　　: afGetKbn() 
'*  版数　　　: 001
'*  機能概要　: 使用食材設定単位取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/26 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xTemp()
Dim xCnt

	afGetKbn = false
	
	xSql = "SELECT 使用食材設定区分 FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCd
	
	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		agintKbn = xTemp(0,0)
	end select

	afGetKbn = true
	
End function
%>

<%
function afGetDaibunrui()
'************************************************************************
'*  関数名　　: function afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetDaibunrui = false
	
	xSql = "SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 大分類CD"
	
	select case cfMkArraySearchData(xSql,agintDaibunruiDataCnt,agstrDaibunruiDataTbl,false)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS
		
	end select

	afGetDaibunrui = true
	
End function
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業側起動時HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'*          　: 2016/08/04 No.16_042 表示件数に「100、300」追加 by 佐藤
'************************************************************************
Dim xIdx

	call afInnerHTMLV()
	call csOpenTenpoSubWin()
%>
<!--HTML本文開始-->
<body onUnload="asWindowChk();" onload="afGetYoubi();afInnerHTML(<%=agintKbn%>);">

	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	<table height="100%" width="100%" align="center">
		<tr><td>
		<!--検索条件-->
		<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
		<!--表示件数-->
		<tr>
			<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font></td>
			<td NOWRAP WIDTH="220px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select name="selKensu" style="WIDTH:55px">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
                    <option value="100">100</option>
                    <option value="300">300</option>
				</select>件</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" align="center">
				<input type="button" value="入力リセット" style="WIDTH: 90px" name="resClear" onclick="reset();afInnerHTML(<%=agintKbn%>);afGetYoubi();">
<%	select case agintKbn
	case "9"
%>			</td></tr>
		<tr>
			<td WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>" rowspan="1" nowrap>
				<font color="white">検索条件</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
				<input type="radio" value="0" name="rdoJyoken" onclick="frmCopy.hidJoken.value=0;afInnerHTML(0);" checked>業態
				<input type="radio" value="1" name="rdoJyoken" onclick="frmCopy.hidJoken.value=1;afInnerHTML(1);">店舗</td></tr>		
<%	case else	%>
				<input type="hidden" value="<%=agintKbn%>" name="rdoJyoken" ></td></tr>
<%	end select	%>
		
		<!--名称-->
		<tr height="24px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" nowrap>
				<font color="white" id="Meisyo">業態名</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="1">
			<div id="idMeisyo"></div></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="1">
			<div id="idTenpoKensaku"></div></td></tr>
		<!--大分類名-->
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
				<font color="white">大分類名</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
				<select name="selDaibunrui" style="WIDTH: 220px">
					<%call csMakeList(agstrDaibunruiDataTbl,0,1,null,true,agintDaibunruiDataCnt)%>
				</select></td></tr>
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" height="10px" nowrap>
				<font color="white">更新登録日</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" width="230px" height="10px" nowrap>
			<select size="1" name="Taisyo_Year" style="HEIGHT: 15px; WIDTH: 55px" onclick="afGetYoubi();">
				<option value="0">　</option>
			<%for xIdx = cint(year(now)) - URIAGE_YEARRANGE to year(now)%>	
				<%if xIdx = year(now) then%>
				<option value="<% = xIdx %>" selected><%=xIdx%></option>
				<%else%>
				<option value="<% = xIdx %>"><%=xIdx%></option>
				<%end if%>
			<%next%></select>年
			<select size="1" name="Taisyo_Month" style="HEIGHT: 15px; WIDTH: 40px" onclick="afGetYoubi();">
				<option value="0">　</option>
			<%for xIdx = 1 to 12%>
				<%if xIdx = Month(now) then%>
				<option value="<% = xIdx %>" selected><%=xIdx%></option>
				<%else%>
				<option value="<% = xIdx %>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select>月
			<select size="1" name="Taisyo_Day" style="HEIGHT: 15px; WIDTH: 40px" onclick="afGetYoubi();">
				<option value="0">　</option>
			<%for xIdx = 1 to 31%>
				<%if xIdx = Day(now) then%>
				<option value="<% = xIdx %>" selected><%=xIdx%></option>
				<%else%>
				<option value="<% = xIdx %>"><%=xIdx%></option>
				<%end if%>
			<%next%>
			</select>日<font id="Youbi"></font>
			</td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="button" value="指定なし" name="btnSearchblank" style="HEIGHT: 22px; WIDTH: 90px" onclick="document.frmKensaku.Taisyo_Year.value=0;
							 document.frmKensaku.Taisyo_Month.value=0;
							 document.frmKensaku.Taisyo_Day.value=0;afGetYoubi();">
			</td>
		</tr>
		<!--食材コード-->
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
				<font color="white">食材コード</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
				<input type="text" name="txtShokuzaiCD_F" style="ime-mode:disabled;HEIGHT: 20px; WIDTH: 100px;text-align:right" maxlength="13">
				～
				<input type="text" name="txtShokuzaiCD_T" style="ime-mode:disabled;HEIGHT: 20px; WIDTH: 100px;text-align:right" maxlength="13">
			</td>
		</tr>
		<!--食材名-->
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
				<font color="white">食材名</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
				＊
				<input type="text" name="txtShokuzaiNM" style="HEIGHT: 20px; WIDTH: 250px;" maxlength="50">
				＊
			</td>
		</tr>
		</table>	
		<input type="hidden" name="hidKensakuHoukou" value="0">
		<input type="hidden" name="hidRcdNumber" value="0">
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidDate" value="<%=cstr(YEAR(NOW)) & CSTR(MONTH(NOW)) & CSTR(DAY(NOW))%>">
	</form>
	<form action="copy.asp" method="POST" name="frmCopy" target="fraCopy" onsubmit="return false">
		<input type="hidden" name="hidJoken" value="<%=agintKbn%>"></form>
		</td>
		</tr>
		</table>	
		
</body>
</html>
<%

End Sub


function afInnerHTMLV()
'************************************************************************
'*  関数名　　: function afInnerHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業側起動時innerHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--
function afInnerHTML(xFlg)
{
	var xjHTML = "";
	//xFlg=1 店舗
	//xFlg=0 業態
	
	if(xFlg==1){		
		//店舗選択時イベント	
		Meisyo.innerHTML='店舗名';
		xjHTML = "<select name='selTenpoList' style='WIDTH:220px'>"
<%	for xIdx = 0 to agintTenpoDataCnt-1	%>
		xjHTML = xjHTML + "<option value='<%=agstrTenpoDataTbl(0,xIdx)%>'><%=agstrTenpoDataTbl(1,xIdx)%></option>"
<%	Next	%>
		xjHTML = xjHTML + "</select>"
		idMeisyo.innerHTML = xjHTML;	
		//店舗検索
		xjHTML = "<INPUT type='button' value='店舗検索' name='btnSearchTenpo' style='HEIGHT: 22px; WIDTH: 90px' "
		xjHTML = xjHTML + "onclick=csOpenTenpoSubWin('frmKensaku.selTenpoList',<%=aglngKigyoCd%>);>"
		idTenpoKensaku.innerHTML = xjHTML;
	}else{
		//業態選択時イベント
		Meisyo.innerHTML='業態名';
		xjHTML = "<select name='selTenpoList' style='WIDTH:220px'>"
<%	for xIdx = 0 to agintGyotaiDataCnt-1	%>
		xjHTML = xjHTML + "<option value='<%=agstrGyotaiDataTbl(0,xIdx)%>'><%=agstrGyotaiDataTbl(1,xIdx)%></option>"
<%	Next	%>
		xjHTML = xjHTML + "</select>"
		idMeisyo.innerHTML = xjHTML;	
		//業態検索削除
		xjHTML = "　";
		idTenpoKensaku.innerHTML = xjHTML;
	}	
}
//-->
</script>
<%
end function
%>

<%
Sub asErrorHTML(pErrCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<script Language="JavaScript">
<!--
function GotoError()
{
	top.location.href = "error.asp?errorCd=<% = pErrCd %>";
}
//-->
</script>
<body OnLoad="GotoError();"></body>
<%
End Sub
%>