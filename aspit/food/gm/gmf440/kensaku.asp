
<%@ Language=VBScript %>
<% Option Explicit %>
<%
'****************************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 業者食材単価マスタ管理の検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/0/26 Ver 001 版数を001とする  by 白石
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*				 : 2001/05/01 Ver 003 新単価開始日に曜日追加、入力ﾘｾｯﾄの位置変更　by 田中
'*				  : 2005/08/10 Rev5.8.10 検索条件追加に対応 by 安倍
'*                : Rev 21.10.21 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応 by 吉村
'*                : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'****************************************************************************************
%>
<%
'****************************************************************************************
' INCLUDE 
'****************************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
//チャットBOT
(function (c, n, s) {
    if (c[n] === void 0) {c['ULObject'] = n;
        c[n] = c[n] || function () {(c[n].q = c[n].q || []).push(arguments)};
        c[n].l = 1 * new Date();var e = document.createElement('script');
        e.async = 1;e.src = s + "/chatbot.js";
        var t = document.getElementsByTagName('script')[0];t.parentNode.insertBefore(e, t);}
})(window, 'ul_widget', 'https://support-widget.userlocal.jp');
ul_widget('init', { 'id': '8b8f9609164a451eb206', 'lg_id': '' });

<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//曜日名表示 Ver 003 by 田中------------------------------------------start
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.DataFrom_Year", _
					"document.frmSearch.DataFrom_Month", _
					"document.frmSearch.DataFrom_Day","Youbi" %>
	return true;
}
//--------------------------------------------------------------------end

// add-sta 2005/08/10 by H.Abe Rev5.8.10
// 単価適用区分ラジオボタン変更イベントハンドラ
function afChangeTankaTekiyouKbn(apintSel)
{
	document.frmSearch.hidTankaTekiyouKbn.value = apintSel;
}
// add-end 2005/08/10 by H.Abe Rev5.8.10
-->
</script>
</head>

<%
	Dim		agintIdx
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
%>
	<body onload="document.frmSearch.selHyoujiKensuList.focus();afGetYoubi();">
	<table width="100%" height="100%">
	<tr>
	<td align="center">
		<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
			<table width="340px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
				bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<!-- add-sta 2005/08/10 by H.Abe Rev5.8.10 -->
				<tr>
					<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px" rowspan="6">
						<font color="white">検索条件</font>
					</td>
				</tr>
<!-- add-end 2005/08/10 by H.Abe Rev5.8.10 -->
				<tr>
				<%
					call asSet_DataKensu
					
				'入力ﾘｾｯﾄの位置変更 Ver 003 by 田中----------------------------start
				%>
				<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>" width="80px">
					<input type="button" value="入力リセット" style="HEIGHT:20px; WIDTH:80px" id="reset1" name="btnReset"
						onclick="reset();afGetYoubi();">
				</td></tr>
				<%
				'-------------------------------------------------------------end
				
					call asSet_DataSiire	%>
<!-- add-sta 2005/08/10 by H.Abe Rev5.8.10 -->
				<!-- 食材コード -->
				<tr>
					<td nowrap width="90px" height="20px" bgcolor="<%=MASTER_TABLE_TITLE %>">
						<font color="white">食材コード</font>
					</td>
					<td nowrap width="250px" height="20px" bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
						<input type="text" name="txtSyokuzaiCodeFrom" maxlength="13" style="width:100px"></input>
						～
						<input type="text" name="txtSyokuzaiCodeTo" maxlength="13" style="width:100px"></input>
					</td>
				</tr>
				<!-- 食材名称 -->
				<tr>
					<td nowrap width="90px" height="20px" bgcolor="<%=MASTER_TABLE_TITLE %>">
						<font color="white">食材名称</font>
					</td>
					<td nowrap width="250px" height="20px" bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
						＊<input type="text" name="txtSyokuzaiName" style="width:200px"></input>＊
				</tr>
				<!-- 単価適用区分 -->
				<tr>
					<td nowrap width="90px" height="20px" bgcolor="<%=MASTER_TABLE_TITLE %>">
						<font color="white">単価適用区分</font>
					</td>
					<td nowrap width="250px" height="20px" bgcolor="<%=MASTER_TABLE_FIELD%>" colspan="2">
						<input type="radio" name="rdoTankaTekiyouKbn" value="0" onChange="afChangeTankaTekiyouKbn(0)">UP(率)</input>
						<input type="radio" name="rdoTankaTekiyouKbn" value="1" onChange="afChangeTankaTekiyouKbn(1)">UP金額</input>
						<input type="radio" name="rdoTankaTekiyouKbn" value="2" onChange="afChangeTankaTekiyouKbn(2)" checked>固定金額</input>
						<input type="hidden" name="hidTankaTekiyouKbn" value="2"></input>
					</td>
				</tr>
<!-- add-end 2005/08/10 by H.Abe Rev5.8.10 -->
			<%	call asSet_DataHani %>
			</table>
		</form>
    </td>
    </tr></table>
    </body>
    </html>

	<%
end sub
%>

<%
Sub asSet_DataHani()
'************************************************************************
'*  関数名　　    : Sub asSet_DataHani() 
'*  版数　　　    : 001
'*  機能概要　    : 新単価開始日データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付～システム日付
'*  更新履歴　    : 2001/03/26 Ver 001 版数を001とする  by 白石
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ

	'年始め、終わりセット
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",4,now))		'システム年 + 4年
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))	'システム年 - 1年
%>	
	<tr>
<!-- add-sta 2005/08/10 by H.Abe Rev5.8.10 -->
		<td nowrap bgcolor="<% = MASTER_TABLE_TITLE %>" width="80px">
			<font color="white">更新条件</font>
		</td>
<!-- add-end 2005/08/10 by H.Abe Rev5.8.10 -->
	   <td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新単価開始日</font>
	   </td>
	   <td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
	   <%'年Fromセット%>
			<select size="1" id="DataFrom_Year" name="DataFrom_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = DatePart("yyyy",now) then		'システム年%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
	   <%'月Fromセット%>
			<select size="1" id="DataFrom_Month" name="DataFrom_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  12
				if aplngIdx = DatePart("m",now) then	'システム月%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			月
			
	   <%'日Fromセット%>
			<select size="1" id="DataFrom_Day" name="DataFrom_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = DatePart("d",now) then	'システム日%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="Youbi"></font>
		</td>
	</tr>
	
	<%
end sub

Sub asSet_DataKensu()
'************************************************************************
'*  関数名　　    : Sub asSet_DataBunrui() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の表示件数データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：選択なし
'*  更新履歴　    : 2001/03/26 Ver 001 版数を001とする  by 白石
'************************************************************************
%>	
	<td NOWRAP WIDTH="90px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
		<font color="white">表示件数</font></td>
	<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" width="140px">
		<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="HEIGHT: 20px; WIDTH:45px">
<%				for agintIdx=5 to 25 step 5
				if agintIdx = 10 then	%>
					<option value="<%=agintIdx%>" selected><%=agintIdx%></option>
				<%else%>
					<option value="<%=agintIdx%>"><%=agintIdx%></option>
				<%end if
			next	%>
		</select>件
	</td>	
<%
end sub
Sub asSet_DataSiire()
'************************************************************************
'*  関数名　　    : Sub asSet_DataSiire() 
'*  版数　　　    : 001
'*  機能概要　    : 検索条件部の>企業データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：選択なし
'*  更新履歴　    : 2001/03/26 Ver 001 版数を001とする  by 白石
'************************************************************************
	Dim asDbKigyoCnt 
	'データベース接続
	call cfConnectDatabase

'    xStr = "SELECT M_企業仕入先.企業CD,M_企業.企業略称 FROM M_企業仕入先,M_企業 "
'    xStr = xStr & " WHERE M_企業仕入先.仕入先CD = " & Session("wk_ComCD")
'    xStr = xStr & " AND M_企業仕入先.企業CD = M_企業.企業CD "
'    xStr = xStr & " ORDER BY M_企業仕入先.企業CD "
	
	xStr = "SELECT M_企業選択.企業CD,M_企業.企業略称 " & _
		   "FROM M_企業 INNER JOIN M_企業選択 ON " & _
		   "M_企業.企業CD=M_企業選択.企業CD " & _
		   "WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD") & _
		   " ORDER BY M_企業選択.企業CD"
    
 	objRS.Open xStr,objConn
%>	
	<tr>
	   <td nowrap width="90px" height="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">企業名称</font>
	   </td>
	   <td nowrap width="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select size="1" id="DataKigyo" name="DataKigyo" style="HEIGHT:20px; WIDTH:250px">
				<option value="NOSELECT" selected>選択なし</option>
<%			asDbKigyoCnt = 0
		    DO until objRS.EOF	
				asDbKigyoCnt = asDbKigyoCnt + 1	
%>	
				<option value="<%=objRS("企業CD")%>"><%= objRS("企業略称")%></option>
<%	
			objRS.movenext
			LOOP
%>
			</select>

  	   </td>
	</tr>
<%
	'データベース接続解除
	call cfCloseDatabase
	call csInsLog(0,xStr,asDbKigyoCnt,ERR.NUMBER,ERR.DESCRIPTION,True)

end sub
%>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
