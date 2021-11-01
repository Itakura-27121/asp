<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : command.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/21 Ver 001 版数を001とする  by山本
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : 2008/03/19 rev 8.3.19 自社仕入先CDでのソート機能追加 by 大庭
'*              : 2019/04/08 rev 19.4.8 No.18_015 軽減税率対応(s-57) by 川浪
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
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
<link rel="StyleSheet" type="text/css" href="<% = Buying_StyleSheet %>">
</head>

<script language="javascript">
<!--

	history.forward(); 

var subWin;

function asCloseSubwin()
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

//仕入先選択ｻﾌﾞｳｨﾝﾄﾞｳOPEN
function asOpenSiireSubWin(vstrShiire,vSortFlg){
	var url
	var option
	
	url = './subwin_shiire/shiire_search.asp?selShiire=' + vstrShiire + '&hidSort=' + vSortFlg;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//クッキーに保存
function asSetCookie(){

	//表示件数
	csSetCookie("DefaultKensu",frmSearch.selHyoujiKensu.value);

	//優先出力コード	
	csSetCookie("DefaultSort",frmSearch.hidSort.value);

}

//クッキーよりデフォルト値取得
function asGetCookie(){

	//表示件数
	var xKensu = csGetCookie("DefaultKensu");
	if (xKensu != ""){
		frmSearch.selHyoujiKensu.value = xKensu;
	}	

	//優先出力コード
	var xSort = csGetCookie("DefaultSort");
	if (xSort != ""){
		frmSearch.rdoSort[xSort].checked = true;
		frmSearch.hidSort.value = xSort;
	}

}

-->
</script>

<%	
	Dim aglngIdx				'カウンタ
    Dim agintKigyoCd            '企業コード
    Dim xSql					'SQL文
	Dim xArray()				'配列名
	Dim aglngRecCnt    
	Dim agstrErrStr				'エラーメッセージ用
	
	agintKigyoCd=Session("wk_ComCD")
	
	'クッキー関数の呼び出し
	Call csSetCookie
	Call csGetCookie

    call Main
 
Sub Main()
    
	xSql = " SELECT 仕入先CD, 仕入先略称" 
    xSql = xSql & " FROM M_企業仕入先 "
    xSql = xSql & " Where 企業CD =" & agintKigyoCd
    xSql = xSql & " and 残高管理区分=1"

	'自社仕入先CDがあれば、自社仕入先CD優先にてソート
	xSql = xSql & " order by "
	xSql = xSql & " case when 自社仕入先CD is null or 自社仕入先CD = '' "
	xSql = xSql & "   then right('0000000' + convert(varchar,仕入先CD),8) "
	xSql = xSql & "   else case when isnumeric(自社仕入先CD)=0"
	xSql = xSql & "          then 自社仕入先CD "
	xSql = xSql & "          else right('0000000' + convert(varchar, 自社仕入先CD),8) end"
	xSql = xSql & " end"

    select case cfMkArraySearchData(xSql,aglngRecCnt,xArray,true)
        case SQL_DATA_NONE
            agstrErrStr = "マスタに必要なデータがありません(企業仕入先マスタ)"
            call asDatanone_HTML()
        case SQL_NG
            agstrErrStr = "データベースエラー(管理者に問い合わせてください)"
            call csOutputLogTxt(err.number, "Main(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gkf070")
            call asErr_HTML()
        case else
            call asCreate_HTML
    end select 

end sub

%>

<%
Sub asCreate_HTML()
%>


<body onunload="asCloseSubwin();" onload="asGetCookie();">
    
	<form action="javascript:void(0);" method="POST" name="frmSearch" target="fraMeisai">
		<input type="hidden" name="hidPhase" value=0>
		<input type="hidden" name="hidDenpyouNo">
		<input type="hidden" name="hidSelected">
		
		<table width="490px" border=1 cellspacing=1 cellpadding=0 bordercolor=<% = Buying_TABLE_BORDERCOLOR %> 
			bordercolordark=<% = Buying_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = Buying_TABLE_BORDERCOLORLIGHT %>>
			<TR height="25px">
	<!--表示件数-->			
				<td WIDTH=90px align=left bgcolor=<% = Buying_TABLE_TITLE %>>
					<FONT color=white>表示件数</FONT>
				</td>
				<td bgcolor="<% = Buying_TABLE_FIELD %>" WIDTH=300px >
					<select name="selHyoujiKensu" size="1" style="WIDTH:50px">	
					    <option value=5>5</option>
					    <option value=10 selected>10</option>
					    <option value=15>15</option>
					    <option value=20>20</option>
					    <option value=25>25</option>
					</select>
					<font color=black>件</font>
				</td>
	<!--リセット-->            
				<td align=center WIDTH=90px bgcolor="<% = Buying_TABLE_FIELD %>">
					<INPUT type="button" value="入力リセット" style="width:90%" id=btnClear name=rstClear onclick="reset();asGetCookie();asCloseSubwin();" >
				</td>
			</TR>
	<!--仕入先名-->
			<tr> 
				<td bgcolor="<% = Buying_TABLE_TITLE %>" ><font color="white">仕入先名</font></td>
				<td noWrap  bgcolor=<% = Buying_TABLE_FIELD %> align=left>
				<%
				    '仕入先名セット
					call asSetShiire
				%>
				</td>
				<td bgcolor="<% = Buying_TABLE_FIELD %>" align=center  >
				<input type="button" name="btnSearch" value="仕入先検索" style="width:90%"
				      onclick="asOpenSiireSubWin('frmSearch.selShiiresaki',frmSearch.hidSort.value);">
				</td>
			</tr>
	<!--支払年月-->
			<tr height="25px"> 
				<td width="70px" align="left" bgcolor="<% = Buying_TABLE_TITLE %>">
					<font color="white">支払年月</font>
				</td>
				<%
					'支払年月セット
					call asSetShiharai
			    %>
			</tr>
	<!--伝票番号-->
			<TR height="25px"> 
				<td NOWRAP  align="left" bgcolor="<% = Buying_TABLE_TITLE %>">
					<font color="white">伝票番号</font>
				</td>
		        <td nowrap bgcolor="<% = Buying_TABLE_FIELD %>"  colspan="2">
		            <input type="text" name="txtDenpyouNo" style=" width:70px" onfocus="this.focus();" maxlength="8">
		        </td>    
			</tr>
	<!--優先出力コード-->
			<TR height="25px"> 
				<td NOWRAP align="left" bgcolor="<% = Buying_TABLE_TITLE %>">
					<font color="white">優先出力コード</font>
				</td>
		        <td nowrap bgcolor="<% = Buying_TABLE_FIELD %>"  colspan="2">
		            <input type="radio" name="rdoSort" value="0" onclick="hidSort.value=0;" checked>仕入先コード&nbsp;&nbsp;
		            <input type="radio" name="rdoSort" value="1" onclick="hidSort.value=1;">自社仕入先コード
					<input type="hidden" name="hidSort" value="0">
		        </td>    
			</tr>			
		</table>
	</form>
</body>
</html>
<%
end sub
%>


<%
Sub asSetShiharai()
'************************************************************************
'*  関数名　　: Sub asSet_Shiharai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の支払日データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
	dim apstrYear_First		'年始め
	dim apstrYear_Last		'年終わり
    dim apstrYear_Now       '現在の年
    dim apstrMonth_Now      '現在の月
    dim apstrDay_Now        '現在の日
	
	'年月日セット
	apstrYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	apstrYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
    apstrYear_Now = DatePart("yyyy",now)
    apstrMonth_Now = DatePart("m",now)
    apstrDay_Now = DatePart("d",now)

%>	
	<td noWrap  HEIGHT="26px" bgcolor=<% = Buying_TABLE_FIELD %> align="left" colspan="2">
		<select size="1" id="Hattyubi_Year" name="selShiharaibi_Year" style="HEIGHT: 22px; WIDTH: 55px">
		<%
		for aglngIdx = apstrYear_First to  apstrYear_Last
			if cstr(aglngIdx) = cstr(apstrYear_Now) then
		%>
			    <option selected value="<%=aglngIdx%>"><%=aglngIdx%></option>
		<%
		    else
		%>        
		        <option value=<%=aglngIdx%>><%=aglngIdx%></option>
		<%
		    end if
		next 
		%>
		</select>
		<label>年</label>
<%
	'月セット
%>
		<select size="1" id="Hattyubi_Month" name="selShiharaibi_Month" style="HEIGHT: 22px; WIDTH: 40px">
		<%
		for aglngIdx = 1 to  12
			if cstr(aglngIdx) = cstr(apstrMonth_Now) then
		%>
			    <option selected value="<%=aglngIdx%>"><%=aglngIdx%></option>
		<%
		    else
		%>        
		        <option value="<%=aglngIdx%>"><%=aglngIdx%></option>
		<%
		    end if
		next 
		%>
		</select>
		<label>月</label>
	</td>
<%
end sub
%>

<%
Sub asSetShiire()
'************************************************************************
'*  関数名　　: Sub asSetShiire() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/02/21 Ver 001 版数を001とする  by 山本
'*            :  2019/04/08 rev 19.4.8 No.18_015 軽減税率対応(s-57) by 川浪
'************************************************************************

  Dim aplngIdx
%>	

		<select size="3" id="Shiiresaki" name="selShiiresaki" multiple style="WIDTH: 100%">
		<option selected value=0>全ての仕入先</option>
		<%
		for aplngIdx = 0 to clng(ubound(xArray,2))
		%>
		        <option value="<%=xArray(0,aplngIdx)%>"><%=xArray(1,aplngIdx)%></option>
		<%
		next 
		%>
		</select>
		<input type="hidden" name="hidLastShiharaiCd" value="<%=xArray(0,clng(ubound(xArray,2)))%>">

<%
end sub
%>

<%
Sub asDatanone_HTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: データなしHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoDataNone()
	{
		top.location.href = "Data_none.asp?errMsg=<% = agstrErrStr %>" 
	}
	-->
	</script>
	<body OnLoad="GotoDataNone();"></body>

<%
End Sub
%>

<%
Sub asErr_HTML()
'************************************************************************
'*  関数名　　: Sub asErr_HTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "Data_none.asp?errMsg=<% = agstrErrStr %>"
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>

<%
End Sub
%>

