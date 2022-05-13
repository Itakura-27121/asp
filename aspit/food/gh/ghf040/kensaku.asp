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
'*  版数　　　　　: 002
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  更新履歴　　　: 2001/04/17 Ver 002 METAﾀｸﾞの位置変更  by 林田
'*  更新履歴　　　: 2005/07/21 Rev 5.7.21 科目指定対応,表示順,表示件数  by 山村
'*                : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//食材の未選択チェック
function afShokuzaiChk(){
    if (parent.fraCommand.afIsEnabled(parent.fraCommand.document.imgKensaku)){
	    if (parent.fraKensaku.document.frmKensaku.hidShokuzaiCd.value == "") {
		    alert("食材を選択してください");
		    return false;
	    }else{
		    //日付の妥当性チェック
		    <% csChkDate "document.frmKensaku.Taisho_Year","document.frmKensaku.Taisho_Month","document.frmKensaku.Taisho_Day" %>
		    frmKensaku.hidKamokuNm.value=frmKensaku.selKamoku[frmKensaku.selKamoku.selectedIndex].text;
		    if (frmKensaku.selKamoku.value!=0){
			    if (confirm("科目 【" + frmKensaku.hidKamokuNm.value + "】 が指定されていますが、よろしいですか？")==false){
				    return false;
			    }
		    }	
		    parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
		    parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
		    parent.fraCommand.document.imgKensaku.setAttribute("disabled", true);
		    parent.fraCommand.document.imgKoushin.setAttribute("disabled", true);
		    frmKensaku.submit();
        
	    }
    }else{
        return false;
    }

}


//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisho_Year","document.frmKensaku.Taisho_Month","document.frmKensaku.Taisho_Day","YoubiFrom" %>
    return true;
}


//サブウィンドウから食材名表示 
function afSyokuzaiNmSet(aplngCode,aplngNM,aplngShiireCd,aplngGyoshokuCd)
{
	parent.fraKensaku.document.frmKensaku.hidShokuzaiCd.value	= aplngCode;
	parent.fraKensaku.document.frmKensaku.hidShokuzaiNm.value	= aplngNM;
	parent.fraKensaku.document.frmKensaku.hidGyoshokuCd.value	= aplngGyoshokuCd;
	parent.fraKensaku.fntShokuzai.innerText	= aplngNM;
	
	return true;
}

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
//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}
//デフォルト表示順設定
function asSetKensu()
{
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;
}
//-->

</script>
</head>

<%
	call csGetCookie
	call csSetCookie
	
'変数宣言
Dim aglngKigyoCd			'所属企業コード
Dim agstrShiireDataTbl()	'仕入名保存配列
Dim agintShiireDataCnt		'仕入名保存配列・件数
Dim agintError				'エラー処理コード
'Dim i						'カウンタ
Dim agstrSysDate			'システム日付
Dim agstrSql				'SQL文
Dim agstrKirikaeJikan		'発注日切替時間
Dim apKamokuCnt
Dim apstrKamokuTbl()

	call asMain()
	
	call csOpenSiireSubWin()
	call csOpenSyokuzaiSubWin()
	
	'DB接続解除
	call cfCloseDatabase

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
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'DB接続
	if Not(cfConnectDatabase) then 
		agintError=99
		call asErrorHTML
		exit sub
	end if

	aglngKigyoCd = Session("wk_ComCD")	'企業CD

	'検索条件の仕入先データ取得
	if Not(afGetShiire()) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の科目データ取得
	if Not(afGetKamoku()) then
		call asErrorHTML
		exit sub
	end if

	'コントロールマスタのデータ取得
'	if Not (afGetCtrData()) then
'		call asErrorHTML
'		exit sub
'	end if
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintDate
Dim apintYear
Dim apintMonth


	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",now)
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
	
'*** UPD-START By Yamaguchi SYSDATE + 1 2001/05/27 ***
	apintYear=DatePart("yyyy",now + 1)			'当年
	apintMonth=DatePart("m",now + 1)			'当月
	apintDate=DatePart("d",now + 1)'cint(right(agstrSysDate,2))	'月末日
'*** UPD-END ***


%>
<!--HTML本文開始-->
<body onload="asSetKensu();frmKensaku.Taisho_Year.focus();afGetYoubi();parent.fraKensaku.fntShokuzai.innerText='';" onUnload="asCloseSubwin();">
	
	<!--検索条件ヘッダ-->
	<table align=center height="100%" width="100%">
	<tr><td>
	<form action="shokuzaidata.asp" method="post" name="frmKensaku" target="fraShokuzai" onsubmit="return false">

		<!--検索条件-->
		<table WIDTH="390px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center"
			bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
			bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" 
			bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<!--納品日-->
		<tr height="22px">
			<td width="70px" align="left" bgcolor="<% = ORDER_TABLE_TITLE %>">
				<font color="white">表示件数</font></td>
			<td align="left" bgcolor="<% = ORDER_TABLE_FIELD %>" WIDTH="230px">
				<select size="1" id="selKensu" name="selKensu" style="HEIGHT: 22px; WIDTH: 50x" onchange="asSetDispCnt(this.value)">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
				<option value="42">42</option>
				<option value="50">50</option>
				<option value="100">100</option>
				</select><font color="black">件</font></td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" align=center>
				<INPUT type="button" style="WIDTH: 100%" name=btnReset value="入力リセット" 
					onclick="reset();asCloseSubwin();afGetYoubi();parent.fraKensaku.fntShokuzai.innerText='';"></td></tr>
		<tr height="22px">
			<TD bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<FONT color="white">納品日</FONT></TD>
			<td noWrap HEIGHT="20px" bgcolor=<% = ORDER_TABLE_FIELD %> colspan="2">
				
				<!--年From-->
				<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px" 
				onChange="asCloseSubwin();afGetYoubi();parent.fraKensaku.fntShokuzai.innerText='';frmKensaku.hidShokuzaiCd.value='';">
				<%
				for aplngIdx = aplngYear_First to  aplngYear_Last
					if aplngIdx = apintYear then	'システム年か？%>
						<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
					end if			
				next 
				%>
				</select>年
				
				<!--月From-->
				<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px" 
				onChange="asCloseSubwin();afGetYoubi();parent.fraKensaku.fntShokuzai.innerText='';frmKensaku.hidShokuzaiCd.value='';">
				<%
				for aplngIdx = 1 to  12
			
					if aplngIdx = apintMonth then	'システム月か？%>
						<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if
				next 
				%>
				</select>月
				
				<!--日From-->
				<select size="1" name="Taisho_Day" style="HEIGHT: 20px; WIDTH: 40px" 
				onChange="asCloseSubwin();afGetYoubi();parent.fraKensaku.fntShokuzai.innerText='';frmKensaku.hidShokuzaiCd.value='';">
				<%
				for aplngIdx = 1 to  31
					if aplngIdx = apintDate then	%>
						<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
					<%else%>
						<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
					end if			
				next 
				%>
				</select>日
				<FONT id="YoubiFrom"></FONT></td></tr>
		<!--仕入先データ-->
		<tr height="22px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<font color="white">仕入先名</font></td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" nowrap>
				<SELECT name="selShiire" style="WIDTH: 100%" 
				onchange="asCloseSubwin();parent.fraKensaku.fntShokuzai.innerText='';
						  frmKensaku.hidShokuzaiCd.value='';">
				<%call csMakeList(agstrShiireDataTbl,0,1,null,false,agintShiireDataCnt)%>
				</SELECT>
			</td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" align=center WIDTH="90px">
				<INPUT type="button" value="仕入先検索" name=btnSearchShiiresaki style="WIDTH: 100%" 
					onclick="asCloseSubwin();csOpenSiireSubWin('frmKensaku.selShiire',null);">
			</td>
		</tr>
		<tr height="22px">
			<TD bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<FONT color="white">科目指定</FONT></TD>
			<TD bgcolor=<% = ORDER_TABLE_FIELD %> align="left" colspan="2">
				<select name="selKamoku" style="WIDTH: 221px">
				<option value="0">指定なし</option>
				<%call csMakeList(apstrKamokuTbl,0,1,null,false,apKamokuCnt)%>
				</select></td></tr>
		<!--食材名称-->
		<tr height="22px">
			<TD bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<FONT color="white">食材名</FONT></TD>
			<TD  bgcolor=<% = ORDER_TABLE_FIELD %>>
				&nbsp;<FONT id="fntShokuzai"></FONT></TD>
			<TD  bgcolor=<% = ORDER_TABLE_FIELD %> align=center WIDTH="90px">
				<INPUT type="button" value="食材検索" name=btnSearchShokuzai style="WIDTH: 100%" 
					onclick="csOpenSyokuzaiSubWin(
					frmKensaku.selShiire.value,frmKensaku.Taisho_Year.value,frmKensaku.Taisho_Month.value,frmKensaku.Taisho_Day.value,
					'parent.opener.afSyokuzaiNmSet(apstrSyoCd,apstrSyoNm,apstrShiireCd,apstrGyoshokuCd)',0);"></TD></TR>
		<tr height="22px">
			<TD bgcolor="<% = ORDER_TABLE_TITLE %>" nowrap>
				<FONT color="white">表示順</FONT></TD>
			<TD bgcolor=<% = ORDER_TABLE_FIELD %> align="left" colspan="2" >
				<INPUT type="radio" value="0" name="radSort" checked>地区CD/店舗CD
				<INPUT type="radio" value="1" name="radSort">店舗CD</td></tr>
		</table>	
		
		<INPUT type="hidden" name="hidShokuzaiCd">
		<INPUT type="hidden" name="hidShokuzaiNm">
		<INPUT type="hidden" name="hidGyoshokuCd">
		<INPUT type="hidden" name="hidKamokuNm">

		</form>
	</td></tr>
	</table>	
	
</body>
</html>
<%
End Sub
%>

<%
function afGetShiire()
'************************************************************************
'*  関数名　　: function afGetShiire() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の仕入先データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
Dim xSql

	afGetShiire = false
	
	'企業仕入先マスタからデータ取得
	xSql = "SELECT 仕入先CD,仕入先略称" 
	xSql = xSql & " FROM M_企業仕入先" 
	xSql = xSql & " WHERE M_企業仕入先.企業CD=" & aglngKigyoCd
	xSql = xSql & " ORDER BY M_企業仕入先.仕入先CD"

	select case cfMkArraySearchData(xSql,agintShiireDataCnt,agstrShiireDataTbl,false)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	afGetShiire = true
	
End function
%>

<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/21 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql

	afGetKamoku = false
	
	'M_科目からデータ取得
	xSql =		  " SELECT 科目CD,科目名称 FROM M_科目"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd & " AND 集計区分=0"
	xSql = xSql & " ORDER BY 科目CD"
	
	select case cfMkArraySearchData(xSql,apKamokuCnt,apstrKamokuTbl,false)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	end select
		
	afGetKamoku = true
	
End function
%>

<%
function afGetCtrData()
'************************************************************************
'*  関数名　　: function afGetCtrData() 
'*  版数　　　: 001
'*  機能概要　: コントロールマスタから発注日切替時間を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	afGetCtrData = false
	
	'企業仕入先マスタからデータ取得
	agstrSql = "SELECT M_ｺﾝﾄﾛｰﾙ.発注日切替時間 " _
			 & "FROM M_ｺﾝﾄﾛｰﾙ "

	select case cfGetSearchData(agstrSql,agstrKirikaeJikan,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		exit function
	case SQL_SUCCESS

	end select
	
	afGetCtrData = true
End function
%>
<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>