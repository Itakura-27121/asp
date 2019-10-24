<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/11/28 Ver 8.10.30 新規作成 by 北原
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
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
</head>

<script language="javascript">
<!--

	history.forward(); 

-->
</script>

<%	

    Dim apintKigyoCd            '企業コード
    Dim apintTenpoCd            '店舗コード
	Dim apintTenpoKbn           '店舗区分（0:店舗 1:本部 2:配送部門）
	Dim apintTenpoCnt			'店舗件数
	Dim apstrTenpoTbl()			'店舗名格納配列
	Dim apstrSysDate            'システム日付
	Dim apstrDateFrom           '対象期間開始日
    Dim apstrGatsudoFr          '月度開始日取得
    
	call csGetCookie

    call Main
 
Sub Main()

	apintKigyoCd=Session("wk_ComCD")
	apintTenpoCd=Session("wk_BrcCD")
	
	apstrSysDate=cfSetDatetime
	
	'DB接続
	if cfConnectDatabase = false then
		exit sub
	end if
	
	'店舗区分取得（0:店舗 1:本部 2:配送部門）
	if Not (afGetTenpoKbn()) then
		exit sub
	end if

	'本部にてログイン時
	if cint(apintTenpoKbn) = 1 then
		'検索条件の店舗データ取得
		if Not (afGetTenpo()) then
			exit sub
		end if
	end if
	
	'対象期間初期値取得
	if Not (afGetDateFr()) then
		exit sub
	end if
	
	'店舗検索ｻﾌﾞｳｨﾝﾄﾞｳ共通関数呼出
	call csOpenTenpoSubWin()
	
	'HTML作成
	call asCreate_HTML
	
	'DBクローズ
	call cfCloseDatabase 	
	
end sub

%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: ログインユーザの店舗区分取得（0:店舗 1:本部 2:配送部門）
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'************************************************************************
Dim xSql

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_店舗.店舗区分 FROM M_店舗" _
			 & " WHERE M_店舗.企業CD = " & apintKigyoCd _
			 & " AND   M_店舗.店舗CD = " & apintTenpoCd
			 
	select case cfGetSearchData(xSql,apintTenpoKbn,false)
	case SQL_NG
	'エラー
		call asErr_HTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErr_HTML("店舗マスタに必要な情報がありませんでした")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpoKbn = true
	
End function
%>

<%
function afGetDateFr()
'************************************************************************
'*  関数名　　: function afGetDateFr() 
'*  版数　　　: 001
'*  機能概要　: 対象期間初期値取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/10/30 Ver 8.10.30 新規作成 by 北原
'************************************************************************
Dim xSql
Dim xSpan

	afGetDateFr = false
	
	'店舗マスタからデータ取得
	xSql = "SELECT M_企業修正.店舗売上初期日付 FROM M_企業修正" _
		 & " WHERE M_企業修正.企業CD = " & apintKigyoCd 
			 
	select case cfGetSearchData(xSql,xSpan,false)
	case SQL_NG
	'エラー
		call asErr_HTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetDateFr(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","taf760")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErr_HTML("企業修正マスタに必要な情報がありませんでした")
		exit function
	case SQL_SUCCESS
		apstrDateFrom = DateAdd("d",-cint(xSpan),apstrSysDate)
	end select
	
	afGetDateFr = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 店舗データ取得(終了店舗は表示させない)
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/10/30 Ver 8.10.30 新規作成 by 北原
'************************************************************************
Dim xSql	'SQL文

	afGetTenpo = false

	'店舗マスタからデータ取得	
	xSql = xSql & "SELECT M_店舗.店舗CD ,M_店舗.店舗名称 FROM M_店舗 "
	xSql = xSql & "LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
	xSql = xSql & "LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
	xSql = xSql & "WHERE M_店舗.企業CD=" & apintKigyoCd & " AND M_店舗.店舗区分 = 0 "
	xSql = xSql & "AND ( CASE WHEN M_店舗詳細.ASPITデータ終了日付 <> '9999/99/99' THEN "
	xSql = xSql & "CONVERT( varchar , DATEADD ( month , M_企業修正.終了店舗表示期間 , M_店舗詳細.aspitデータ終了日付 ), 111 ) ELSE '9999/99/99' END ) "
	xSql = xSql & " >= '" & afGetudoDate & "' "
	xSql = xSql & "ORDER BY M_店舗.店舗CD"
	
	select case cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","taf760")
		call asErr_HTML("データベースエラー(管理者に問い合わせてください)")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErr_HTML("店舗マスタに必要な情報がありませんでした")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetTenpo = true
	
End function
%>

<%
function afGetudoDate()
'************************************************************************
'*  関数名　　: function afGetudoDate() 
'*  版数　　　: 001
'*  機能概要　: 閉店店舗非表示対応に伴う月度開始日取得
'*  引数　　　: 無し
'*  戻り値　　: 月度開始日
'*  備考　　　:
'*  更新履歴　: 2008/10/09 Ver 001 版数を001とする  by 北原
'************************************************************************
    Dim xTemp
    Dim xTempData()
    Dim xGatsudo
    Dim xGatsudoTo
    
	afGetudoDate = "9999/99/99"
	
	'本日月度の最終日取得(決算日より求める)
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & Session("WK_ComCD")
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
	    call asErr_HTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(Err.Number,"afGetudoDate(list.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmfb40")
		exit function
	end select

	call csGetGetudo(cfSetDatetime,xTempData(0,0),xTempData(1,0),xGatsudo)                 '月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrGatsudoFr,xGatsudoTo) '月度開始日取得
	
	afGetudoDate = apstrGatsudoFr

End function
%>

<%
Sub asCreate_HTML()
'************************************************************************
'*  関数名　　: function asCreate_HTML() 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/28 Ver 8.10.30 新規作成 by 北原 
'************************************************************************
Dim xIdx

%>

<body onload="asGetCookie();afGetYoubiFr();afGetYoubiTo();">
    
<form action="list.asp" method="POST" name="frmKensaku" target="fraList" >
		
	<table align="center" width="535px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">

<!--表示件数-->
		<tr>
			<td WIDTH="80px" align="left" bgcolor="<% = MASTER_TABLE_SUBFIELD %>">
				<font color="white">表示件数</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" WIDTH="345px" align="left">
				<select name="selHyoujiKensu" size="1" style="WIDTH:50px">	
				    <option value="5">5</option>
				    <option value="10">10</option>
				    <option value="15" selected>15</option>
				    <option value="20">20</option>
				    <option value="25">25</option>
				</select>
				<font color="black">件</font>
            </td>
<!--リセット-->            
            <td align="center" bgcolor="<% = SELL_TABLE_FIELD %>" WIDTH="110px">                                        
				<input type="button" value="入力リセット" style="Width:95px;align:center" id="btnClear" name="rstClear" onclick="reset();asGetCookie();afGetYoubiFr();afGetYoubiTo();asCheckTaisyoData();asCheckTaisyoKikan();">
		    </td>
		</tr>	    
		    
<!--店舗名-->
		<%if cint(apintTenpoKbn) = 1 then%>
		<tr>
			<td WIDTH="80px" align="left" bgcolor="<% = MASTER_TABLE_SUBFIELD %>">
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = SELL_TABLE_FIELD %>" WIDTH="345px">
				<select name="selTenpo" style="WIDTH:100%">
					<% for xIdx=0 to apintTenpoCnt-1 %>
					<option value="<%= apstrTenpoTbl(0,xIdx) %>"><%= apstrTenpoTbl(1,xIdx) %></option>
					<% next %>
				</select>
			</td>		    
<!--店舗検索-->            
			<td align="center" bgcolor="<% = SELL_TABLE_FIELD %>" WIDTH="110px">    
				<input type="button" value="店舗検索" style="Width:95px;align:center" id="btnSerch" name="btnSerch" onclick="csOpenTenpoOnlySubWinS('frmKensaku.selTenpo','<%=apintKigyoCd%>','<%=apstrGatsudoFr%>','undefined','0')">
		    </td>
		<% else %>
			<input type="hidden" name="selTenpo" value="<%=apintTenpoCd%>">
		<% end if %>
<!--対象データ-->				
		<tr>		
			<td NOWRAP WIDTH="80px" align="left" bgcolor="<%= MASTER_TABLE_SUBFIELD %>">
				<font color="white">対象データ</font>
			</td>
		    <td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">	
		        <input type="radio" name="rdoData" value="JISSEKI" style="width:30px" onclick="asCheckTaisyoData();frmKensaku.hidRdoData.value=this.value;" checked>実績データ   
		        <input type="radio" name="rdoData" value="MASTA" style="width:30px" onclick="asCheckTaisyoData();frmKensaku.hidRdoData.value=this.value;">マスタデータ
		</tr>
<!--対象期間-->
        <tr>
			<td WIDTH="80px" bgcolor="<% = MASTER_TABLE_SUBFIELD %>" rowspan="2">
				<font color="white">対象期間</font>
			</td>
			<td NOWRAP bgcolor="<% = SELL_TABLE_FIELD %>" rowspan="1" colspan="2">
		        <input type="radio" name="rdoKikan" value="PERIOD" style="width:30px" onclick="asCheckTaisyoKikan();frmKensaku.hidRdoKikan.value=this.value;" checked>期間指定   
                <input type="radio" name="rdoKikan" value="NOTIME" style="width:30px" onclick="asCheckTaisyoKikan();frmKensaku.hidRdoKikan.value=this.value;">期間指定無し
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">	
				<select size="1" name="selDateFrY" style="WIDTH:55px" onchange="afGetYoubiFr();">
			
			<% for xIdx = datepart("yyyy",apstrDateFrom)-2 to datepart("yyyy",apstrDateFrom)+2	%>
				<% if ( xIdx = datepart("yyyy",apstrDateFrom)) then	%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>年 
			<select size="1" name="selDateFrM" style="WIDTH:40px" onchange="afGetYoubiFr();">
			<% for xIdx = 1 to 12	%>
				<% if (xIdx = datepart("m",apstrDateFrom) ) then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>月 	
				<select size="1" name="selDateFrD" style="WIDTH:40px" onchange="afGetYoubiFr();">
			<% for xIdx = 1 to 31 %>
				<% if (xIdx = datepart("d",apstrDateFrom) ) then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>日
				<font id="idYoubiFr"></font>&nbsp;～&nbsp;
			
				<select size="1" name="selDateToY" style="WIDTH:55px" onchange="afGetYoubiTo();">
			<% for xIdx = datepart("yyyy",apstrSysDate)-2 to datepart("yyyy",apstrSysDate)+2	%>
				<% if ( xIdx = datepart("yyyy",apstrSysDate)) then	%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>年 
			<select size="1" name="selDateToM" style="WIDTH:40px" onchange="afGetYoubiTo();">
			<% for xIdx = 1 to 12	%>
				<% if (xIdx = datepart("m",apstrSysDate) ) then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>月 	
				<select size="1" name="selDateToD" style="WIDTH:40px" onchange="afGetYoubiTo();">
			<% for xIdx = 1 to 31 %>
				<% if (xIdx = datepart("d",apstrSysDate) ) then %>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>日
				<font id="idYoubiTo"></font>
			</td>		
		</tr>
<!--確認状況-->				
		<tr>		
			<td NOWRAP WIDTH="80px" align="left" bgcolor="<%= MASTER_TABLE_SUBFIELD %>">
				<font color="white">確認状況</font>
			</td>
		    <td nowrap bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">	
		        <input type="radio" name="radioConfirm" value="MI" style="width:30px" onclick="frmKensaku.hidRdoConfirm.value=this.value;" checked>未確認   
		        <input type="radio" name="radioConfirm" value="SUMI" style="width:30px" onclick="frmKensaku.hidRdoConfirm.value=this.value;">確認済
		        <input type="radio" name="radioConfirm" value="ALL" style="width:30px" onclick="frmKensaku.hidRdoConfirm.value=this.value;">全データ
		    </td>
		</tr>		
	
	</table>
	
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidHyoujiKensu">	
	<input type="hidden" name="hidRdoData" value="JISSEKI">
	<input type="hidden" name="hidRdoKikan" value="PERIOD">
	<input type="hidden" name="hidRdoConfirm" value="MI">


</td></tr></table></form>
</body>
</html>

<%'JAVA SCRIPT%>

<script language="javascript">
<!--
<%
call csFuncChkLength
call csFuncToHankaku
%>

//クッキーよりデフォルト値取得
function asGetCookie()
{
	var xKensu = csGetCookie("DefaultKensu");
	if (xKensu != ""){frmKensaku.selHyoujiKensu.value = xKensu;}	
}
//対象データでの入力制御
function asCheckTaisyoData()
{
	if (frmKensaku.rdoData[0].checked==true){
		frmKensaku.rdoKikan[0].disabled=false;
		frmKensaku.rdoKikan[1].disabled=false;
		frmKensaku.selDateFrY.disabled=false;
		frmKensaku.selDateFrM.disabled=false;
		frmKensaku.selDateFrD.disabled=false;
		frmKensaku.selDateToY.disabled=false;
		frmKensaku.selDateToM.disabled=false;
		frmKensaku.selDateToD.disabled=false;
    }
    if (frmKensaku.rdoData[1].checked==true){
		frmKensaku.rdoKikan[0].disabled=true;
		frmKensaku.rdoKikan[1].disabled=true;
		frmKensaku.selDateFrY.disabled=true;
		frmKensaku.selDateFrM.disabled=true;
		frmKensaku.selDateFrD.disabled=true;
		frmKensaku.selDateToY.disabled=true;
		frmKensaku.selDateToM.disabled=true;
		frmKensaku.selDateToD.disabled=true;   
	}	
}
//対象期間での入力制御
function asCheckTaisyoKikan()
{
	if (frmKensaku.rdoKikan[0].checked==true){
		frmKensaku.selDateFrY.disabled=false;
		frmKensaku.selDateFrM.disabled=false;
		frmKensaku.selDateFrD.disabled=false;
		frmKensaku.selDateToY.disabled=false;
		frmKensaku.selDateToM.disabled=false;
		frmKensaku.selDateToD.disabled=false;
    }
    if (frmKensaku.rdoKikan[1].checked==true){
		frmKensaku.selDateFrY.disabled=true;
		frmKensaku.selDateFrM.disabled=true;
		frmKensaku.selDateFrD.disabled=true;
		frmKensaku.selDateToY.disabled=true;
		frmKensaku.selDateToM.disabled=true;
		frmKensaku.selDateToD.disabled=true;   
	}	
}
//開始日 曜日セット
function afGetYoubiFr()
{
	<% csGetDayname "frmKensaku.selDateFrY", "frmKensaku.selDateFrM", "frmKensaku.selDateFrD","idYoubiFr" %>
}
//終了日 曜日セット
function afGetYoubiTo()
{
	<% csGetDayname "frmKensaku.selDateToY", "frmKensaku.selDateToM", "frmKensaku.selDateToD","idYoubiTo" %>
}

//検索実行前、入力チェック
function afjNyuryokuChk(){

	//対象期間
	<%csChkDate "frmKensaku.selDateFrY","frmKensaku.selDateFrM","frmKensaku.selDateFrD"%>
	<%csChkDate "frmKensaku.selDateToY","frmKensaku.selDateToM","frmKensaku.selDateToD"%>
	<% csDatecompare "frmKensaku.selDateFrY","frmKensaku.selDateFrM","frmKensaku.selDateFrD", _
				     "frmKensaku.selDateToY","frmKensaku.selDateToM","frmKensaku.selDateToD" %>
	
	//店舗選択			     
	<%if cint(apintTenpoKbn) = 1 then%>
   　	if (frmKensaku.selTenpo.value=="NOSELECT"){alert("店舗を選択して下さい");frmKensaku.selTenpo.focus();return false;}
	<% end if %>

	return true;
}

//-->
</script>

<%
end sub
%>

<%
Sub asErr_HTML(vErrMsg)
'************************************************************************
'*  関数名　　: Sub asErr_HTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		//top.location.href = "error.asp?errMsg=<% = vErrMsg %>&hidCd=1"
		parent.location.href = "error.asp?errMsg=<% = vErrMsg %>&hidCd=1"
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>

<%
End Sub
%>

