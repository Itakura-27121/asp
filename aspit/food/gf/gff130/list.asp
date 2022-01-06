 
 <%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  　　　　　　　: 2008/12/04 Ver 8.11.13 確定フラグの追加による修正/閉店店舗対応 by 北原
'*  　　　　  　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
</head>

<script language="javascript">
<!--

    history.forward(); 

    function CommandKensakuOK()
    {
        parent.fraCommand.kensakuimg.removeAttribute("disabled");
        parent.fraCommand.kensakuimg.src="../images/kensakukaishi.gif";
    }

-->
</script>

<%	
	Dim aplntIdx				'カウンタ
    Dim apintKigyoCd            '企業コード
    Dim apintTenpoCd            '店舗コード
	Dim apintTenpoKbn           '店舗区分（0:店舗 1:本部 2:配送部門）
	Dim apintTenpoCnt			'店舗件数
	Dim apstrTenpoTbl()			'店舗名格納配列
	Dim apstrSysDate            'システム日付

	Call csGetCookie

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
	
%>
<script language="javascript">
<!--
    CommandKensakuOK();
//-->
</script>
<%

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
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  更新履歴　: 2008/12/04 Ver 8.11.13 閉店店舗対応 by 北原
'************************************************************************
Dim xSql	'SQL文

	afGetTenpo = false
	
	'店舗マスタからデータ取得	
	xSql = "SELECT M_店舗.店舗CD, M_店舗.店舗名称, M_店舗.FC区分 FROM M_店舗"
	xSql = xSql & " LEFT JOIN  M_企業修正 ON"
	xSql = xSql & " M_店舗.企業CD = M_企業修正.企業CD"
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON"
	xSql = xSql & " M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xSql = xSql & " WHERE M_店舗.企業CD=" & apintKigyoCd 
	xSql = xSql & " AND M_店舗.店舗区分=0 "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & Format(now,"yyyy/mm/dd") & "'"
	xSql = xSql & " ORDER BY M_店舗.店舗CD"

	select case cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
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
Sub asCreate_HTML()
'************************************************************************
'*  関数名　　: function asCreate_HTML() 
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  　　　　  : 2008/11/10 Ver 8.11.13 確認チェックボックスの追加 by 北原
'*  　　　　  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

Dim xIdx

%>

<body onload="asGetCookie();afGetYoubiFr();afGetYoubiTo();frmListCommand.submit();">
    
<form action="meisai.asp" method="POST" name="frmList" target="fraMeisai" >
		
	<table width="535px" border="1" cellspacing="1" cellpadding="0" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">

<!--表示件数-->
		<tr>
			<td WIDTH="80px" align="left" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td bgcolor="<% = GF_TABLE_FIELD %>" WIDTH="345px" align="left">
				<select name="selHyoujiKensu" size="1" style="WIDTH:50px">	
				    <option value="5">5</option>
				    <option value="10" selected>10</option>
				    <option value="15">15</option>
				    <option value="20">20</option>
				    <option value="25">25</option>
				</select>
				<font color="black">件</font>
            </td>
<!--リセット-->            
            <td align="center" bgcolor="<% = GF_TABLE_FIELD %>" WIDTH="110px">
				<input type="button" value="入力リセット" style="Width:95px;align:center" id="btnClear" name="rstClear" 
					   onclick="reset();asGetCookie();afGetYoubiFr();afGetYoubiTo();">
		    </td>
		</tr>

<!--購入日-->
		<tr>
			<td WIDTH="80px" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">購入日</font>
			</td>
			<td noWrap HEIGHT="22px" bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">	
				<select size='1' name='selDateFrY' style='HEIGHT:20px; WIDTH:55px' onchange="afGetYoubiFr();">
			
			<% for xIdx = datepart("yyyy",apstrSysDate)-2 to datepart("yyyy",apstrSysDate)+2	%>
				<% if ( xIdx = datepart("yyyy",apstrSysDate)) then	%>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
				<%else%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>年 
			<select size='1' name='selDateFrM' style='HEIGHT:20px; WIDTH:40px' onchange="afGetYoubiFr();">
			<% for xIdx = 1 to 12	%>
				<% if (xIdx = datepart("m",apstrSysDate) ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
				<%else%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>月 	
				<select size='1' name='selDateFrD' style='HEIGHT:20px; WIDTH:40px' onchange="afGetYoubiFr();">
			<% for xIdx = 1 to 31 %>
				<% if (xIdx = datepart("d",apstrSysDate) ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
				<%else%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>日
				<font id='idYoubiFr'></font>&nbsp;～&nbsp;
			
				<select size='1' name='selDateToY' style='HEIGHT:20px; WIDTH:55px' onchange="afGetYoubiTo();">
			<% for xIdx = datepart("yyyy",apstrSysDate)-2 to datepart("yyyy",apstrSysDate)+2	%>
				<% if ( xIdx = datepart("yyyy",apstrSysDate)) then	%>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
				<%else%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>年 
			<select size='1' name='selDateToM' style='HEIGHT:20px; WIDTH:40px' onchange="afGetYoubiTo();">
			<% for xIdx = 1 to 12	%>
				<% if (xIdx = datepart("m",apstrSysDate) ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
				<%else%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>月 	
				<select size='1' name='selDateToD' style='HEIGHT:20px; WIDTH:40px' onchange="afGetYoubiTo();">
			<% for xIdx = 1 to 31 %>
				<% if (xIdx = datepart("d",apstrSysDate) ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
				<%else%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
				<% end if %>		
			<% next %>
				</select>日
				<font id='idYoubiTo'></font>
			</td>		
		</tr>			    
		    
<!--店舗名-->
		<%if cint(apintTenpoKbn) = 1 then%>
		<tr>
			<td WIDTH="80px" align="left" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">店舗名</font>
			</td>
			<td bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">
				<select name="selTenpo" style="WIDTH:100%">
					<option selected value="NOSELECT">選択無し</option>
					<% for xIdx=0 to apintTenpoCnt-1 %>
					<option value="<%= apstrTenpoTbl(0,xIdx) %>"><%= apstrTenpoTbl(1,xIdx) %></option>
					<% next %>
				</select>
			</td>
		</tr>
		<% else %>
			<input type="hidden" name="selTenpo" value="<%=apintTenpoCd%>">
		<% end if %>
<!--購入先名-->				
		<tr>		
			<td NOWRAP WIDTH="80px" align="left" bgcolor="<%= GF_TABLE_TITLE %>">
				<font color="white">購入先名</font>
			</td>
		    <td nowrap bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">	
		        ＊ <input type="text" name="txtKounyuSaki" style=" width:200px" onfocus="this.focus();" maxlength="100"> ＊
		    </td>
		</tr>
		
<!--伝票番号-->				
		<tr>		
			<td NOWRAP WIDTH="80px" align="left" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">伝票番号</font>
			</td>
		    <td nowrap bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">
		        <input type="text" name="txtDenpyoFr" style="text-align:right; width:100px" onfocus="this.focus();" maxlength="8">
		        &nbsp;～&nbsp;
		        <input type="text" name="txtDenpyoTo" style="text-align:right; width:100px" onfocus="this.focus();" maxlength="8">
		    </td>
		</tr>
		
<!--確認-->
		<tr>
			<td NOWRAP WIDTH="80px" align="left" bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">確認</font>
			</td>
			<td nowrap bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">
				<input type="radio" name="rdoKakunin" style="width:30px;" value="9" onchange="rdoKakunin.value=this.value;" checked >全て
				<input type="radio" name="rdoKakunin" style="width:30px;" value="0" onchange="rdoKakunin.value=this.value;">未確認
				<input type="radio" name="rdoKakunin" style="width:30px;" value="1" onchange="rdoKakunin.value=this.value;">確認済</td>
		</tr>
	</table>
	
	<input type="hidden" name="hidPhase"    value="0">
	<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
	<input type="hidden" name="hidHyoujiKensu">	
	<input type="hidden" name="hidUpdFlg" >

</form>

</td></tr></table>

<!--店舗区分-->	
	<form action="command.asp" method="POST" name="frmListCommand" target="fraCommand" >
		<input type="hidden" name="hidTenpoKbn" value="<%=apintTenpoKbn%>">
	</form>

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
	if (xKensu != ""){frmList.selHyoujiKensu.value = xKensu;}	
}

//開始日 曜日セット
function afGetYoubiFr()
{
	<% csGetDayname "frmList.selDateFrY", "frmList.selDateFrM", "frmList.selDateFrD","idYoubiFr" %>
}
//終了日 曜日セット
function afGetYoubiTo()
{
	<% csGetDayname "frmList.selDateToY", "frmList.selDateToM", "frmList.selDateToD","idYoubiTo" %>
}

//検索実行前、入力チェック
function afjNyuryokuChk(){

	//購入日
	<%csChkDate "frmList.selDateFrY","frmList.selDateFrM","frmList.selDateFrD"%>
	<%csChkDate "frmList.selDateToY","frmList.selDateToM","frmList.selDateToD"%>
	<% csDatecompare "frmList.selDateFrY","frmList.selDateFrM","frmList.selDateFrD", _
				     "frmList.selDateToY","frmList.selDateToM","frmList.selDateToD" %>

	//購入先名
	if (csFuncChkLength(frmList.txtKounyuSaki,100)==false){return false};	

	//伝票番号
	if (csFuncToHankaku(frmList.txtDenpyoFr)==false){return false;}
	if (csFuncToHankaku(frmList.txtDenpyoTo)==false){return false;}
	<%csIsNumeric "frmList.txtDenpyoFr"%>
	<%csIsNumeric "frmList.txtDenpyoTo"%>	
	if (csFuncChkLength(frmList.txtDenpyoFr,8)==false){return false};	
	if (csFuncChkLength(frmList.txtDenpyoTo,8)==false){return false};
	if (frmList.txtDenpyoFr.value != '' && frmList.txtDenpyoTo.value != ''){
		if (frmList.txtDenpyoFr.value > frmList.txtDenpyoTo.value){
			alert("伝票番号の範囲指定が誤っています");
			return false;
		}
	}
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
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	CommandKensakuOK();
	function GotoError()
	{
		top.location.href = "error.asp?errMsg=<% = vErrMsg %>&hidCd=1"
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>

<%
End Sub
%>
