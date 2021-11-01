<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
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
<link rel="StyleSheet" type="text/css" href="<% =  WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk() {
	if (subWin==null){
		return true;
	}
	if (subWin.closed) {
		return true;
	} else {
		subWin.close();
	}
}	

//クッキー保存
function asjSetCookie() {
	csSetCookie("xrdoSearch",frmSearch.selSearch.value);
}

//対象期間クリア処理
function asjDateClear() {
    frmSearch.selDateFrY.selectedIndex=0; 
    frmSearch.selDateFrM.selectedIndex=0;
    frmSearch.selDateFrD.selectedIndex=0;
    frmSearch.selDateToY.selectedIndex=0; 
    frmSearch.selDateToM.selectedIndex=0; 
    frmSearch.selDateToD.selectedIndex=0; 
    //idYoubiFr.innerText="　　";
    //idYoubiTo.innerText="　　";
    afGetYoubiTo()
    afGetYoubiFr()

}

//開始日 曜日セット
function afGetYoubiFr() {
	<% csGetDayname "frmSearch.selDateFrY", "frmSearch.selDateFrM", "frmSearch.selDateFrD","idYoubiFr" %>
}
//終了日 曜日セット
function afGetYoubiTo() {
	<% csGetDayname "frmSearch.selDateToY", "frmSearch.selDateToM", "frmSearch.selDateToD","idYoubiTo" %>
}

function afOpenSyainSubWinS(apstrId,apctlCd,aplngKigyo,aplngTenpo,apstrDate,apKbn,apstrBaseDate){
	var url
	var option
	
	if (frmSearch.selDateToY.value=="") {
        //SysDate = new Date();
        //Year = SysDate.getYear();
        //Month = SysDate.getMonth();
        //Month = Month +1;
        //Date = SysDate.getDate();	
        //apstrDate= Year + "/" + Month +"/" + Date
		apstrDate='<%=left(cfSetDatetime(),10)%>'
    } else {
        apstrDate = frmSearch.selDateToY.value + "/" + frmSearch.selDateToM.value + "/" + frmSearch.selDateToD.value
        //alert(apstrDate);    
    }
	
	url = '../../subwin/syain_heiten/syain_serch.asp?selTenpo=' + aplngTenpo + '&aplngKigyo=' + aplngKigyo + '&apKbn=' + apKbn + '&hidDate=' + apstrDate + '&apstrId=' + apstrId + '&apstrCd=' + apctlCd + '&apstrBaseDate=' + apstrBaseDate;

	option = 'width=520,height=550,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//-->
</script>

</head>

<%
call csGetCookie
	
	Dim aglngKigyoCd	'企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agintTenpoCnt   '店舗数
	Dim agstrTenpoInf()	'店舗M
	Dim agintKbn        '店舗区分
	Dim agstrToday		'本日度
	Dim	agstrMonth		'今月度
	
	Dim agintKintaiSyusei
	Dim agstrBusyoNm	'部署名称
	Dim agstrKanriKbnNm	'管理区分名称
	
	Dim apstrStartDay	'月度開始日
	Dim apstrEndDay		'月度終了日
	
	Dim apstrDateF      '決算日より求めた月度初日
	Dim apstrDateT      '決算日より求めた月度最終日
	
	Dim apstrSysDate    'システム日付
	
	call Main()
	
	'データベース切断
	call cfCloseDatabase

sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
    apstrSysDate = cfSetDatetime 
	
	if not(asGetData()) then exit sub
	    call asMakeMonth
	    if cint(agintKbn)=1 then
		    call csOpenTenpoSubWin()
	    end if

	call csOpenSyainSubWin()
	
	call asEditHtml()
	
end sub
%>

<%
Sub asEditHtml()
'************************************************************************
'*  関数名      : Sub asEditHtml() 
'*  版数        : 001
'*  機能概要    : 検索データ表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: 2008/12/25 Rev 8.12.25 新規作成  by M.Iiduka
'************************************************************************
Dim apintIdx
%>
<body onunload="asWindowChk();" onload="asjDateClear()">
    <form name="frmSearch" method="post" action="meisai.asp" target="fraMeisai">

	<table width="635px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
	<input type="hidden" name="selKigyoList" value="<%=aglngKigyoCd%>">


	<tr height="22px">
		<td width="70px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		    <font color="white">対象期間</font>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3" style="border-right-style:none">
				<select size="1" name="selDateFrY" style="WIDTH:55px" onchange="afGetYoubiFr();">
			
					<option value selected></option>
			<% for apintIdx = datepart("yyyy",apstrSysDate)-2 to datepart("yyyy",apstrSysDate)+1 %>
					<option value="<%=apintIdx%>"><%=apintIdx%></option>
			<% next %>
				</select>年 
			<select size="1" name="selDateFrM" style="WIDTH:40px" onchange="afGetYoubiFr();">
					<option value selected></option>
			<% for apintIdx = 1 to 12	%>
					<option value="<%=apintIdx%>"><%=apintIdx%></option>
			<% next %>
				</select>月 	
				<select size="1" name="selDateFrD" style="WIDTH:40px" onchange="afGetYoubiFr();">
					<option value selected></option>
			<% for apintIdx = 1 to 31 %>
					<option value="<%=apintIdx%>"><%=apintIdx%></option>
			<% next %>
				</select>日
				<font id="idYoubiFr">　　</font>&nbsp;～&nbsp;
			
				<select size="1" name="selDateToY" style="WIDTH:55px" onchange="afGetYoubiTo();">
					<option value selected></option>
			<% for apintIdx = datepart("yyyy",apstrSysDate)-2 to datepart("yyyy",apstrSysDate)+1 %>
					<option value="<%=apintIdx%>"><%=apintIdx%></option>
			<% next %>
				</select>年 
			<select size="1" name="selDateToM" style="WIDTH:40px" onchange="afGetYoubiTo();">
					<option value selected></option>
			<% for apintIdx = 1 to 12	%>
					<option value="<%=apintIdx%>"><%=apintIdx%></option>
			<% next %>
				</select>月 	
				<select size="1" name="selDateToD" style="WIDTH:40px" onchange="afGetYoubiTo();">
					<option value selected></option>
			<% for apintIdx = 1 to 31 %>
					<option value="<%=apintIdx%>"><%=apintIdx%></option>
			<% next %>
				</select>日
				<font id="idYoubiTo">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</font>
			</td>		
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="80px" align="right">
			<input type="button" name="btnDateClear" onclick="(asjDateClear());" style="WIDTH:100%" value="クリア"></td>		
		</tr>
	<table width="635px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
<%
	if cint(agintKbn)=1 then
%>
	<tr height="22px">
		<td width="70px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">店舗名</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
			<select name="selTenpo" style="WIDTH:100%" size="1" onchange="asSetTempcd();">
<%		call csMakeList(agstrTenpoInf,0,1,null,true,agintTenpoCnt) %>
			</select>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="80px" align="right">
			<input type="button" name="btnTenpo" onclick="csOpenTenpoSubWinS('frmSearch.selTenpo','<%=aglngKigyoCd%>','<%=apstrDateF%>');" style="WIDTH:100%" value="店舗検索"></td>
	</tr>
	<%	else	%>
	<input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">
<%	end if	%>
	<input type="hidden" name="hidTenpo" <% if cint(agintKbn) = 1 then %> value="NOSELECT">
	<% else %>
		value = &quot;<%=aglngTenpoCd%>&quot;&gt;
	<% end if %>
	<tr>
		<td width="70px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">部署名</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>"width="200px">
			<select name="xselBushoName" style="WIDTH:100%" multiple size="3">
<%
	Dim agintBusyoCnt
	agintBusyoCnt = UBound(agstrBusyoNm, 2) - LBound(agstrBusyoNm, 2) + 1
	call csMakeList(agstrBusyoNm,1,2,"NOSELECT",true,agintBusyoCnt)
%>
			</select>
	<input type="hidden" name="hidTenpoKbn" value="<%=agintKbn%>">
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>" width="60px">
		<font color="white">管理区分</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<select name="selKanriKbnList" style="WIDTH: 100%" multiple size="3">
<%
	if IsArray(agstrKanriKbnNm) then
		Dim agintKanriKbnCnt
		agintKanriKbnCnt = UBound(agstrKanriKbnNm, 2) - LBound(agstrKanriKbnNm, 2) + 1
		call csMakeList(agstrKanriKbnNm,1,2,"NOSELECT",true,agintKanriKbnCnt)
	else
%>				<option VALUE="NOSELECT" selected>選択なし</option>
<%
	end if
%>			</select>
		</td>
	</tr>
	<tr height="22px">
		<td bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td bgcolor="<% = WORK_TABLE_FIELD %>">
			<input type="radio" name="rdoJugyoin" value="0">社員
			<input type="radio" name="rdoJugyoin" value="1">ＰＡ
			<input type="radio" name="rdoJugyoin" value="ALL" checked>全員
		</td>
		<td width="70px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">従業員</font></td> 
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="1" style="border-right-style:none">
		<input type="text" name="txtSyainCd" style="width:70px;height:20px" maxlength="8" onblur="asToHankaku();" onfocus="this.focus();"><font id="idSyainNm"></font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="80px" align="right">
			<input type="button" name="btnTenpo" onclick="afOpenSyainSubWinS('idSyainNm','frmSearch.txtSyainCd',<%=aglngKigyoCd%>,frmSearch.selTenpo.value,'',<%=agintKbn%>,'<%=apstrDateF%>')" style="WIDTH:100%" value="従業員検索">
		</td>
	</tr>
	<input type="hidden" name="hidKintaiKbn" value="<%=agintKintaiSyusei%>">
	<input type="hidden" name="idHyojiCtlTitle" value="<%=agintKbn%>">
	<tr height="22px">
		<td width="70px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">確認状況</font></td> 
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3" style="border-right-style:none">
			<input type="radio" name="chkRdoConfirm" value="0" checked>未確認
			<input type="radio" name="chkRdoConfirm" value="1">確認済
			<input type="radio" name="chkRdoConfirm" value="ALL">全データ
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="80px" align="right">
			<input type="button" name="btnTenpo" onclick="btnclear()" style="WIDTH:100%" value="リセット"></td>
	</tr>
</table>
</form>
</body>
<%
end sub
%>

<%
Sub asMakeMonth()
'************************************************************************
'*  関数名    : Sub asMakeMonth() 
'*  版数      : 001
'*  機能概要  : 日付HTML作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--
//社員番号　全角⇒半角
function asToHankaku()
{	
	<% csToHankaku "frmSearch.txtSyainCd" %>
	<% csIsNumeric2 "frmSearch.txtSyainCd","8","0" %>
}

//検索
function afSearch()
{
var xDate
	//対象期間	
	if (frmSearch.selDateFrY.value != "" || frmSearch.selDateFrM.value != "" || frmSearch.selDateFrD.value != "" ) {
	    <%csChkDate "frmSearch.selDateFrY","frmSearch.selDateFrM","frmSearch.selDateFrD"%>
	}
	if (frmSearch.selDateToY.value != "" || frmSearch.selDateToM.value != "" || frmSearch.selDateToD.value != "" ) {
	    <%csChkDate "frmSearch.selDateToY","frmSearch.selDateToM","frmSearch.selDateToD"%>
	}
	
	<% csDatecompare "frmSearch.selDateFrY","frmSearch.selDateFrM","frmSearch.selDateFrD", _
				     "frmSearch.selDateToY","frmSearch.selDateToM","frmSearch.selDateToD" %>
	
	//部署名
	if (frmSearch.xselBushoName.value=="") {
		alert("部署名を選択してください");
		return false;
	}
	//管理区分
	if (frmSearch.selKanriKbnList.value=="") {
		alert("管理区分を選択してください");
		return false;
	}
	
	//確認状況
	if (frmSearch.chkRdoConfirm[2].checked==true && ((frmSearch.selDateFrY.value == "") && (frmSearch.selDateToY.value == ""))) {
		alert("確認状況に全データをチェックした場合は対象期間を選択してください");
		return false;
	}

	return true;
	
}

//日付妥当性チェック
function asChkDate()
{
	//日付チェック
	<% csChkDate "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDay" %>
	if (frmSearch.selSearch.value==2){
		<% csChkDate "frmSearch.selYear_S","frmSearch.selMonth_S","frmSearch.selDay_S" %>
	}
	return true;
}

//店舗ｺｰﾄﾞｾｯﾄ
function asSetTempcd()
{
	if (frmSearch.selTenpo.selectedIndex==0){
		frmSearch.hidTenpo.value = 'NOSELECT';
	}
	else {
		frmSearch.hidTenpo.value = frmSearch.selTenpo.value;
	}
}

//検索条件クリア処理
function btnclear() {  
    parent.fraList.location.href = "list.asp";
    //frmSearch.submit();
}

//-->
</script>
<%
end sub
%>

<%
function asGetData()
'************************************************************************
'*  関数名      : Sub asGetData() as Boolean
'*  版数        : 001
'*  機能概要    : マスタデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴　  : 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim xStr
Dim xTemp
Dim xTempData()
Dim apstrTempDay
Dim apstrMonth

	asGetData = false	'初期化

	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
	call cfGetSearchData(xStr,agintKbn,false)
	
	xStr = "SELECT 勤怠修正区分 FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCd
	call cfGetSearchData(xStr,agintKintaiSyusei,false)
	if agintKintaiSyusei = "" then agintKintaiSyusei = 0
	
	'本日月度の最終日取得(決算日より求める)
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf180")
		call asDisplayMsg(99)
		exit function
	end select
	
	apstrTempDay=cfSetDatetime

	call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(1,0),agstrMonth)	'月度取得
	call csGetGetudoDate(agstrMonth,xTempData(0,0),xTempData(1,0),apstrDateF,apstrDateT) '月度開始日取得
	
	'店舗M検索
	xStr = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & apstrDateF & "'"
	xStr = xStr & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"

	select case cfMkArraySearchData(xStr,agintTenpoCnt,agstrTenpoInf,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf180")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select

	xStr = "SELECT 締日,日付切替時刻,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf180")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select

	apstrTempDay=cfSetDatetime
	
	call csGetTodayDate(apstrTempDay,xTempData(1,0),agstrToday)	'当日度取得
	call csGetGetudo(apstrTempDay,xTempData(0,0),xTempData(2,0),agstrMonth)	'月度取得
	call csGetGetudoDate(agstrMonth,xTempData(0,0),xTempData(2,0),apstrStartDay,apstrEndDay) '月度開始日取得
	
	call csGetGetudo(apstrTempDay,xTempData(3,0),xTempData(4,0),apstrMonth)	'PA月度取得
	
	if agstrMonth < apstrMonth then
		agstrMonth = apstrMonth
	end if

	'部署リスト
	xStr = "SELECT 企業CD, 部署CD, 部署名称 FROM M_部署 WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " ORDER BY 部署CD"
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf180")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(3)
		exit function
	end select
	agstrBusyoNm = xTempData
	
	'管理区分リスト
	xStr = "SELECT 企業CD, 管理区分CD, 管理区分名称 FROM M_管理区分 WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " ORDER BY 管理区分CD"
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_SUCCESS
		agstrKanriKbnNm = xTempData
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf180")
		call asDisplayMsg(99)
		exit function
	end select

	asGetData = true	'戻値ｾｯﾄ
				
end function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg 
'*  版数        : 001
'*  機能概要    : ﾒｯｾｰｼﾞ文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim xMsg

	select case apintMsgCd
	case 1
		xMsg = "店舗マスタが登録されていません"
	case 2
		xMsg = "勤怠基本マスタが登録されていません"
	case 3
		xMsg = "部署マスタが登録されていません"
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorMsg=<% = xMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
	
end sub
%>

