<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名    : list.asp
'*  版数          : 001
'*  機能概要      : 検索画面を表示
'*  備考          :
'*  更新履歴　	  : 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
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
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}	

//-->
</script>

</head>

<%
call csGetCookie
call csSetCookie
	
	Dim apstrSysDate			'システム日付
	Dim apstrDefYear			'システム日付-xTemp日(年)
	Dim apstrDefMonth			'システム日付-xTemp日(月)
	Dim apstrDefDay				'システム日付-xTemp日(日)
	
	Dim apstrFcZeeKigyoData		'FCジー企業検索結果データ
	Dim apstrTenpoData()		'店舗検索結果データ
	Dim aglngTenpoCnt			'店舗検索データ総数
	Dim apstrTenpoResult		'検索結果フラグ
	Dim agstrBusyoData()		'部署検索結果データ
	Dim aglngBusyoCnt			'部署検索データ総数
	Dim apstrBusyoResult		'検索結果フラグ
	Dim agstrKanriKbnData()		'管理区分検索結果データ
	Dim aglngKanriKbnCnt		'管理区分検索データ総数
	Dim apstrKanriKbnResult		'検索結果フラグ
	Dim agstrSimebi()			'締日検索結果データ
	Dim agintSimebiCnt			'締日検索データ総数
	Dim agstrSimebiResult		'検索結果フラグ
	
	Dim aglngKigyoCd	'企業CD
	Dim aglngTenpoCd	'店舗CD
	Dim agintTenpoCnt   '店舗数
	Dim agstrTenpoInf()	'店舗M
	Dim agintKbn        '店舗区分
	Dim apstrStartDay	'月度開始日
	Dim apstrEndDay		'月度終了日

	Dim agstrMasterResult	'検索結果フラグ
	Dim agintKintaiSyusei
	
	call Main()
	
	'データベース切断
	call cfCloseDatabase	

sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'システム日付を取得(yyyy/mm/dd)
	apstrSysDate = Left(cfSetDatetime(),10)
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD
	
	if Not(asGetData()) then exit sub
	
	'FC企業ﾏｽﾀの取得
	if Not(afGetKigyoM) then exit sub
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then exit sub
	
	'M_部署を検索し、データを配列に格納
	if Not(afGetBusyoM) then exit sub
	
	'M_管理区分を検索し、データを配列に格納
	if Not(afGetKanriKbnM) then exit sub
	
	'M_勤怠基本を検索し、データがあれば情報上書き
	if Not(afGetSimebi) then exit sub
	
	call asMakeMonth
	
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
'*  更新履歴　	: 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim apintIdx
Dim agintFcZeeKigyoCnt
	agintFcZeeKigyoCnt = UBound(apstrFcZeeKigyoData, 2) - LBound(apstrFcZeeKigyoData, 2) + 1
	cgstrSecondValueNm	= "valTenpo"						'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"							'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"						'企業毎店舗リストカウント JAVA格納配列名
	call csMoveArray(apstrFcZeeKigyoData,cgintFirst)		'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)			'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,agintFcZeeKigyoCnt,0,0,1,2)	'Java配列セット
	
	cgstrSecondValueNm	= "valBusyo"						'部署リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBusyo"							'部署リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBusyo"						'企業毎部署リストカウント JAVA格納配列名
	call csMoveArray(agstrBusyoData,cgintSecond)			'配列セット(部署)
	call csMakeSecondArray(apstrBusyoResult,agintFcZeeKigyoCnt,0,0,1,2)		'Java配列セット
	
	cgstrSecondValueNm	= "valKanriKbn"						'管理区分リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtKanriKbn"						'管理区分リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntKanriKbn"						'企業毎管理区分リストカウント JAVA格納配列名
	call csMoveArray(agstrKanriKbnData,cgintSecond)			'配列セット(管理区分)
	call csMakeSecondArray(apstrKanriKbnResult,agintFcZeeKigyoCnt,0,0,1,2)	'Java配列セット
	
	call csChgSecondListValue
%>
    <body onload="csChgSecondListValue(frmSearch.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);
    csChgSecondListValue(frmSearch.xselBushoName,0,'NOSELECT',false,true,valBusyo,txtBusyo,cntBusyo);
    frmSearch.xselBushoName.selectedIndex=0;
    csChgSecondListValue(frmSearch.selKanriKbnList,0,'NOSELECT',false,true,valKanriKbn,txtKanriKbn,cntKanriKbn);
    frmSearch.selKanriKbnList.selectedIndex=0;asjDateClear();" onunload="asWindowChk();">    
    <form name="frmSearch" method="post" action="../gbf190/meisai.asp" target="fraMeisai" onsubmit="return false;">
	<table width="620px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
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
				<font id="idYoubiFr">　　　</font>&nbsp;～&nbsp;
			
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
			<input type="button" name="btnDateClear" onclick="(asjDateClear());" style="WIDTH:100%" value="クリア"></td>		</tr>
	<table width="620px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
	<input type="hidden" name="selKigyoList" value="<%=aglngKigyoCd%>">
	<tr height="22">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>" width="70px">
		<font color="white">企業名(E)</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="4">
			<select size="1" id="FcZeeKigyoCdList" name="selFcZeeKigyoList" style="WIDTH:100%" align="left" onchange="asSetTempcd();csChgSecondListValue(frmSearch.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
                       csChgSecondListValue(frmSearch.xselBushoName,this.selectedIndex,null,false,true,valBusyo,txtBusyo,cntBusyo);
                       frmSearch.xselBushoName.selectedIndex=0;csChgSecondListValue(frmSearch.selKanriKbnList,this.selectedIndex,null,false,true,valKanriKbn,txtKanriKbn,cntKanriKbn);
                       frmSearch.selKanriKbnList.selectedIndex=0;">
    
<%
	apstrFcZeeKigyoData(0,0) = CLng(aglngKigyoCd)
	call csMakeList(apstrFcZeeKigyoData,0,1,NULL,false,agintFcZeeKigyoCnt)
%>
			</select>
		</td></tr>
<%
	Dim xIdx
	Dim agstrKigyoAll
	For xIdx = 1 to UBound(apstrFcZeeKigyoData, 2)
		if xIdx = 1 then
			agstrKigyoAll = apstrFcZeeKigyoData(0,1)
		else
			agstrKigyoAll = agstrKigyoAll & "," & apstrFcZeeKigyoData(0,xIdx)
		end if
	Next
%>
	<input type="hidden" name="selKigyoAll" value="<%=agstrKigyoAll%>">
<%
	if cint(agintKbn)=1 then
%>
	<tr height="22px">
		<td width="70px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">店舗名</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="4">
			<select name="selTenpo" style="WIDTH:100%" size="1" onchange="asSetTempcd();">
			</select>
		</td>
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
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="230px">
			<select name="xselBushoName" style="WIDTH:100%" multiple size="3">
			</select>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>" width="70px">
		<font color="white">管理区分</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2" width="230px">
			<select name="selKanriKbnList" style="WIDTH: 100%" multiple size="3">
			</select>
		</td>
	</tr>
	<tr height="22px">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>">
			<input type="radio" name="rdoJugyoin" value="0">社員
			<input type="radio" name="rdoJugyoin" value="1">ＰＡ
			<input type="radio" name="rdoJugyoin" value="ALL" checked>全員	
		</td>
		<td width="70px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">従業員</font></td> 
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<input type="text" name="txtSyainCd" style="width:80px;height:20px" maxlength="8" onblur="asToHankaku();" onfocus="this.focus();"><font id="idSyainNm"></font></td>
	</tr>
	<input type="hidden" name="hidKintaiKbn" value="<%=agintKintaiSyusei%>">
	<input type="hidden" name="hidTenpoKbn" value="<%=agintKbn%>">
	<tr height="22px">
		<td width="70px" nowrap bgcolor="<% = WORK_TABLE_TITLE %>"><font color="white">確認状況</font></td> 
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2" style="border-right-style:none">
			<input type="radio" name="chkRdoConfirm" value="0" checked>未確認
			<input type="radio" name="chkRdoConfirm" value="1">確認済
			<input type="radio" name="chkRdoConfirm" value="ALL">全データ
		<td bgcolor="<% = WORK_TABLE_FIELD %>" width="143px" style="border-left-style:none">　</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" width="80px" align="right">
			<input type="button" name="btnTenpo" onclick="btnclear()" style="WIDTH:100%" value="リセット">
		</td>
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
'*  関数名      : Sub asMakeMonth() 
'*  版数        : 001
'*  機能概要    : 日付HTML作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim apintIdx
%>
<script Language="JavaScript">
<!--

//開始日 曜日セット
function afGetYoubiFr() {
	<% csGetDayname "frmSearch.selDateFrY", "frmSearch.selDateFrM", "frmSearch.selDateFrD","idYoubiFr" %>
}
//終了日 曜日セット
function afGetYoubiTo() {
	<% csGetDayname "frmSearch.selDateToY", "frmSearch.selDateToM", "frmSearch.selDateToD","idYoubiTo" %>
}

//対象期間クリア処理
function asjDateClear() {
    frmSearch.selDateFrY.selectedIndex=0; 
    frmSearch.selDateFrM.selectedIndex=0;
    frmSearch.selDateFrD.selectedIndex=0;
    frmSearch.selDateToY.selectedIndex=0; 
    frmSearch.selDateToM.selectedIndex=0; 
    frmSearch.selDateToD.selectedIndex=0; 
    idYoubiFr.innerText="　　";
    idYoubiTo.innerText="　　";

}

//社員番号　全角⇒半角
function asToHankaku() {	
	<% csToHankaku "frmSearch.txtSyainCd" %>
	<% csIsNumeric2 "frmSearch.txtSyainCd","12","0" %>
}

//検索
function afSearch() {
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
function asChkDate() {
	//日付チェック
	<% csChkDate "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDay" %>
	if (frmSearch.selSearch.value==2){
		<% csChkDate "frmSearch.selYear_S","frmSearch.selMonth_S","frmSearch.selDay_S" %>
	}
	return true;
}

//店舗ｺｰﾄﾞｾｯﾄ
function asSetTempcd() {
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

function asGetData()
'************************************************************************
'*  関数名      : Sub asGetData() as Boolean
'*  版数        : 001
'*  機能概要    : マスタデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功 False:失敗
'*  備考        :
'*  更新履歴　	: 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim xStr
Dim xTemp
Dim xTempData()
Dim apstrTempDay
Dim apstrMonth

	asGetData = false	'初期化

	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & aglngTenpoCd
	agstrMasterResult = cfGetSearchData(xStr,agintKbn,false)
	select case agstrMasterResult
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf182")
		call asDisplayMsg(99)
		exit function
	end select	
	
	xStr = "SELECT 勤怠修正区分 FROM M_企業修正 WHERE 企業CD = " & aglngKigyoCd
	agstrMasterResult = cfGetSearchData(xStr,agintKintaiSyusei,false)
	select case agstrMasterResult
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf182")
		call asDisplayMsg(99)
		exit function
	end select	
	
	if agintKintaiSyusei = "" then agintKintaiSyusei = 0
	
	asGetData = true	'戻値ｾｯﾄ
	
end function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg 
'*  版数        : 001
'*  機能概要    : ﾒｯｾｰｼﾞ文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　	: 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim xMsg

	select case apintMsgCd
	case 1
		xMsg = "店舗マスタが登録されていません"
	case 2
		xMsg = "勤怠基本マスタが登録されていません"
	case 3
		xMsg = "部署マスタが登録されていません"
	case 10
		xMsg = "店舗マスタに必要なデータが存在しませんでした"
	case 30
		xMsg = "部署マスタに必要なデータが存在しませんでした"
	case 99
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gbf190/error.asp?errorMsg=<% = xMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
	
end sub


function afGetKigyoM()
'************************************************************************
'*  関数名      : afGetKigyoM() 
'*  版数        : 001
'*  機能概要    : FCジー企業の企業データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴　	: 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim xStr
Dim xTemp
Dim xTempData()
Dim xTempData2()
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xStr = "SELECT M_企業.企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
	xStr = xStr & " LEFT JOIN M_企業修正"
	xStr = xStr & " ON M_企業.企業CD=M_企業修正.企業CD"
	xStr = xStr & " WHERE M_企業.企業CD=" & aglngKigyoCd
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT M_企業.企業CD AS 企業CD,M_企業.企業略称,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_企業.企業CD=FC_店舗.企業CD"
	xStr = xStr & " LEFT JOIN M_企業修正"
	xStr = xStr & " ON M_企業.企業CD=M_企業修正.企業CD"
	xStr = xStr & " ORDER BY 1"
	'検索データの取得
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_SUCCESS
		call asSortByValueHairetu(xTempData,apstrFcZeeKigyoData,CLng(aglngKigyoCd),0,0)
		apstrFcZeeKigyoData(0,0) = 0
		apstrFcZeeKigyoData(1,0) = "（自企業）"
	case SQL_DATA_NONE
		'データ無し処理
		call asDisplayMsg(10)
		exit function
	case SQL_NG
		'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf182")
		call asDisplayMsg(99)
		exit function
	end select
	
	'決算日を求める
	Dim apstrKessanM	'決算月
	Dim apstrKessanD	'決算日
	Dim agintNendoFlg	'年度ﾌﾗｸﾞ
	Dim agintGetudoFlg	'月度ﾌﾗｸﾞ
	apstrKessanM = cfZeroFmt(apstrFcZeeKigyoData(2,0),2)	'決算月
	apstrKessanD = cfZeroFmt(apstrFcZeeKigyoData(3,0),2)	'決算日
	agintNendoFlg = cint(apstrFcZeeKigyoData(4,0))		'年度ﾌﾗｸﾞ
	agintGetudoFlg = cint(apstrFcZeeKigyoData(5,0))		'月度ﾌﾗｸﾞ
	apstrDefDay = Format(apstrSysDate,"yyyy/mm/dd")
	'初期表示月度を検索
	call csGetGetudo(apstrDefDay,apstrKessanD,agintGetudoFlg,apstrDefMonth)
	'初期表示年度を検索
	apstrDefYear = cfGetTaisyoNendo(apstrDefMonth,apstrKessanM,apstrKessanD,agintNendoFlg,agintGetudoFlg)
	'月度開始日取得
	call csGetGetudoDate(apstrDefMonth,apstrKessanD,agintGetudoFlg,apstrStartDay,apstrEndDay) '月度開始日取得
	
	
	afGetKigyoM = true	'戻値セット
	
end function


function afGetTenpoM()
'************************************************************************
'*  関数名      : afGetTenpoM() 
'*  版数        : 001
'*  機能概要    : 検索条件の店舗データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴　	: 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim xStr
Dim xTemp
Dim xTempData()
Dim apstrSysDate
Dim apstrDateF
Dim apstrDateT
	
	afGetTenpoM = false		'戻り値初期化
	
	
	'本日月度の最終日取得(決算日より求める)
	apstrSysDate = format(cfSetdatetime(),"yyyy/mm/dd")			'日付取得
	
	xStr = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xStr,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf182")
		call asDisplayMsg(99)
		exit function
	end select

	call csGetGetudoDate(apstrSysDate,xTempData(0,0),xTempData(0,0),apstrDateF,apstrDateT)
	
	'SQL文作成
	xStr = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
	xStr = xStr & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	xStr = xStr & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	xStr = xStr & " WHERE (M_店舗.企業CD = " & aglngKigyoCd & " OR FCｻﾞｰ企業CD=" & aglngKigyoCd & ")"
	xStr = xStr & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xStr = xStr & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xStr = xStr & " ELSE '9999/99/99' END)>='" & apstrDateF & "'"
	xStr = xStr & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
	
	'検索データの取得
	apstrTenpoResult = cfMkArraySearchData(xStr,aglngTenpoCnt,xTempData,false)
	select case apstrTenpoResult
	case SQL_SUCCESS
		call asSortByValueHairetu(xTempData,apstrTenpoData,CLng(aglngKigyoCd),0,0)
		Dim apintIdx2
		For apintIdx2 = 0 to UBound(apstrTenpoData,2)
			if CStr(apstrTenpoData(0,apintIdx2)) = CStr(aglngKigyoCd) then
				apstrTenpoData(0,apintIdx2) = 0
			end if
		Next
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(10)
		exit function
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf182")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetTenpoM = true		'戻り値セット
	
end function


function afGetBusyoM()
'************************************************************************
'*  関数名      : afGetBusyoM() 
'*  版数        : 001
'*  機能概要    : 検索条件の部署データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴　  : 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim xStr
Dim xTempData()
	
	afGetBusyoM = false		'戻り値初期化
	
	'SQL文作成
	xStr = "SELECT M_部署.企業CD, 部署CD, 部署名称 FROM M_部署 WHERE 企業CD =" & aglngKigyoCd
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT M_部署.企業CD, 部署CD, 部署名称 FROM M_部署"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_部署.企業CD=FC_店舗.企業CD"
	xStr = xStr & " ORDER BY 企業CD, 部署CD"
	'検索データの取得
	apstrBusyoResult = cfMkArraySearchData(xStr,aglngBusyoCnt,xTempData,false)
	select case apstrBusyoResult
	case SQL_SUCCESS
		call asSortByValueHairetu(xTempData,agstrBusyoData,CLng(aglngKigyoCd),0,0)
		Dim apintIdx2
		For apintIdx2 = 0 to UBound(agstrBusyoData,2)
			if CStr(agstrBusyoData(0,apintIdx2)) = CStr(aglngKigyoCd) then
				agstrBusyoData(0,apintIdx2) = 0
			end if
		Next
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(30)
		exit function
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetBusyoM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf182")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetBusyoM = true		'戻り値セット
	
end function


function afGetKanriKbnM()
'************************************************************************
'*  関数名      : afGetKanriKbnM() 
'*  版数        : 001
'*  機能概要    : 検索条件の管理区分データ取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴　	: 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim xStr
Dim xTempData()
	
	afGetKanriKbnM = false		'戻り値初期化
	
	'SQL文作成
	xStr = "SELECT M_管理区分.企業CD, 管理区分CD, 管理区分名称 FROM M_管理区分 WHERE 企業CD =" & aglngKigyoCd
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT M_管理区分.企業CD, 管理区分CD, 管理区分名称 FROM M_管理区分"
	xStr = xStr & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aglngKigyoCd & ") FC_店舗"
	xStr = xStr & " ON M_管理区分.企業CD=FC_店舗.企業CD"
	xStr = xStr & " ORDER BY 企業CD, 管理区分CD"
	'検索データの取得
	apstrKanriKbnResult = cfMkArraySearchData(xStr,aglngKanriKbnCnt,xTempData,false)
	select case apstrKanriKbnResult
	case SQL_SUCCESS
		call asSortByValueHairetu(xTempData,agstrKanriKbnData,CLng(aglngKigyoCd),0,0)
		Dim apintIdx2
		For apintIdx2 = 0 to UBound(agstrKanriKbnData,2)
			if CStr(agstrKanriKbnData(0,apintIdx2)) = CStr(aglngKigyoCd) then
				agstrKanriKbnData(0,apintIdx2) = 0
			end if
		Next
	case SQL_NG
	'DBエラー時処理
		call csOutputLogTxt(err.number, "afGetKanriKbnM(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf182")
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetKanriKbnM = true		'戻り値セット
	
end function

function afGetSimebi()
'************************************************************************
'*  関数名      : afGetSimebi()
'*  版数        : 001
'*  機能概要    : 検索条件の締日取得
'*  引数        : 無し
'*  戻り値      : True : 成功  False : 失敗
'*  備考        : 
'*  更新履歴　	: 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim xStr

	afGetSimebi = false
	'SQL文作成
	xStr = "SELECT 締日,月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd 
	'検索データの取得
	agstrSimebiResult = cfMkArraySearchData(xStr,agintSimebiCnt,agstrSimebi,false)
	select case agstrSimebiResult
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetSimebi(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gbf181")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		afGetSimebi = true
		exit function
	end select
	
	'初期表示月度を上書き
	call csGetGetudo(apstrDefDay,agstrSimebi(0,0),agstrSimebi(1,0),apstrDefMonth)
	'月度開始日を上書き
	call csGetGetudoDate(apstrDefMonth,agstrSimebi(0,0),agstrSimebi(1,0),apstrStartDay,apstrEndDay) 

	afGetSimebi = true
	
end function

Sub asInsertHairetu(inHairetu(),ByRef outHairetu(),insertHairetu())
'************************************************************************
'*  関数名      : Sub asInsertHairetu() 
'*  版数        : 001
'*  機能概要    : 先頭に指定配列を挿入する
'*  引数        : inHairetu : 挿入前配列
'*              : outHairetu: 挿入後配列(OUT)
'*              : insertHairetu: 先頭に挿入する配列の値
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim	apintIdx1		'繰返し処理用添え字
Dim	apintIdx2		'繰返し処理用添え字
Dim	apintFirst		'1次元繰返し処理用添え字
Dim	apintSecond		'2次元繰返し処理用添え字
Dim apintIdxChk

on error resume next

	apintFirst = UBound(inHairetu,1)
	apintSecond = UBound(inHairetu,2)
	if isNull(insertHairetu) then
		Redim outHairetu(apintFirst,apintSecond)
		apintIdxChk = 0
		' コピーのみで返却
		For apintIdx2 = 0 to apintSecond
			For apintIdx1 = 0 to apintFirst
				outHairetu(apintIdx1,apintIdx2) = inHairetu(apintIdx1,apintIdx2)
			Next
		Next
	else
		' 挿入列を先頭に
		Redim outHairetu(apintFirst,apintSecond + 1)
		For apintIdx1 = 0 to apintFirst
			if apintIdx1 <= UBound(insertHairetu) then
				outHairetu(apintIdx1,0) = insertHairetu(apintIdx1)
			end if
		Next
		apintIdxChk = 1
		' 残りをコピー
		For apintIdx2 = 0 to apintSecond
			For apintIdx1 = 0 to apintFirst
				outHairetu(apintIdx1,apintIdx2 + 1) = inHairetu(apintIdx1,apintIdx2)
			Next
		Next
	end if
end Sub

Sub asSortByValueHairetu(inHairetu(),ByRef outHairetu(),xSelectVal,xSelectIdx1,xSortIdx2)
'************************************************************************
'*  関数名      : Sub asSortByValueHairetu() 
'*  版数        : 001
'*  機能概要    : 指定した値を持つ列を、指定した位置にソートする
'*  引数        : inHairetu : ソート前配列
'*              : outHairetu: ソート後配列(OUT)
'*              : xSelectVal: 指定値
'*              : xSelectIdx1: 指定値の１次Index位置
'*              : xSortIdx2: 指定値の列の移動先２次Index位置
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　  : 2008/12/25 Rev 8.12.25 新規作成  by T.Yamamura
'************************************************************************
Dim	apintIdx1		'繰返し処理用添え字
Dim	apintIdx2		'繰返し処理用添え字
Dim	apintFirst		'1次元繰返し処理用添え字
Dim	apintSecond		'2次元繰返し処理用添え字
Dim apintIdxChk1
Dim apintIdxChk2

on error resume next

	apintFirst = UBound(inHairetu,1)
	apintSecond = UBound(inHairetu,2)
	Redim outHairetu(apintFirst,apintSecond)
	apintIdxChk1 = 0
	apintIdxChk2 = 0
	' 指定値の列をコピー
	For apintIdx2 = 0 to apintSecond
		if CStr(inHairetu(xSelectIdx1,apintIdx2)) = CStr(xSelectVal) then
			' 一致
			For apintIdx1 = 0 to apintFirst
				outHairetu(apintIdx1,xSortIdx2 + apintIdxChk1) = inHairetu(apintIdx1,apintIdx2)
			Next
			apintIdxChk1 = apintIdxChk1 + 1
		end if
	Next
	' 残りをコピーする
	For apintIdx2 = 0 to apintSecond
		if CStr(inHairetu(xSelectIdx1,apintIdx2)) = CStr(xSelectVal) then
			apintIdxChk1 = apintIdxChk1 - 1
			apintIdxChk2 = apintIdxChk2 - 1
		else
			For apintIdx1 = 0 to apintFirst
				if apintIdx2 < xSortIdx2 then
					outHairetu(apintIdx1,apintIdx2 + apintIdxChk2) = inHairetu(apintIdx1,apintIdx2)
				elseif apintIdx2 = xSortIdx2 then
					outHairetu(apintIdx1,apintIdx2 + apintIdxChk1 + apintIdxChk2) = inHairetu(apintIdx1,apintIdx2)
				else
					outHairetu(apintIdx1,apintIdx2 + apintIdxChk1) = inHairetu(apintIdx1,apintIdx2)
				end if
			Next
		end if
	Next
end Sub
%>
