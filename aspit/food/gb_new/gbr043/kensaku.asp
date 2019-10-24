<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/2/24 Ver 10.2.24 帳票SVF対応、SVR対応 By 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();


//プレビューボタン押下時チェック
function afNengetuChk()
{
	if (frmKensaku.hidHizukePhase.value == 0){
	//(月度指定時）
		var xDate;
		xDate = frmKensaku.Taisho_Year.value + '/' + frmKensaku.Taisho_Month.value;
		if (frmKensaku.hidMonth.value<xDate){
			alert("未来データの入力はできません");
			return false;
		}
		return true;

	}else{

	//(日付範囲指定時）
		var xStartDate = new Date(frmKensaku.selHizuke_StartY.value + '/' + frmKensaku.selHizuke_StartM.value + '/' + frmKensaku.selHizuke_StartD.value)
		var xEndDate = new Date(frmKensaku.selHizuke_EndY.value + '/' + frmKensaku.selHizuke_EndM.value + '/' + frmKensaku.selHizuke_EndD.value)
		var xhidDate = frmKensaku.hidDate.value
		var xToday = new Date(parseFloat(xhidDate.substr(0,4)),parseFloat(xhidDate.substr(5,2)),parseFloat(xhidDate.substr(8,2)) )

		//日付妥当性チェック(開始日)
		<% csChkDate "frmKensaku.selHizuke_StartY","frmKensaku.selHizuke_StartM","frmKensaku.selHizuke_StartD" %>
		                 // (終了日)
		<% csChkDate "frmKensaku.selHizuke_EndY","frmKensaku.selHizuke_EndM","frmKensaku.selHizuke_EndD" %>

		//開始日 <= 終了日
		<% csDatecompare "frmKensaku.selHizuke_StartY", "frmKensaku.selHizuke_StartM", "frmKensaku.selHizuke_StartD", _
					 "frmKensaku.selHizuke_EndY","frmKensaku.selHizuke_EndM","frmKensaku.selHizuke_EndD" %>
		//終了日 <= 本日	
		if (xEndDate > xToday){
			alert("未来データの入力はできません");
			return false;
		}
		//開始日～終了日は１ヶ月以下
		xStartDate.setMonth(xStartDate.getMonth()+1);
		xStartDate.setDate(xStartDate.getDate()-1);
		if ((xStartDate<xEndDate)==true){
			alert("設定可能な日付の範囲を超えています。");
			return false;
		}		
		return true;		
	}
}

//クッキー取得、ラジオボタンセット
function asjSetRdo(){
	var xRdoVal
	xRdoVal = csGetCookie("RdoVal");
	if (xRdoVal==""){xRdoVal=0}
	frmKensaku.rdoHizuke[xRdoVal].checked = true
	frmKensaku.hidHizukePhase.value = xRdoVal
	
	if(frmKensaku.hidHizukePhase.value == 1){
		asjSetHizuke();
		afGetYoubi_Start();
		afGetYoubi_End();
	}else{
		asjSetGatsudo();
	}
}
//クッキー設定
function asjSetCookie(){
	csSetCookie("RdoVal",frmKensaku.hidHizukePhase.value);
}

//-->
</script>

</head>

<%
call csGetCookie
call csSetCookie
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果データ
Dim agstrBusyoData()			'部署データ検索結果
Dim aglngBusyoCnt				'部署データ検索結果件数
Dim agstrKanriKubunData()		'管理区分データ検索結果
Dim aglngKanriKubunCnt			'管理区分データ検索結果件数

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim agintTenpoKbn				'店舗区分（0：店舗 1:本部）
Dim agstrSql					'SQL文
Dim	agstrMonth					'今月度
Dim agstrToday					'当日度
Dim apstrStartDay               '月度開始日
Dim apstrEndDay					'月度終了日
Dim apintStartY					'月度開始日（年）
Dim apintStartM					'月度開始日（月）
Dim	apintStartD					'月度開始日（日）
Dim	agstrMonthK					'今月度(決算)
Dim apstrStartDayK              '月度開始日(決算)
Dim apstrEndDayK				'月度終了日(決算)
Dim agstrAllKigyoCd

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/2/24 Ver 10.2.24 帳票SVF対応、SVR対応 By 大庭
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID

	'ＤＢ接続
	if cfConnectDatabase = false then exit sub		

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'検索条件の店舗データ取得
	agintTenpoKbn=1
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

	' 検索条件の部署データを取得
	If afGetBusyo() = False Then
		Call asErrorHTML
		Exit Sub
	End If

	' 検索条件の管理区分を取得
	If afGetKanriKubun() = False Then
		Call asErrorHTML
		Exit Sub
	End If

	'HTML作成
	call asMakeHTML
	
	'ＤＢ切断
	call cfCloseDatabase	
	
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
'*  更新履歴　: 2010/2/24 Ver 10.2.24 帳票SVF対応、SVR対応 By 大庭
'************************************************************************
Dim aplngIdx			'ループカウンタ
Dim apintYear
Dim apintMonth
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
	
	apstrTempDay=cfSetDatetime
	
	apstrSQL = "SELECT 締日,月度ﾌﾗｸﾞ FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asMakeHTML(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gbr043")
		agintError = 99
		call asErrorHTML
		exit sub
	case SQL_DATA_NONE
		'企業マスタの月度情報使用
		agstrMonth=agstrMonthK
		apstrStartDay=apstrStartDayK
		apstrEndDay=apstrEndDayK
	end select
	
	call csGetGetudo(apstrTempDay,apstrTemp(0,0),apstrTemp(1,0),agstrMonth)	'月度取得
	call csGetGetudoDate(agstrMonth,apstrTemp(0,0),apstrTemp(1,0),apstrStartDay,apstrEndDay)
	
	'年度指定時　デフォルト値
	apintYear  = cint(DatePart("yyyy",agstrMonth))
	apintMonth = month(agstrmonth)

	'日付範囲指定時　開始日デフォルト時	
	apintStartY = cint(DatePart("yyyy",apstrStartDay))
	apintStartM = cint(DatePart("m",apstrStartDay))
	apintStartD= cint(DatePart("d",apstrStartDay))

	agstrToday = apstrTempDay	'当日度
%>

	<!--HTML本文開始-->
	<body onload="asjSetRdo();"
	      onunload="afjWinClose();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<!--検索条件-->
	<table ALIGN="center" WIDTH="550px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">

	<tr>
		<td WIDTH="60px" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">日付指定</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<input type="radio" name="rdoHizuke" value="1" checked onclick="asjSetGatsudo();" >月度指定
			<input type="radio" name="rdoHizuke" value="2" onclick="asjSetHizuke();afGetYoubi_Start();afGetYoubi_End();">日付範囲指定
		</td>
		<td align="center" bgcolor="<%=WORK_TABLE_FIELD%>">
			<input align="center" type="button" style="width:80px" value="入力リセット" name="btnReset"
			 onclick="reset();asjSetGatsudo();asjSetRdo();afjWinClose();">
		</td>
	</tr>
	<tr>
		<td WIDTH="60px" bgcolor="<% = WORK_TABLE_TITLE %>">
			<div id="divTitleHtml"></div>	
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
			<div id="divNenHtml"></div>
		</td>
	</tr>

	<tr>
		<td WIDTH="60px" bgcolor="<% = WORK_TABLE_TITLE %>">
			<font color="white">店舗名</font>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="2">
			<select name="selTenpo" style="WIDTH: 100%" multiple size="3">
				<option selected value="NOSELECT">選択無し</option>
			<%
				for i=0 to agvalTblCnt-1
			%>
					<option value="<%= agvalTblData(0,i) %>"><% = agvalTblData(1,i) %></option>
			<%
				next
			%>
			</select>
		</td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" align="center">
			<input type ="button" value="店舗検索" name="btnTenpoSubWin"
		     onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=apstrStartDayK%>',null,3,'',undefined,12)">
		</td>
	</tr>
	<tr>
		<td width="60px" bgcolor="<%= WORK_TABLE_TITLE %>" >
			<font color="white">部署名</font>
		</td>
		<td bgcolor="<%= WORK_TABLE_FIELD %>">
			<select name="selBusyo" style="WIDTH: 100%" multiple size="3">
				<option selected value="0">選択無し</option>
<%			For i = 0 To aglngBusyoCnt - 1
%>				<option value="<%= agstrBusyoData(0, i) %>"><%= agstrBusyoData(1, i) %></option>
<%			Next
%>			</select>
		</td>
		<td width="60px" bgcolor="<%= WORK_TABLE_TITLE %>">
			<font color="white">管理区分</font>
		</td>
		<td bgcolor="<%= WORK_TABLE_FIELD %>">
			<select name="selKanriKubun" style="WIDTH: 100%" multiple size="3">
				<option selected value="0">選択無し</option>
<%			For i = 0 To aglngKanriKubunCnt - 1
%>				<option value="<%= agstrKanriKubunData(0, i) %>"><%= agstrKanriKubunData(1, i) %></option>
<%			Next
%>			</select>
		</td>
	</tr>

	<tr height="22px">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">従業員区分</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>">
			<input type="radio" name="cbxJugyoin" value="0" onclick="rdoJugyoin.value=this.value">社員
			<input type="radio" name="cbxJugyoin" value="1" onclick="rdoJugyoin.value=this.value">ＰＡ
			<input type="radio" name="cbxJugyoin" value="2" checked onclick="rdoJugyoin.value=this.value">全員
			<input type="hidden" name="rdoJugyoin" value="2"></td>
		<td nowrap bgcolor="<%= WORK_TABLE_TITLE %>">
			<font color="white">表示所属</font>
		</td>
		<td nowrap bgcolor="<%= WORK_TABLE_FIELD %>">
			<input type="radio" name="rdoHyoujiSyozoku" value="0">現所属
			<input type="radio" name="rdoHyoujiSyozoku" value="1" checked>入力実績
		</td>
	</tr>
<%'2009/01/14 add start by kita%>
	<tr height="22px">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">応援</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
			<input type="radio" name="rdoOuen" value="0" onclick="hidOuen.value=this.value" checked>応援表示無し
			<input type="radio" name="rdoOuen" value="1" onclick="hidOuen.value=this.value">応援表示有り
			<input type="hidden" name="hidOuen" value="0"></td>
	</tr>
<%'2009/01/14 add end by kita%>
	<tr height="22px">
		<td nowrap bgcolor="<% = WORK_TABLE_TITLE %>">
		<font color="white">ｿｰﾄ(改頁)順</font></td>
		<td nowrap bgcolor="<% = WORK_TABLE_FIELD %>" colspan="3">
			<select name="selSort" style="WIDTH: 468px">
				<option selected value="0">0:店舗(改頁), 従業員区分</option>
				<option value="1">1:店舗(改頁), 従業員コード</option>
				<option value="2">2:店舗, 部署(改頁), 従業員区分</option>
				<option value="3">3:店舗, 部署(改頁), 従業員コード</option>
				<option value="4">4:店舗, 部署, 管理区分(改頁), 従業員区分</option>
				<option value="5">5:店舗, 部署, 管理区分(改頁), 従業員コード</option>
			</select>
		</td>
	</tr>
	</table>
	</td>
	</tr>
	</table>
	
		<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
		<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
		<input type="hidden" name="hidSessionId" value="<% = agstrSessionID %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidMonth" value="<%=agstrMonth%>"> 
		<input type="hidden" name="hidDate"  value="<%=agstrToday%>">
		<input type="hidden" name="hidHizukePhase">
		<input type="hidden" name="hidScreenId" value="3">
	</form>

	<script Language="JavaScript">
	<!--
	
	//月度指定選択時innerHTMLセット
	function asjSetGatsudo(){
		var xHtml		
		xHtml= "<font color='white'>年月</font>"
		JavaScript:document.getElementById("divTitleHtml").innerHTML = xHtml;
		
		//年	
		xHtml= "<select size='1' name='Taisho_Year' style='HEIGHT: 20px; WIDTH: 55px'>"
		<% for aplngIdx = apintYear-2 to  apintYear+1 %>
			<% if (aplngIdx = apintYear) then %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<% else %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>			
		<% next%>
		xHtml= xHtml + "</select> 年 "
		//月
		xHtml= xHtml + "<select size='1' name='Taisho_Month' style='HEIGHT: 20px; WIDTH: 40px'>"
		<% for aplngIdx = 1 to  12 %>
			<% if (aplngIdx = apintMonth) then %>
				xHtml= xHtml + "<option value='<%=right("00" & aplngIdx,2)%>' selected><%=aplngIdx%></option>"
			<% else %>
				xHtml= xHtml + "<option value='<%=right("00" & aplngIdx,2)%>'><%=aplngIdx%></option>"
			<% end if %>
		<% next %>
		xHtml= xHtml + "</select> 月度"
			
		JavaScript:document.getElementById("divNenHtml").innerHTML = xHtml;
		document.frmKensaku.hidHizukePhase.value = 0;
	}
	
	//日付範囲指定選択時innerHTMLセット
	function asjSetHizuke(){
		var xHtml
		xHtml= "<font color='white'>年月日</font>"
		JavaScript:document.getElementById("divTitleHtml").innerHTML = xHtml;
		
		//日付指定　開始日　(デフォルト：月度開始日)
		//年
		xHtml= "<select size='1' name='selHizuke_StartY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_Start();'>"
		<% for aplngIdx = apintStartY - 2 to  apintStartY + 1	%>
			<% if (aplngIdx = apintStartY ) then	%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 年 "
		//月
		xHtml= xHtml + "<select size='1' name='selHizuke_StartM' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>"
		<% for aplngIdx = 1 to 12	%>
			<% if (aplngIdx = apintStartM ) then %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 月 "		
		//日
		xHtml= xHtml + "<select size='1' name='selHizuke_StartD' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>"
		<% for aplngIdx = 1 to 31 %>
			<% if (aplngIdx = apintStartD ) then %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 日<font id='idYoubi_Start'></font> ～ "
					
		//日付指定  終了日 (デフォルト：システム日付)
		//年
		xHtml= xHtml + "<select size='1' name='selHizuke_EndY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_End();'>"
		<% for aplngIdx = datepart("yyyy",agstrToday)-2 to  datepart("yyyy",agstrToday)+1	%>
			<% if (aplngIdx = datepart("yyyy",agstrToday)) then	%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 年 "
		//月
		xHtml= xHtml + "<select size='1' name='selHizuke_EndM' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>"
		<% for aplngIdx = 1 to 12	%>
			<% if (aplngIdx = datepart("m",agstrToday)) then %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 月 "		
		//日
		xHtml= xHtml + "<select size='1' name='selHizuke_EndD' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>"
		<% for aplngIdx = 1 to 31 %>
			<% if (aplngIdx = datepart("d",agstrToday)) then %>
				xHtml= xHtml + "<option value='<%=aplngIdx%>' selected><%=aplngIdx%></option>"
			<%else%>
				xHtml= xHtml + "<option value='<%=aplngIdx%>'><%=aplngIdx%></option>"
			<% end if %>		
		<% next %>
		xHtml= xHtml + "</select> 日<font id='idYoubi_End'></font>"			
	
		JavaScript:document.getElementById("divNenHtml").innerHTML = xHtml;
		document.frmKensaku.hidHizukePhase.value = 1;
	}
	
	//開始日 曜日セット
	function afGetYoubi_Start()
	{
		<% csGetDayname "document.frmKensaku.selHizuke_StartY", _
						"document.frmKensaku.selHizuke_StartM", _
						"document.frmKensaku.selHizuke_StartD","idYoubi_Start" %>
	}
	//終了日 曜日セット
	function afGetYoubi_End()
	{
		<% csGetDayname "document.frmKensaku.selHizuke_EndY", _
						"document.frmKensaku.selHizuke_EndM", _
						"document.frmKensaku.selHizuke_EndD","idYoubi_End" %>
	}
	
	//店舗検索ウィンドウclose
	function afjWinClose(){
		if(window.subWin){
			window.subWin.close();
		}
	}
	//-->	
	</script>
	</body>
	</html>
<%	

	call csOpenTenpoSubWinS_multiChk
	
End Sub
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/2/24 Ver 10.2.24 帳票SVF対応、SVR対応 By 大庭
'************************************************************************
dim xSql	'SQL文

Dim xTempData()
Dim xTemp
Dim xIdx
Dim xOldKigyoCd
	
	afGetTenpo = false		'戻り値初期化

	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr043")
		agintError = SQL_NG
		exit function
	end select

	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),agstrMonthK)	'月度取得
	call csGetGetudoDate(agstrMonthK,xTempData(0,0),xTempData(1,0),apstrStartDayK,apstrEndDayK) '月度開始日取得
	
	'店舗マスタからデータ取得	
	Select Case cfGetTenpoSVR(aglngKigyoCd, SESSION("LogonID"),apstrStartDayK, 9, agvalTblCnt, agvalTblData, false)	
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr043")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	'全企業分の企業ｺｰﾄﾞを格納(カンマ編集値)
	for xIdx = 0 to agvalTblCnt-1
		if xIdx = 0 then
			agstrAllKigyoCd = left(agvalTblData(0,xIdx),8)
			xOldKigyoCd = left(agvalTblData(3,xIdx),8)
		end if 
		if ccur(xOldKigyoCd) <> ccur(left(agvalTblData(3,xIdx),8)) then
			agstrAllKigyoCd =  agstrAllKigyoCd &", "& left(agvalTblData(3,xIdx),8)
			xOldKigyoCd = left(agvalTblData(3,xIdx),8)
		end if		
	next	
	
	afGetTenpo = true
	
End function
%>

<%
Function afGetBusyo()
'************************************************************************
'*  関数名　　: Function afGetBusyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部署データを取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/2/24 Ver 10.2.24 帳票SVF対応、SVR対応 By 大庭
'************************************************************************
	Dim xSql

	afGetBusyo = False

	xSql = "select 部署CD, 部署名称 from M_部署 "
	xSql = xSql & " where 企業CD in (" & agstrAllKigyoCd & ")"
	xSql = xSql & " order by case when 企業CD=" & session("Wk_ComCd") & " then 0 else 企業CD end, 部署CD "

	Select Case cfMkArraySearchData(xSql, aglngBusyoCnt, agstrBusyoData,false)
		Case SQL_NG
		call csOutputLogTxt(err.number, "afGetBusyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr043")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			aglngBusyoCnt = 0
	End Select

	afGetBusyo = True
	Exit Function
End Function
%>

<%
Function afGetKanriKubun()
'************************************************************************
'*  関数名　　: Function afGetKanriKubun() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の管理区分データを取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/2/24 Ver 10.2.24 帳票SVF対応、SVR対応 By 大庭
'************************************************************************
	Dim xSql

	afGetKanriKubun = False

	xSql = "select 管理区分CD, 管理区分名称 from M_管理区分 "
	xSql = xSql & " where 企業CD in (" & agstrAllKigyoCd & ")"
	xSql = xSql & " order by case when 企業CD=" & session("Wk_ComCd") & " then 0 else 企業CD end, 管理区分CD "

	Select Case cfMkArraySearchData(xSql, aglngKanriKubunCnt, agstrKanriKubunData,false)
		Case SQL_NG
			agintError = 99
		call csOutputLogTxt(err.number, "afGetKanriKubun(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr043")
			Exit Function
		Case SQL_DATA_NONE
			aglngKanriKubunCnt = 0
	End Select

	afGetKanriKubun = True
	Exit Function
End Function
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
'*  更新履歴　: 2010/2/24 Ver 10.2.24 帳票SVF対応、SVR対応 By 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gbr040/error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
