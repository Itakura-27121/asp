<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2007/12/04 Rev 7.12.4 新規作成  by 山村
'*          　　　: 2009/06/08 Rev 9.6.8   PF2次フェーズ対応 by 北原
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//プレビューボタン押下時チェック
function afNengetuChk()
{
	var xStartDate = new Date(frmKensaku.selHizuke_StartY.value,frmKensaku.selHizuke_StartM.value,frmKensaku.selHizuke_StartD.value)
	var xEndDate = new Date(frmKensaku.selHizuke_EndY.value,frmKensaku.selHizuke_EndM.value,frmKensaku.selHizuke_EndD.value)
	var xhidDate = frmKensaku.hidDate.value
	var xToday = new Date(parseFloat(xhidDate.substr(0,4)),parseFloat(xhidDate.substr(5,2)),parseFloat(xhidDate.substr(8,2)) )
		
	//日付妥当性チェック
	<% csChkDate "frmKensaku.selHizuke_StartY","frmKensaku.selHizuke_StartM","frmKensaku.selHizuke_StartD" %>
	<% csChkDate "frmKensaku.selHizuke_EndY","frmKensaku.selHizuke_EndM","frmKensaku.selHizuke_EndD" %>

	//開始日 <= 終了日
	<% csDatecompare "frmKensaku.selHizuke_StartY", "frmKensaku.selHizuke_StartM", "frmKensaku.selHizuke_StartD", _
				     "frmKensaku.selHizuke_EndY","frmKensaku.selHizuke_EndM","frmKensaku.selHizuke_EndD" %>
	//店舗未選択時			     
	if (frmKensaku.selTenpo.value==""){
		alert("店舗を選択してください")
		return false;
	}
	//by Seike
	return true;		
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

//クッキー取得、ラジオボタンセット
function asjGetCookie()
{
	var xrdoJouken = csGetCookie("RdoJouken");
	
	// 出力条件
	if (xrdoJouken==""){xrdoJouken=0}
	frmKensaku.rdoJouken[xrdoJouken].checked = true
	frmKensaku.hidJouken.value = xrdoJouken
}
//クッキー保存
function asjSetCookie()
{
	csSetCookie("RdoJouken",frmKensaku.hidJouken.value);

}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

//企業CDのセット
function csSetKigyoCd(xIndex,xFcKubun){
	if (xIndex!=0){
		if (xIndex==1 && xFcKubun==2){
			frmKensaku.hidSelectKigyoCd.value=frmKensaku.hidKigyoCd.value;
		}else{
			frmKensaku.hidSelectKigyoCd.value=frmKensaku.selKigyo[xIndex].value;
　		}
　		document.frmKensaku.btnTenpo.disabled=false;
　	}else{
　		frmKensaku.hidSelectKigyoCd.value='';
　		//document.frmKensaku.btnTenpo.disabled=true;
　	}
}

// 企業選択変更時処理
function asOnChangeSelKigyo()
{
	
	// 店舗検索ボタンの使用可・不可設定
	if (frmKensaku.selKigyo.options[frmKensaku.selKigyo.selectedIndex].value == "NOSELECT") {
		// 『選択無し』が選択された場合
		frmKensaku.btnTenpo.disabled = true;
	} else {
		// 企業が選択されている場合
		frmKensaku.btnTenpo.disabled = false;
	}
	
	// 店舗セレクトボックスを『選択無し』のみ選択状態にする
	var i
	for (i = 0; i < frmKensaku.selTenpo.length - 1; i++) {
		if (frmKensaku.selTenpo.options[i].value == "NOSELECT") {
			frmKensaku.selTenpo.options[i].selected = true;
		} else {
			frmKensaku.selTenpo.options[i].selected = false;
		}
	}
}

-->
</script>

</head>

<%
'クッキー関数呼び出し
call csGetCookie
call csSetCookie
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apstrSessionID				'セッションID
Dim apstrPrcID                  'プロシージャID（GAR640;通常 or GAR643;SVR）

Dim apvalTblData()				'検索結果データ
Dim apvalTblCnt					'検索結果件数

Dim apintError					'エラー処理コード
Dim apstrSysDate				'システム日付
Dim apintTenpoKbn				'店舗区分（0:店舗 1:本部 2:配送部門）

Dim apHaihuTbl()				'配布方法データ
Dim apHaihuCnt					'配布方法データ件数

Dim apstrTenpoData()			'検索結果データ
Dim apintTenpoCnt				'検索結果件数
Dim apstrKitenbi		        '基点日
Dim apintFcKubun		        'FC区分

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
'*  更新履歴　: 2007/12/4 Rev 7.12.4 新規作成  by 山村
'************************************************************************
	
	'ログイン情報から変数に格納
	aplngKigyoCd   = Session("wk_ComCD")
	aplngTenpoCd   = Session("wk_BrcCD")
	apstrSessionID = session.SessionID
	apstrPrcID     = Session("PROCID")   
	'システム日付取得
	apstrSysDate=cfSetDatetime
	
	'データベース接続
	if not cfConnectDatabase then
		'接続ｴﾗｰ
		call asErrorHTML(99)
		exit sub
	end if

	'検索条件の企業データ取得
	if Not (afGetKigyo()) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の配布方法データ取得
	if afGetHaihu() = false then
		call asErrorHTML
		exit sub
	end if
	
    'データベース接続解除
	call cfCloseDatabase

	'HTML作成
	call asEditHTML
	
End Sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/11/19 Rev 7.11.19 新規作成  by 弥富
'*          　: 2009/06/08 Rev 9.6.8   店舗検索ウィンドウの追加 by 北原
'*      　　　: 2010/04/19 Rev 10.4.19 配布方法の取得修正 by 弓山
'************************************************************************

Dim xIdx		   'ｶｳﾝﾀ
Dim aplngIdx	   'ｶｳﾝﾀ

Dim	xintStartY     '対象期間開始日（年）
Dim	xintStartM     '対象期間開始日（月）
Dim	xintStartD     '対象期間開始日（日）
Dim	xintEndY	   '対象期間終了日（年）
Dim	xintEndM       '対象期間終了日（月）
Dim	xintEndD	   '対象期間終了日（日）
Dim xSysTime   'システム日付
Dim xKigySyubetu	'企業種別

	'システム時刻取得
	xSysTime = cfSetDatetime
	
	'対象期間 開始日デフォルト値	
	xintStartY = cint(DatePart("yyyy",xSysTime))
	xintStartM = cint(DatePart("m",xSysTime))
	xintStartD = cint(DatePart("d",xSysTime))
	xintEndY = cint(DatePart("yyyy",xSysTime))
	xintEndM = cint(DatePart("m",xSysTime))
	xintEndD = cint(DatePart("d",xSysTime))

	if apstrPrcID="GQR011" then
		xKigySyubetu="(R)"
	else
		xKigySyubetu="(E)"
	end if
	call csChgSecondListValue

%>

<!--HTML本文開始-->
	<body onload="asjGetCookie();afGetYoubi_Start();afGetYoubi_End();
				  csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo,1);
	              csChgSecondListValue(frmKensaku.selHaihu,this.selectedIndex,null,false,true,valHaihu,txtHaihu,cntHaihu);"  onunload="afjWinClose();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraPreview">

	<table align="center" height="100%" width="100%">
	<tr><td>
	<table ALIGN="center" WIDTH="530px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
	<tr>
<!--対象期間 開始日デフォルト;月初(決算日より)-->
		<td WIDTH="25%" bgcolor="<% = GI_TABLE_TITLE %>">
			<font color="white">対象期間</font>
		</td>
		<td noWrap HEIGHT="22px" bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">	
			<select size='1' name='selHizuke_StartY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_Start();'>
<%	 
	for xIdx = datepart("yyyy",xSysTime)-2 to  datepart("yyyy",xSysTime)+1 
		if ( xIdx = xintStartY) then	
%>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<%
		end if		
	next 
%>
				</select>年 
				<select size='1' name='selHizuke_StartM' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
<%
	for xIdx = 1 to 12	
		if (xIdx = xintStartM ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<% 
		end if 	
	next 
%>
				</select>月 	
				<select size='1' name='selHizuke_StartD' style='HEIGHT:20px; WIDTH:40px' onchange='afGetYoubi_Start();'>
<%
	for xIdx = 1 to 31	
		if (xIdx = xintStartD ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<% 
		end if 	
	next 
%>
				</select>日<font id='idYoubi_Start'></font>&nbsp;～</br> 
				<select size='1' name='selHizuke_EndY' style='HEIGHT:20px; WIDTH:55px' onchange='afGetYoubi_End();'>
<%	 
	for xIdx = datepart("yyyy",xSysTime)-2 to  datepart("yyyy",xSysTime)+1 
		if ( xIdx = xintStartY) then	
%>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<%
		end if		
	next 
%>
				</select>年 
				<select size='1' name='selHizuke_EndM' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
<%
	for xIdx = 1 to 12	
		if (xIdx = xintStartM ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<% 
		end if 	
	next 
%>
				</select>月 	
				<select size='1' name='selHizuke_EndD' style='HEIGHT: 20px; WIDTH: 40px' onchange='afGetYoubi_End();'>
<%
	for xIdx = 1 to 31	
		if (xIdx = xintStartD ) then %>
					<option value='<%=xIdx%>' selected><%=xIdx%></option>
	<%	else	%>
					<option value='<%=xIdx%>'><%=xIdx%></option>
<% 
		end if 	
	next 
%>
				</select>日<font id='idYoubi_End'></font></td>
			<td align="center" bgcolor="<%=GI_TABLE_FIELD%>">
				<input align="center" type="button" width="120px" value="入力リセット" name="btnReset" 
				onclick="reset();asjGetCookie();afGetYoubi_Start();afGetYoubi_End();
						 csChgSecondListValue(frmKensaku.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo,1);
				         csChgSecondListValue(frmKensaku.selHaihu,this.selectedIndex,null,false,true,valHaihu,txtHaihu,cntHaihu);
				         afjWinClose();frmKensaku.hidSelectKigyoCd.value='';">
			</td>
		</tr>
		<tr>
			<td WIDTH="25%" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">企業名<%=xKigySyubetu%></font></td>
			<td nowrap bgcolor="<% = GI_TABLE_FIELD %>" colspan="3">
				<select name="selKigyo" style="WIDTH:100%" size="1"
				 onchange="				  
							csChgSecondListValue(frmKensaku.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo,1);
				           csChgSecondListValue(frmKensaku.selHaihu,this.selectedIndex,null,false,true,valHaihu,txtHaihu,cntHaihu);
				           csSetKigyoCd(this.selectedIndex,<%=apintFcKubun%>);afjWinClose();asOnChangeSelKigyo();">
<%				'call csMakeList(apvalTblData,0,1,"NOSELECT",true,apvalTblCnt)
	select case apstrPrcID
	case "GQR011"           'FCｼﾞｰ
		call csMakeList(apvalTblData,0,1,NULL,false,apvalTblCnt)	
	case "GQR012"
		call csMakeList(apvalTblData,2,1,NULL,false,apvalTblCnt)
	end	select 			
				%>
				</select></td></tr>
		<tr>
			<td WIDTH="25%" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">店舗名</font></td>
			<td nowrap bgcolor="<% = GI_TABLE_FIELD %>" colspan="2">
				<select name="selTenpo" style="WIDTH:100%" multiple size="3">
				</select></td>
			<td nowrap bgcolor="<% = GI_TABLE_FIELD %>">
																											   <!--onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aplngKigyoCd%>,'<%=apstrKitenbi%>',0,<%=apintFcKubun%>,frmKensaku.hidSelectKigyoCd.value,'undefined','12');" disabled>-->
				<input align="center" type="button" width="120px" id="btnTenp" name="btnTenpo" value="店 舗 検 索" onclick="afjWinClose();csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aplngKigyoCd%>,'<%=apstrKitenbi%>',0,<%=apintFcKubun%>,frmKensaku.hidSelectKigyoCd.value,'undefined','12');"></td>
				</tr>
		<tr height="22px">
			<td WIDTH="25%" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">出力条件</font></td>
			<td nowrap bgcolor="<% = GI_TABLE_FIELD %>" >
				<input type="radio" name="rdoJouken" value="0" onclick="hidJouken.value=this.value" checked>エリア別
				<input type="radio" name="rdoJouken" value="1" onclick="hidJouken.value=this.value">日別
				<input type="radio" name="rdoJouken" value="2" onclick="hidJouken.value=this.value">配布方法別
				<input type="hidden" name="hidJouken" value="0" >
			</td>
			<td WIDTH="25%" align="left" bgcolor="<% = GI_TABLE_TITLE %>">
				<font color="white">帳票種別</font></td>
			<td align="left" bgcolor="<% = GI_TABLE_FIELD %>">
					反応率<input type="checkbox" name="chkReaction" value="1" checked></td></tr>
		<tr height="22px">
			<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">チラシ絞込</font></td>
			<td colspan="3" bgcolor="<% = GI_TABLE_FIELD %>">
				*<input type="text" name="txtChirashi" maxlength="30" style="WIDTH: 250px">*</td></tr>
		<tr height="22px">
			<td width=* align="left" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">配布方法</font></td>
			<td colspan="3" bgcolor="<% = GI_TABLE_FIELD %>" >
				<select name="selHaihu" style="WIDTH: 130px">
				</select></td></tr>
		</table>
	</td></tr>
	</table>
	<table>
		<input type="hidden" name="hidKigyoCd" value="<% = aplngKigyoCd %>">
		<input type="hidden" name="hidTenpoCd" value="<% = aplngTenpoCd %>">
		<input type="hidden" name="hidTenpoKbn" value="<% = apintTenpoKbn %>">
		<input type="hidden" name="selKigyoList" value="<%=aplngKigyoCd%>">
		<input type="hidden" name="hidDate" value="<% = apstrSysDate %>">
		<input type="hidden" name="hidSelectKigyoCd" value='' >
		<input type="hidden" name="hidProcId" value="<%=SESSION("PROCID")%>">
	</table>
	</form>

</body>
</html>
<%
	call csOpenTenpoSubWinS_multiChk	
End Sub
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/12/04 Rev 7.12.4 新規作成   by 山村
'*          　: 2009/06/12 Rev 9.6.8  FC区分取得 by 北原
'************************************************************************
Dim xSql	'SQL文
Dim xIdx

	afGetKigyo = false

	'店舗マスタからデータ取得	
	select case apstrPrcID
	case "GQR011"           'FCｼﾞｰ
	'	xSql = "SELECT 企業CD,企業略称 FROM M_企業"
	'	xSql = xSql & " WHERE 企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & ")"
	'	xsql = xSql & " ORDER BY 1"
	xSql = ""
	xSql = xSql & "SELECT 0 AS 企業CD"
	xSql = xSql & "     , '選択なし' AS 企業略称"
	xSql = xSql & " UNION "
	xSql = xSql & "SELECT M_企業.企業CD AS 企業CD"
	xSql = xSql & "     , M_企業.企業略称 AS 企業略称"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "          FROM M_店舗"
	xSql = xSql & "         WHERE FCｵｰﾅｰ企業CD = " & aplngKigyoCd
	xSql = xSql & "       ) FC_店舗"
	xSql = xSql & "    ON M_企業.企業CD = FC_店舗.企業CD "
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       M_企業.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       企業CD"
	case "GQR012"           'FCｻﾞｰ
	
		'xSql = "SELECT 0,'(自企業)'"
		'xsql = xSql & " UNION"
		'xSql = xSql & " SELECT 企業CD,企業略称 FROM M_企業"
		'xSql = xSql & " WHERE 企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd & ")"
		'xsql = xSql & " ORDER BY 1"
		xsql = ""
		xsql = xsql & "SELECT -99 AS ORD企業CD"
		xsql = xsql & "     , '選択なし '"
		xsql = xsql & "     , 0 AS 企業CD ,3 as 決算月, 99 as 決算日, 0 as 年度ﾌﾗｸﾞ,0 as 月度ﾌﾗｸﾞ"
		xsql = xsql & " UNION "
		xsql = xsql & "SELECT 0 AS ORD企業CD"
		xsql = xsql & "     , '(自企業)' AS 企業略称"
		xsql = xsql & "     , 企業CD ,3 as 決算月, 99 as 決算日, 0 as 年度ﾌﾗｸﾞ,0 as 月度ﾌﾗｸﾞ"
		xsql = xsql & "  FROM M_企業"
		xsql = xsql & " WHERE M_企業.企業CD = " & aplngKigyoCd
		xsql = xsql & " UNION "
		xsql = xsql & "SELECT M_企業.企業CD AS ORD企業CD"
		xsql = xsql & "     , M_企業.企業略称"
		xsql = xsql & "     , M_企業.企業CD,決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
		xsql = xsql & "  FROM M_企業"
		xsql = xsql & " INNER JOIN"
		xsql = xsql & "       (SELECT 企業CD"
		xsql = xsql & "         FROM M_店舗"
		xsql = xsql & "        WHERE FCｻﾞｰ企業CD = " & aplngKigyoCd
		xsql = xsql & "       ) FC_店舗"
		xsql = xsql & "    ON M_企業.企業CD=FC_店舗.企業CD"
		xsql = xsql & " GROUP BY"
		xsql = xsql & "       M_企業.企業CD"
		xsql = xsql & "     , M_企業.企業略称, M_企業.決算月, M_企業.決算日, M_企業.年度ﾌﾗｸﾞ, M_企業.月度ﾌﾗｸﾞ"
		xsql = xsql & " ORDER BY"
		xsql = xsql & "       ORD企業CD"
		'by Seike-------------------------------------------------------------------------------------------------
	end select
	
	select case cfMkArraySearchData(xSql,apvalTblCnt,apvalTblData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
		apintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		apintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	select case apstrPrcID	
	case "GQR011" 
		apintFcKubun = 1
	case "GQR012"
		apintFcKubun = 2
	end select
	
	afGetKigyo = true
	
End function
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
'*  更新履歴　: 2007/12/04 Rev 7.12.4 新規作成  by 山村
'*          　: 2009/06/08 Rev 9.6.8  閉店店舗対応 by 北原
'************************************************************************
Dim xSql	'SQL文
Dim xResult
Dim xToday
Dim xTo
Dim xGatsudo
Dim xTemp
Dim xTempData()

	afGetTenpo = false
	
	'本日月度の最終日取得(決算日より求める)
	xToday = format(cfSetdatetime(),"yyyy/mm/dd")			'日付取得
	
	xSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aplngKigyoCd
	select case cfMkArraySearchData(xSql,xTemp,xTempData,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
		agintError = 99
		exit function
	end select

	call csGetGetudo(xToday,xTempData(0,0),xTempData(1,0),xGatsudo)	'月度取得
	call csGetGetudoDate(xGatsudo,xTempData(0,0),xTempData(1,0),apstrKitenbi,xTo)

	'店舗マスタからデータ取得	
	select case apstrPrcID
	case "GQR011"           'FCｼﾞｰ
		'xSql = "SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
		'xSql = xSql & " LEFT JOIN M_企業 ON M_企業.企業CD=M_店舗.企業CD"
		'xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		'xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		'xSql = xSql & " WHERE FCｵｰﾅｰ企業CD=" & aplngKigyoCd & " AND 店舗区分 = 0" 
		'xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	    'xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	    'xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "'"
		'xsql = xSql & " ORDER BY 1,2"
		
		xsql = ""
		xsql = xsql & "SELECT 0 AS 企業CD"
		xsql = xsql & "     , Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
		xsql = xsql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
		xsql = xsql & "     , M_店舗.店舗名称"
		xsql = xsql & "  FROM M_店舗"
		xsql = xsql & "  LEFT JOIN"
		xsql = xsql & "       M_店舗詳細"
		xsql = xsql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xsql = xsql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xsql = xsql & "  LEFT JOIN"
		xsql = xsql & "       M_企業修正"
		xsql = xsql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		xsql = xsql & " WHERE FCｵｰﾅｰ企業CD = " & aplngKigyoCd 
		xsql = xsql & "   AND 店舗区分 = 0 "
		xsql = xsql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
		xsql = xsql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xsql = xsql & "             ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
		xsql = xsql & " UNION "
		xsql = xsql & "SELECT M_店舗.企業CD"
		xsql = xsql & "     , Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
		xsql = xsql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
		xsql = xsql & "     , M_店舗.店舗名称"
		xsql = xsql & "  FROM M_店舗"
		xsql = xsql & "  LEFT JOIN"
		xsql = xsql & "       M_店舗詳細"
		xsql = xsql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xsql = xsql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xsql = xsql & "  LEFT JOIN"
		xsql = xsql & "       M_企業修正"
		xsql = xsql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		xsql = xsql & " WHERE FCｵｰﾅｰ企業CD = " & aplngKigyoCd 
		xsql = xsql & "   AND 店舗区分 = 0 "
		xsql = xsql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
		xsql = xsql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xsql = xsql & "             ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
	'by Seike-------------------------------------------------------------------------------------------------
	case "GQR012"           'FCｻﾞｰ
		'add by seike'add by seike'add by seike'add by seike'add by seike'add by seike'add by seike'add by seike'add by seike'add by seike
		'Edit 5項目に並び替え用項目を追加　2010/05/11 Yumiyama
		xSql = ""
		xSql = xSql & " SELECT -99 as ord企業CD"
		xSql = xSql & " ,right('0000000'+ convert(varchar,M_店舗.企業CD),8)+ right('000' + convert(varchar,M_店舗.店舗CD),4) as 店舗CD "
		xSql = xSql & " ,M_店舗.店舗名称,M_店舗.企業CD "
		xSql = xSql & " ,case when  M_店舗.企業CD = " & aplngKigyoCd
		xSql = xSql & "		then '00000000'+ right('000' + convert(varchar,M_店舗.店舗CD),4)  "
		xSql = xSql & "		else right('0000000'+ convert(varchar,M_店舗.企業CD),8)+ right('000' + convert(varchar,M_店舗.店舗CD),4) end as 店舗CD "
		xSql = xSql & " FROM M_店舗"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗詳細"
		xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業修正"
		xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE (M_店舗.企業CD=" & aplngKigyoCd & " or FCｻﾞｰ企業CD=" & aplngKigyoCd & ") AND M_店舗.店舗区分=0 "
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
		xSql = xSql & " UNION SELECT "
		xSql = xSql & "  case when  M_店舗.企業CD = " & aplngKigyoCd
		xSql = xSql & "		then 0 else M_店舗.企業CD end as ord企業CD"
		xSql = xSql & " ,Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
		xSql = xSql & " ,M_店舗.店舗名称,M_店舗.企業CD "
		xSql = xSql & " ,Right('0000000' + Convert(Varchar, M_店舗.企業CD), 8)"
		xSql = xSql & "       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) AS 店舗CD"
		xSql = xSql & " FROM M_店舗"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_店舗詳細"
		xSql = xSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSql = xSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_企業修正"
		xSql = xSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		xSql = xSql & " WHERE (M_店舗.企業CD=" & aplngKigyoCd & " or FCｻﾞｰ企業CD=" & aplngKigyoCd & ") AND M_店舗.店舗区分=0 "
		xSql = xSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付 <> '9999/99/99' "
		xSql = xSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
		xSql = xSql & "             ELSE '9999/99/99' END) >= '" & apstrKitenbi & "'"
		xsql = xSql & " ORDER BY 1,5"
		'add by seike'add by seike'add by seike'add by seike'add by seike'add by seike'add by seike'add by seike'add by seike
		'xSql = xSql & "SELECT 0,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
		'xSql = xSql & " LEFT JOIN M_企業 ON M_企業.企業CD=M_店舗.企業CD"
	    'xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	    'xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"		
		'xSql = xSql & " WHERE M_店舗.企業CD=" & aplngKigyoCd & " AND 店舗区分 = 0" 
		'xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	    'xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	    'xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "'"
		'xsql = xSql & " UNION"
		'xSql = xSql & " SELECT M_店舗.企業CD,M_店舗.店舗CD,M_店舗.店舗名称 FROM M_店舗"
		'xSql = xSql & " LEFT JOIN M_企業 ON M_企業.企業CD=M_店舗.企業CD"
	    'xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	    'xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
		'xSql = xSql & " WHERE FCｻﾞｰ企業CD=" & aplngKigyoCd & " AND 店舗区分 = 0"
		'xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	    'xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	    'xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrKitenbi & "'"
	    'xsql = xSql & " ORDER BY 1,2"
	    
	end select
	
	xResult = cfMkArraySearchData(xSql,apintTenpoCnt,apstrTenpoData,false)
	select case xResult
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
		apintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		apintError = 1
		exit function
	case SQL_SUCCESS
	end select
	
	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apvalTblData,cgintFirst)						'配列セット(企業)
	call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(xResult,apvalTblCnt,0,0,1,2)				'Java配列セット
	
	afGetTenpo = true
	
End function
%>

<%
function afGetHaihu()
'************************************************************************
'*  関数名　　: function afGetHaihu() 
'*  版数　　　: 001
'*  機能概要　: 配布方法を取得する
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/12/04 Rev 7.12.4 新規作成  by 山村
'************************************************************************
Dim xSql
Dim xResult

on error resume next

	afGetHaihu = false
	
	if apstrPrcID="GQR011" then
		xSql = "SELECT 企業CD,配布方法区分,配布方法"
		xSql = xSql & " FROM M_ﾁﾗｼ配布方法"
		xSql = xSql & " WHERE 企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD IN (" & aplngKigyoCd & "))"
	else
		xSql = "SELECT 企業CD,配布方法区分,配布方法"
		xSql = xSql & " FROM M_ﾁﾗｼ配布方法"
		xSql = xSql & " WHERE 企業CD IN (SELECT 企業CD FROM M_店舗 WHERE FCｻﾞｰ企業CD IN (" & aplngKigyoCd & "))"
		xSql = xSql & " UNION SELECT 0 企業CD,配布方法区分,配布方法"
		xSql = xSql & " FROM M_ﾁﾗｼ配布方法"
		xSql = xSql & " WHERE 企業CD =" & aplngKigyoCd
	end if
	xSql = xSql & " ORDER BY 1,2"
	xResult = cfMkArraySearchData(xSql,apHaihuCnt,apHaihuTbl,false)
	select case xResult 
	case SQL_DATA_NONE
		apintError = 3
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetHaihu(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",apstrPrcID)
		apintError = SQL_NG
		exit function	
	end select

	cgstrSecondValueNm	= "valHaihu"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHaihu"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHaihu"								'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apHaihuTbl,cgintSecond)						'配列セット(店舗)
	call csMakeSecondArray(xResult,apvalTblCnt,0,0,1,2)				'Java配列セット
	
	afGetHaihu = true
	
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
'*  更新履歴　: 2007/12/04 Rev 7.12.4 新規作成  by 山村
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gqr010/error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>