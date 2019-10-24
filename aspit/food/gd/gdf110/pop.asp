<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名	: pop.asp
'*  版数		: 001
'*  機能概要	: 調整金額入力
'*  備考		:
'*  更新履歴　  : 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_STYLESHEET %>">
<title>支払調整金額入力</title>
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</script>
</head>
<%

	Dim apShiharaiNo
	Dim apMonth
	Dim apZeiritu

	Dim apPartnerDataCnt
	Dim apPartnerData()
	Dim apMeisaiDataCnt
	Dim apMeisaiData()
	Dim apSumExceptChosei

	
	CONST COLP_SHIHARAINO = 0
	CONST COLP_PARTNERCD = 1
	CONST COLP_PARTNERNM = 2
	CONST COLP_SHIHARAIKINGAKU = 3
	CONST COLP_SHIHARAIZEI = 4

	CONST COLM_MEISAIKINGAKU = 0
	CONST COLM_KOUMOKUNM = 1

	'ﾒｲﾝ
	call Main
	call cfCloseDataBase
	
Sub Main()
'************************************************************************
'*  関数名		: Main
'*  版数		: 001
'*  機能概要	: ﾒｲﾝ処理
'*  備考		:
'*  更新履歴　  : 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(999)
		exit sub
	end if
	
	'引継値取得
	apShiharaiNo=Request("hidNo")
	apMonth=Request("hidMonth")

	' 消費税率を取得
	If afGetZeigaku = False Then
		Exit Sub
	End If

	if Request("hidPhase")="" then
		'データ取得
		if Not(afGetData) then
			exit sub
		end if
		'HTML表示
		call asEditHTML
	else
	
		'データ更新
		if Not(afUpdData) then
			exit sub
		end if
		call asDisplayMsg(1)
	end if

End sub
%>

<%
Function afGetZeigaku()
'************************************************************************
'*  関数名　　: afGetZeigaku() 
'*  版数　　　: 001
'*  機能概要　: 消費税額を取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功　false 失敗
'*  備考　　　:
'*  更新履歴  : 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
	Dim xSql
	Dim xTemp()
	Dim xCnt

	afGetZeigaku = False

	xSql = "select 新消費税率適用日, 消費税率, 新消費税率 from D_請求ｺﾝﾄﾛｰﾙ where ID = 0"
	Select Case cfMkArraySearchData(xSql, xCnt, xTemp, false)
	Case SQL_DATA_NONE, SQL_DATA_DEL
		Call asDisplayMsg(2)
		Exit Function
	Case SQL_SUCCESS
		If CStr(Format(DateAdd("d",-1,DateAdd("m",1,Left(apMonth,4) & "/" & Right(apMonth,2) & "/01")),"yyyy/mm/dd")) < CStr(xTemp(0, 0)) Then
			' 消費税率を採用
			apZeiritu = xTemp(1,0)
		else
			' 新消費税率を採用
			apZeiritu = xTemp(2,0)
		end if
	Case Else
		Call asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afGetZeigaku(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Exit Function
	End Select

	afGetZeigaku = True

End Function
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示ﾃﾞｰﾀの取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功　false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
Dim xSql
Dim xResult
Dim xCnt
Dim xIdx
Dim xTemp()

	afGetData=false
	
	'①ﾊﾟｰﾄﾅｰ情報
	xSql = "SELECT 支払書番号,D_支払履歴.ﾊﾟｰﾄﾅｰCD,ﾊﾟｰﾄﾅｰ社名,支払金額,支払消費税額 "
	xSql = xSql & "FROM D_支払履歴 "
	xSql = xSql & "LEFT JOIN D_ﾊﾟｰﾄﾅｰ支払情報"
	xSql = xSql & "  ON D_支払履歴.ﾊﾟｰﾄﾅｰCD=D_ﾊﾟｰﾄﾅｰ支払情報.ﾊﾟｰﾄﾅｰCD "
	xSql = xSql & "WHERE 支払書番号=" & apShiharaiNo
	
	'SQL実行
	xResult = cfMkArraySearchData(xSql,apPartnerDataCnt,apPartnerData,false)
	Select Case xResult
	Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		Call asDisplayMsg(9)
		Exit Function
			
	Case SQL_NG
		'エラー時
		Call csOutputLogTxt(err.number, "afGetData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End Select
	
	'②明細情報
	xSql = "SELECT 明細金額,項目名 FROM D_支払履歴明細 "
	xSql = xSql & "WHERE 支払書番号=" & apShiharaiNo
	xSql = xSql & "  AND 調整ﾌﾗｸﾞ=1 "
	xSql = xSql & "ORDER BY 行番号"	
	
	Select Case cfMkArraySearchData(xSql,apMeisaiDataCnt,apMeisaiData,False)
	Case SQL_DATA_NONE
	Case SQL_NG
		'エラー時
		Call csOutputLogTxt(err.number, "afGetData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	End Select
	
	'③調整以外の合計値取得
	xSql = "SELECT isnull(sum(明細金額),0) FROM D_支払履歴明細 "
	xSql = xSql & "WHERE 支払書番号=" & apShiharaiNo
	xSql = xSql & "  AND 調整ﾌﾗｸﾞ<>1 "
	xSql = xSql & "  AND 明細区分=0"
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,False)
	Case SQL_DATA_NONE
	Case SQL_NG
		'エラー時
		Call csOutputLogTxt(err.number, "afGetData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		Exit Function
	Case SQL_SUCCESS
		apSumExceptChosei=xTemp(0,0)
	End Select	
	
	
	afGetData=true
		
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
Dim xIdx
Dim xKin
Dim xNm

	'JavaScript書き出し
	call asEditJavaScript

%>

<body>
	<form action="pop.asp" method="post" name="frmUpdate" target="_self" onsubmit="return false">
	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">
	<tr height="23px">
		<td width="20%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">支払書番号</font></td>
		<td width="30%" bgcolor="<% = GD_TABLE_FIELD %>" align="left"><%=apPartnerData(COLP_SHIHARAINO,0)%>
			<input type="hidden" name="hidShiharaiNo" value="<%=apPartnerData(COLP_SHIHARAINO,0)%>">
			<input type="hidden" name="hidMonth" value="<%=Left(apMonth,4) & "/" & Right(apMonth,2) %>">
			<input type="hidden" name="hidPhase" value="1"></td>
		<td width="20%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">ﾊﾟｰﾄﾅｰｺｰﾄﾞ</font></td>
		<td width="30%" bgcolor="<% = GD_TABLE_FIELD %>" align="left"><%=apPartnerData(COLP_PARTNERCD,0)%></td></tr>
	<tr height="23px">
		<td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">ﾊﾟｰﾄﾅｰ名称</font></td>
		<td bgcolor="<% = GD_TABLE_FIELD %>" align="left" colspan="3"><%=apPartnerData(COLP_PARTNERNM,0)%></td></tr>
	<tr height="23px">
		<td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">支払金額</font></td>
		<td bgcolor="<% = GD_TABLE_FIELD %>" align="left" >
			<div id="idShiharaiKingaku"><%=FormatNumber(apPartnerData(COLP_SHIHARAIKINGAKU,0),0,-1,0,-1)%></div>
			<input type="hidden" name="hidShiharaiKingaku" value="<%=apPartnerData(COLP_SHIHARAIKINGAKU,0)%>">
		</td>
		<td bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">支払消費税額</font></td>
		<td bgcolor="<% = GD_TABLE_FIELD %>" align="left" >
			<div id="idShiharaiZei"><%=FormatNumber(apPartnerData(COLP_SHIHARAIZEI,0),0,-1,0,-1)%></div>
			<input type="hidden" name="hidShiharaiZei" value="<%=apPartnerData(COLP_SHIHARAIZEI,0)%>">
		</td>
		</tr>
	</table>
	<br>

	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1">	
<%	for xIdx=1 to 10	

		'金額・項目名
        if apMeisaiDataCnt < xIdx then
			xKin = "0"
			xNm  = ""
	    else
			xKin = FormatNumber(apMeisaiData(COLM_MEISAIKINGAKU,xIdx-1),0,-1,0,-1)
			xNm  = apMeisaiData(COLM_KOUMOKUNM,xIdx-1)
	    end if
	%>    
	<tr height="23px">
		<td width="13%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">調整金額<%=xIdx%></font></td>
		<td width="15%" bgcolor="<% = GD_TABLE_FIELD %>" align="left" NOWRAP>
			<input type="text" name="txtChosei" value="<%=xKin%>" style="Width:100%;text-align:right" 
			       onchange="ajKeisan();cfFormatNumber(this,7,0,1,false);" maxlength="9"></td>
		<td width="13%" bgcolor="<% = GD_TABLE_TITLE %>" align="left">
			<font color="white">調整項目<%=xIdx%></font></td>
		<td width="59%" bgcolor="<% = GD_TABLE_FIELD %>" align="left" NOWRAP>
			<input type="text" name="txtChoseiNm" value="<%=xNm%>" style="Width:90%"></td></tr>
<%	next	%>
	</table>
	<br>
	<center>
		<input type="button" name="btnUpdate" value="更新"     onclick="ajSubmit();" style="width:80px;height:25px">&nbsp;&nbsp;
		<input type="button" name="btnReset"  value="リセット" onclick="asReset();"  style="width:80px;height:25px">&nbsp;&nbsp;
		<input type="button" name="btnClose"  value="閉じる"   onclick="parent.window.close();" style="width:80px;height:25px">
		<input type="hidden" name="hidZeiritu"   value="<%= apZeiritu %>">
		<input type="hidden" name="hidNo"        value="<%= apShiharaiNo %>">
		<input type="hidden" name="hidPartnerCd" value="<%=apPartnerData(COLP_PARTNERCD,0)%>">
		
		
	</center>
	</form>
</body>
</html>

<%
end sub
%>


<%
Sub asEditJavaScript()
'************************************************************************
'*  関数名　　: asEditJavaScript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
%>
<script Language="JavaScript">
<!--

//支払金額、支払消費税額の再計算
function ajKeisan(){

	var sumChosei
	var sumShiharaiKingaku

	//調整金額1～10を集計
	sumChosei = 0
	for (jIdx=0;jIdx<10;jIdx++){
		if (frmUpdate.txtChosei[jIdx].value==''){frmUpdate.txtChosei[jIdx].value=0}
		sumChosei=sumChosei+Number(cfChgStrToNum(frmUpdate.txtChosei[jIdx].value))
	}
	
	//支払金額=調整以外の金額+調整金額
	sumShiharaiKingaku = Number(<%=apSumExceptChosei%>) + sumChosei
	
	//支払金額表示
	frmUpdate.hidShiharaiKingaku.value = sumShiharaiKingaku
	cfFormatNumber(frmUpdate.hidShiharaiKingaku, 9, 0, 1, false)
	idShiharaiKingaku.innerHTML=frmUpdate.hidShiharaiKingaku.value
	
	//支払税額表示
	frmUpdate.hidShiharaiZei.value = sumShiharaiKingaku * Number(<%=apZeiritu%>) / 100
	frmUpdate.hidShiharaiZei.value = csRoundNumber(frmUpdate.hidShiharaiZei.value, 1, 1);
	cfFormatNumber(frmUpdate.hidShiharaiZei, 9, 0, 1, false)
	idShiharaiZei.innerHTML=frmUpdate.hidShiharaiZei.value

	return true;
}

//更新ボタン押下時
function ajSubmit(){
	var xWkKingaku;
	for (jIdx=0;jIdx<10;jIdx++){
		xWkKingaku = frmUpdate.txtChosei[jIdx].value
		frmUpdate.txtChosei[jIdx].value=cfChgStrToNum(frmUpdate.txtChosei[jIdx].value);
		if (csFuncIsNumeric2(frmUpdate.txtChosei[jIdx],7,0)==false){
			frmUpdate.txtChosei[jIdx].value=xWkKingaku;
			return false;
		}
		if(frmUpdate.txtChosei[jIdx].value != 0) {
			// 調整金額が設定されている場合は調整項目名は必須とする
			if(frmUpdate.txtChoseiNm[jIdx].value.length == 0) {
				alert("調整金額を設定している項目には調整項目名を設定してください");
				frmUpdate.txtChoseiNm[jIdx].focus();
				return false;
			}
		}
		if(csFuncChkLength(frmUpdate.txtChoseiNm[jIdx], 50) == false){return false;}
	}	
	frmUpdate.submit();
}

//リセット時
function asReset() {
	frmUpdate.reset();
	cfFormatNumber(frmUpdate.hidShiharaiKingaku, 9, 0, 1, false)
	cfFormatNumber(frmUpdate.hidShiharaiZei, 9, 0, 1, false)	
	idShiharaiKingaku.innerHTML=frmUpdate.hidShiharaiKingaku.value
	idShiharaiZei.innerHTML=frmUpdate.hidShiharaiZei.value
}

<%  call csFuncToHankaku   %>
<%  call csFuncIsNumeric2  %>
<%  call csFuncChkLength   %>

//-->
</script>

<%
	call cfFormatNumber
	call csRoundNumber
end sub
%>

<%
function afUpdData()
'************************************************************************
'*  関数名　　: afUpdData() 
'*  版数　　　: 001
'*  機能概要　: 処理対象ﾃﾞｰﾀの更新
'*  引数　　　: 無し
'*  戻り値　　: true 成功　false 失敗
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
Dim xSql
Dim xIdx
Dim xChosei
Dim xChoseiNm
Dim xResult
Dim xCnt
Dim xSysDay

Const CON_MEISAI  = 9997   '明細合計
Const CON_ZEI     = 9998   '消費税計
Const CON_ZEIKOMI = 9999   '税込合計


	afUpdData=false
	
	xSysDay=Format(Now,"yyyy/mm/dd") & " " & Format(Now,"hh:nn:ss")
	xChosei=Split(Request("txtChosei"),", ")
	xChoseiNm=Split(Request("txtChoseiNm"),", ")
	
	'トランザクション開始
	objConn.BeginTrans	
	
	'D_支払履歴明細の調整分＋合計行を削除
	xSql = "DELETE FROM D_支払履歴明細 "
	xSql = xSql & "WHERE 支払書番号=" & apShiharaiNo
	xSql = xSql & "  AND (調整ﾌﾗｸﾞ=1 OR 明細区分<>0)"
	
	objConn.execute xSql,xCnt
	if Err<>0 then
		objConn.RollBackTrans
		Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		exit function
	end if
	
	'調整明細行をINSERT	
	for xIdx = 0 to 9
		if trim(xChosei(xIdx))<>"0" then
			xSql = "INSERT INTO D_支払履歴明細("
			xSql = xSql & "支払書番号,ﾊﾟｰﾄﾅｰCD,企業区分,企業CD,店舗CD,行番号,明細区分,項目名,"
			xSql = xSql & "調整ﾌﾗｸﾞ,料率,明細金額,ﾕｰｻﾞID,更新日付) values ("
			xSql = xSql & apShiharaiNo & "," & request("hidPartnerCd") & ",0,0,0,"
			xSql = xSql & 9001 + cint(xIdx) & ",0,'" & trim(xChoseiNm(xIdx)) & "',"
			xSql = xSql & "1,0," & ccur(xChosei(xIdx)) & ",'" & Session("LogonID") & "','" & xSysDay & "')"

			objConn.execute xSql,xCnt
			if Err<>0 then
				objConn.RollBackTrans
				Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
				Call asDisplayMsg(99)
				exit function
			end if
	
		end if
	next
	
	'合計行をINSERT
	for xIdx = CON_MEISAI to CON_ZEIKOMI
		
		xSql = "INSERT INTO D_支払履歴明細("
		xSql = xSql & "支払書番号,ﾊﾟｰﾄﾅｰCD,企業区分,企業CD,店舗CD,行番号,明細区分,項目名,"
		xSql = xSql & "調整ﾌﾗｸﾞ,料率,明細金額,ﾕｰｻﾞID,更新日付) "
		xSql = xSql & "SELECT " &  apShiharaiNo & "," & request("hidPartnerCd") & ",0,0,0," & xIdx
		select case xIdx
		case CON_MEISAI
			xSql = xSql  & ",2,'支払明細合計',0,0,isnull(SUM(明細金額),0)"
		case CON_ZEI
			xSql = xSql  & ",1,'消費税',0,0,isnull(round(SUM(明細金額)*" & request("hidZeiritu") & "/100,0),0)"
		case CON_ZEIKOMI
			xSql = xSql  & ",2,'支払税込合計',0,0,isnull(SUM(明細金額)+round(SUM(明細金額)*" & request("hidZeiritu") & "/100,0),0)"			
		end select			
		xSql = xSql & ",'" & Session("LogonID") & "','" & xSysDay & "' "
		xSql = xSql & "FROM D_支払履歴明細 "
		xSql = xSql & "WHERE 支払書番号=" & apShiharaiNo
		xSql = xSql & "  AND 明細区分=0"			

		objConn.execute xSql,xCnt
		if Err<>0 then
			objConn.RollBackTrans
			Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
			Call asDisplayMsg(99)
			exit function
		end if
	next
	
	'D_支払履歴更新
	xSql = "UPDATE D_支払履歴 set "
	xSql = xSql & " 支払金額=(select 明細金額 from D_支払履歴明細 "
	xSql = xSql & "           where 支払書番号=" & apShiharaiNo & " and 行番号=" & CON_MEISAI & ")"
	xSql = xSql & ",支払消費税額=(select 明細金額 from D_支払履歴明細 "
	xSql = xSql & "           where 支払書番号=" & apShiharaiNo & " and 行番号=" & CON_ZEI & ")"
	xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
	xSql = xSql & ",更新日付='" & xSysDay & "' "
	xSql = xSql & "where 支払書番号=" & apShiharaiNo
	
	objConn.execute xSql,xCnt
	if Err<>0 then
		objConn.RollBackTrans
		Call csOutputLogTxt(err.number, "afUpdData(pop.asp):" & err.Description & "【SQL】" & xSql, "Error","gdf090")
		Call asDisplayMsg(99)
		exit function
	end if	
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
		
	afUpdData=true	

end function
%>


<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: pErr エラー識別CD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/18 Rev 9.5.18 新規作成 by 大庭
'************************************************************************
Dim xMsg

	select case pErr
	case 1
		xMsg = "更新が正常に終了しました"
	case 2
		xMsg = "請求ｺﾝﾄﾛｰﾙが設定されていません"
	case 9
		xMsg = "検索データがありませんでした"		
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case 999
		xMsg = "データベースの接続に失敗しました。管理者にご連絡ください"
	end select
	
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font><br><br>
			<input type="button" name="btnClose" value="閉じる" style="width:80px;height:25px" onclick="parent.window.close();">
			</center></td></tr>
	</table>
</body>
</html>

<%
end sub
%>

