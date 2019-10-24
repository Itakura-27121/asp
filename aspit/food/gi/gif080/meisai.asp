<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************	

	Const HYOUJI_KENSU = 10		'表示件数			 
	
	Dim agintPhase				'フェイズ
	Dim aglngRecNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agstrResultFlg			'検索結果フラグ
	Dim agstrKigyoCd			'企業コード
	Dim agstrTenpoCd			'店舗CD
	Dim agstrYoyakuDate			'予約日付
	Dim agstrYoyakuNum			'予約番号
	Dim agstrKetteiKokyakuCd	'決定済顧客CD
	Dim agstrHyojiTbl()
	
	Dim agstrTel
	Dim agstrKokyakuNm
	Dim agstrAddress
	Dim agstrKaisyaNm
	Dim agstrKokyakuCdFrom
	Dim agstrKokyakuCdTo
	
	Dim agintTenpoCD
	Dim agstrTenpoDataTbl()
	Dim agstrTenpoDataCnt
	Dim agintKbn
	
	Dim xTemp
	
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	agintPhase = Request("hidPhase")				'フェイズ
	agstrKigyoCd = Session("wk_ComCD")				'企業コード
	agstrTenpoCd = Request("selTenpoList")			'店舗CD
	
	agstrYoyakuDate = Request("hidYoyakuDate")		'予約日付
	agstrYoyakuNum = Request("txtYoyakuNum")		'予約番号
	if cstr(agstrYoyakuNum) = "" then
		agstrYoyakuNum = "NONE"
	end if
	agstrKetteiKokyakuCd = Request("KetteiKokyakuCd")		'決定済顧客CD
	
	if afGetKbn = false then 
		exit Sub
	end if
	if afGetTenpo() = false then 
		exit Sub
	end if
	select case agintPhase
	case "2","3"
	'登録削除
		if afDataTouroku()=false then exit sub
		select case agintPhase
		case "2"
		'登録
			call asDisplayMsg(2)
		case "3"
		'削除
			call asDisplayMsg(3)
		end select
		exit sub
	case "9"
	'検索条件画面表示
		call MakeKensakuHTML(0,"")
		exit sub
	end select
	
	if afGetData()=false then exit sub

	call MakeHTML()
End sub

function afGetKbn
'************************************************************
'ファイル名	 ：function afGetKbn
'版数		 ：001
'機能概要	 ：店舗区分取得
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/08 Ver 001 版数を001とする  by 宮城
'*************************************************************
	afGetKbn = false
	
	xStr = "SELECT 店舗区分 FROM M_店舗 WHERE 企業CD = " & agstrKigyoCd & " AND 店舗CD = " & Session("WK_BrcCD")
	select case cfGetSearchData(xStr,agintKbn,True)	
	case SQL_DATA_NONE
		call asDisplayMsg(1)
		exit function
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	end select
	
	if agintKbn <> "0" then
		agintTenpoCD = request("selTenpo")				'顧客店舗CD
	else
		agintTenpoCD = Session("WK_BrcCD")
	end if
	
	afGetKbn = true
	
end function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/24 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	aplngTenpoCd = Session("wk_BrcCD")

	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	'店舗区分が「店舗」のみ
	xStr = " SELECT 店舗CD,店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & agstrKigyoCd & " AND 店舗区分=0 "
			   			   
	'自店舗の店舗区分が「本部」の場合のみ全店舗表示
	if agintKBN = "0" then
		xStr = xStr & _
				   " and 店舗CD = " & agintTenpoCD
	end if

	xStr = xStr & _
		   " ORDER BY 店舗CD" 
	
	select case cfMkArraySearchData(xStr,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG
	'ｴﾗｰ
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function

Function afGetData
'************************************************************************
'*  関数名　　: afGetData
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功, False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i
Dim apstrKensakuHoukou
Dim apblnChkFlg 

on error resume next

	afGetData = false
	
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	if agstrKetteiKokyakuCd <> "0" then
	'すでに登録データがある場合、マスタ存在チェックをする
		xStr = "SELECT 顧客CD FROM I_顧客 "
		xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
		xStr = xStr & "AND 顧客CD = " & agstrKetteiKokyakuCd & " "
		select case cfGetSearchData(xStr,xTemp,false)
		case SQL_DATA_NONE
		'存在しない場合はエラーメッセージ
			objConn.BeginTrans
			xStr = "UPDATE I_予約 SET 顧客CD = 0 "
			xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
			xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
			xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
			xStr = xStr & "AND 予約番号 = " & agstrYoyakuNum & " "
			objConn.execute(xStr)
			'エラーチェック
			if err <> 0 then
				objConn.RollbackTrans
				call cfCloseDatabase	'DB接続解除
				call asDisplayMsg(99)
				exit function
			end if
			objConn.CommitTrans
			call cfCloseDatabase		'DB接続解除
			call asDisplayMsg(4)
			exit function
		case SQL_NG
		'エラー
			call cfCloseDatabase		'DB接続解除
			call asDisplayMsg(99)
			exit function
		end select
	end if
		
	if agintPhase = "1" then
	'検索条件指定
		agstrKokyakuCdFrom = Request("txtKokyakuCdFrom")
		agstrKokyakuCdTo = Request("txtKokyakuCdTo")
		agstrKokyakuNm = Request("txtKokyakuNm")
	else
	'初回起動時
		if agstrKetteiKokyakuCd = "0" then
		'顧客登録済みでない場合は予約名で検索する
			agstrKokyakuCdFrom = ""
			agstrKokyakuCdTo = ""
			agstrKokyakuNm = trim(Request("YoyakuNm"))
		end if
	end if
	agstrTel = Request("txtTel")
	agstrAddress = Request("txtAddress")
	agstrKaisyaNm = Request("txtKaisyaNm")
	
	'顧客の取得
	xStr = "SELECT 顧客CD,氏名,ｶﾅ氏名,住所,電話番号,会社名 "
	xStr = xStr & "FROM I_顧客 "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	if cstr(agstrKokyakuCdFrom) <> "" then
		xStr = xStr & "AND 顧客CD >= " & agstrKokyakuCdFrom & " "
	end if
	if cstr(agstrKokyakuCdTo) <> "" then
		xStr = xStr & "AND 顧客CD <= " & agstrKokyakuCdTo & " "
	end if
	if cstr(agstrTel) <> "" then
		xStr = xStr & "AND 電話番号 LIKE '%" & agstrTel & "%' "
	end if
	if cstr(agstrKokyakuNm) <> "" then
		xStr = xStr & "AND 氏名 LIKE '%" & agstrKokyakuNm & "%' "
	end if
	if cstr(agstrKaisyaNm) <> "" then
		xStr = xStr & "AND 会社名 LIKE '%" & agstrKaisyaNm & "%' "
	end if
	if cstr(agstrAddress) <> "" then
		xStr = xStr & "AND 住所 LIKE '%" & agstrAddress & "%' "
	end if
	if agintTenpoCD <> "" and agintTenpoCD <> "NOSELECT" then
		xStr = xStr & "AND 店舗CD = " & agintTenpoCD & " "
	end if
	xStr = xStr & "ORDER BY 顧客CD"
	
	aglngRecNum = Request("hidRecNum")
	apstrKensakuHoukou = Request("hidKensakuHoukou")
	
	Do
		agstrResultFlg = cfMkSearchTbl(xStr,apstrKensakuHoukou,HYOUJI_KENSU,aglngRecNum,aglngTotalData,agstrHyojiTbl,false)
		select case agstrResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
			call asDisplayMsg(1)
			call cfCloseDatabase		'DB接続解除
			exit function
		case SQL_NG
			'エラー
			call asDisplayMsg(99)
			call cfCloseDatabase		'DB接続解除
			exit function
		case else
			apblnChkFlg = true
			'初回起動時にすでに登録データがあれば対象データの存在するページを開く
			if agintPhase <> "1" and agstrKetteiKokyakuCd <> "0" then
				apblnChkFlg = false
				for i=0 to ubound(agstrHyojiTbl,2)
					if cstr(agstrKetteiKokyakuCd) = cstr(agstrHyojiTbl(0,i)) then
						apblnChkFlg = true
						exit for
					end if
					apstrKensakuHoukou = "1"
				next
			end if
		end select
	Loop until apblnChkFlg = true
	
	call cfCloseDatabase		'DB接続解除
	afGetData = true
End Function
%>

<%
function afDataTouroku()
'************************************************************************
'*  関数名　　: function afDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: データ登録
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/12/25 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim apintRecCont

	afDataTouroku = false
	
on error resume next
	
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	'トランザクション開始
	objConn.BeginTrans
	
	select case agintPhase
	case "2"
	'登録
		xStr = "UPDATE I_予約 SET 顧客CD = " & Request("hidSentakuKokyakuCd") & " "
	case "3"
	'削除
		xStr = "UPDATE I_予約 SET 顧客CD = 0 "
	end select
	xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	xStr = xStr & ",更新日付 = '" & cfSetDatetime() & "' "
	xStr = xStr & "WHERE 企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "AND 店舗CD = " & agstrTenpoCd & " "
	xStr = xStr & "AND 来店日 = '" & agstrYoyakuDate & "' "
	xStr = xStr & "AND 予約番号 = " & agstrYoyakuNum & " "
	objConn.EXECUTE xStr,apintRecCont
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		objConn.RollbackTrans
		call cfCloseDatabase
		exit function
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	objConn.CommitTrans
	call cfCloseDatabase		'DB接続解除
	
	afDataTouroku = true
End function
%>

<%
Sub MakeHTML()
'************************************************************************
'*  関数名　　: MakeHTML
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
Dim i
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 
//起動時処理
function LoadSyori(){
	parent.fraSyosai.frmKoushin.BtnShinki.disabled = false;
	parent.fraSyosai.frmKoushin.BtnTouroku.disabled = false;
	parent.fraTitle.KakuninFlg=false;
}
//チェックボックス選択
function Chkchkbox(xIdx,xKokyakuCd){
var i;
	parent.fraTitle.KakuninFlg=true;
	for(i=0; i<=<%=ubound(agstrHyojiTbl,2)%>; i++){
		if(i == xIdx){
			if(frmChgPage.elements['chkSentaku' + i].checked == false){
				frmChgPage.elements['chkSentaku' + i].checked = false;
				frmChgPage.hidSentakuKokyakuCd.value = '';
			}else{
				frmChgPage.elements['chkSentaku' + i].checked = true;
				frmChgPage.hidSentakuKokyakuCd.value = xKokyakuCd;}
		}else{
			frmChgPage.elements['chkSentaku' + i].checked = false;}
	}
}
//登録前チェック
function ChkTouroku(){
	var i;
	for(i=0; i<=<%=ubound(agstrHyojiTbl,2)%>; i++){
		if(frmChgPage.elements['chkSentaku' + i].checked == true){return true;}}
	alert("顧客を選択してください");
	return false;
}
//改ページ
function ChgPage(){
	frmChgPage.submit();
}
//-->
</script>
<body Onload="LoadSyori();">
<%
'ページ判定処理
select case agstrResultFlg
case BUTTON_NONE
'初回検索時,残りデータ無しの処理
case BUTTON_BACK
'最後のページのときの処理
	apblnNextBtn = ""
	apblnBackBtn = "<input type=button value='前のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;ChgPage();'>"
case BUTTON_BOTH
'途中のページのときの処理
	apblnNextBtn = "<input type=button value='次のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;ChgPage();'>"
	apblnBackBtn = "<input type=button value='前のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnBack onclick='frmChgPage.hidKensakuHoukou.value=2;ChgPage();'>"
case BUTTON_NEXT
'最初のページのときの処理
	apblnNextBtn = "<input type=button value='次のデータ' style='HEIGHT:24px; WIDTH:90px' name=btnNext onclick='frmChgPage.hidKensakuHoukou.value=1;ChgPage();'>"
	apblnBackBtn = ""
end select
%>
<table width=100% height=100% align=center BORDER="0">
<tr><td align=center valign=top>
<table WIDTH=640px ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
	<tr>
		<td NOWRAP align=right height=20px valign=middle width="90px">
		<%=apblnBackBtn%></td>
		<td align=center>
		<table WIDTH=250px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2>
		<tr>
			<td width=100% height=20px align=center bgcolor=<%=GI_TABLE_TITLE%>>
			<font color=white>件数：</font>
			<font color=white><STRONG><% = aglngTotalData %></STRONG></font>
			<font color=white>件（<% = aglngRecNum/HYOUJI_KENSU+1%> / <% = (aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）</FONT></td></tr></table></td>
		<td NOWRAP align=left height=20px valign=middle width="300px">
		<%=apblnNextBtn%></td>
		<form action="meisai.asp" method="post" name="frmChgPage" target="fraMeisai" onsubmit="return false">
		<input type="hidden" name="hidKensakuHoukou">
		<input type="hidden" name="hidRecNum" value="<% = aglngRecNum %>">
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="selTenpoList" value="<% = agstrTenpoCd %>">
		<input type="hidden" name="hidYoyakuDate" value="<% = agstrYoyakuDate %>">
		<input type="hidden" name="txtYoyakuNum" value="<% = agstrYoyakuNum %>">
		<input type="hidden" name="KetteiKokyakuCd" value="<% = agstrKetteiKokyakuCd %>">
		<input type="hidden" name="txtKokyakuCdFrom" value="<% = agstrKokyakuCdFrom %>">
		<input type="hidden" name="txtKokyakuCdTo" value="<% = agstrKokyakuCdTo %>">
		<input type="hidden" name="txtKokyakuNm" value="<% = agstrKokyakuNm %>">
		<input type="hidden" name="txtTel" value="<% = agstrTel %>">
		<input type="hidden" name="txtAddress" value="<% = agstrAddress %>">
		<input type="hidden" name="txtKaisyaNm" value="<% = agstrKaisyaNm %>">
		<input type="hidden" name="hidSentakuKokyakuCd" value="<% = agstrKetteiKokyakuCd %>">
</tr></table>
<table WIDTH="640px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="22px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<td noWrap width="20px">　</td>
	<td noWrap width="110px">
	<font color="white">氏名</font></td>
	<td noWrap width="130px">
	<font color="white">会社名</font></td>
	<td noWrap width="320px">
	<font color="white">住所</font></td>
	<td noWrap width="60px">
	<font color="white">顧客CD</font></td>
</tr>
<%for i=0 to ubound(agstrHyojiTbl,2)%>
	<tr HEIGHT="22px" bgcolor="<% = GI_TABLE_FIELD %>">
	<td noWrap>
	<%if cstr(agstrKetteiKokyakuCd) = cstr(agstrHyojiTbl(0,i)) then %>
		<INPUT type="checkbox" name="chkSentaku<%=i%>" onclick="Chkchkbox(<%=i%>,'<%=agstrHyojiTbl(0,i)%>');" checked></td>	
	<%else%>
		<INPUT type="checkbox" name="chkSentaku<%=i%>" onclick="Chkchkbox(<%=i%>,'<%=agstrHyojiTbl(0,i)%>');"></td>	
	<%end if%>
	<td noWrap ALIGN="left"><%= agstrHyojiTbl(1,i) %></td>
	<td noWrap ALIGN="left"><%= cfSetSpace(agstrHyojiTbl(5,i)) %></td>
	<td noWrap ALIGN="left"><%= cfSetSpace(agstrHyojiTbl(3,i)) %></td>
	<td noWrap ALIGN="right"><%= agstrHyojiTbl(0,i) %></td></tr>
<%next%>
</table>
</form>
</td></tr></table>
</body></html>
<%
End Sub
%>

<%
Sub MakeKensakuHTML(apstrErrNum,apstrMsg)
'************************************************************************
'*  関数名　　: MakeKensakuHTML
'*  版数　　　: 001
'*  機能概要　: 検索条件画面HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apintidx
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 
//起動時処理
function LoadSyori(){
	parent.fraSyosai.frmKoushin.BtnShinki.disabled = true;
	parent.fraSyosai.frmKoushin.BtnTouroku.disabled = true;
}
function ChgKetteiKokyakuCd_None(){
		parent.fraCommand.xKetteiKokyakuCd = '0';
}
//検索
function Kensaku(){
	if (csFuncChkSQL(frmKensaku.txtKokyakuCdFrom)==false){return false;}
	if (csFuncToHankaku(frmKensaku.txtKokyakuCdFrom)==false){return false;}
	if (csFuncIsNumeric2(frmKensaku.txtKokyakuCdFrom,8,0)==false){return false;}
	if (ChkMinus(frmKensaku.txtKokyakuCdFrom)==false){return false;}
	if (csFuncChkSQL(frmKensaku.txtKokyakuCdTo)==false){return false;}
	if (csFuncToHankaku(frmKensaku.txtKokyakuCdTo)==false){return false;}
	if (csFuncIsNumeric2(frmKensaku.txtKokyakuCdTo,8,0)==false){return false;}
	if (ChkMinus(frmKensaku.txtKokyakuCdTo)==false){return false;}
	<% csNumcompare "frmKensaku.txtKokyakuCdFrom","frmKensaku.txtKokyakuCdTo" %>
	if (csFuncChkSQL(frmKensaku.txtKokyakuNm)==false){return false;}
	if (csFuncChkSQL(frmKensaku.txtTel)==false){return false;}
	if (csFuncChkSQL(frmKensaku.txtAddress)==false){return false;}
	if (csFuncChkSQL(frmKensaku.txtKaisyaNm)==false){return false;}
	frmKensaku.submit();
}
function ChkMinus(xTxt){
	if (eval(xTxt.value) < 0){
		alert("マイナス値は入力できません");xTxt.focus();
		return false;}
	return true;
}
<% call csFuncChkSQL%>
<% call csFuncToHankaku%>
<% call csFuncIsNumeric2%>
//-->
</script>
<%if apstrErrNum = 4 then%>
	<body Onload="LoadSyori();ChgKetteiKokyakuCd_None();">
<%else%>
	<body Onload="LoadSyori();">
<%end if%>
<table width=100% height=100% align=center BORDER="0">
<tr><td align=center valign=top>
<%if apstrMsg <> "" then%>
		<font color="red"><strong><%=apstrMsg%></strong></font><p>
<%end if%>
<form action="meisai.asp" method="post" name="frmKensaku" target="fraMeisai" onsubmit="return false">
<table WIDTH="385px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="23px" width="100px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center"><td>
<font color="white">検索条件</font>
</td></tr></table>
<table WIDTH="380px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
<tr HEIGHT="22px">
	<td noWrap width="100px" bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">顧客コード</font></td>
	<td noWrap width="280px" bgcolor="<% = GI_TABLE_FIELD %>">
	<input name="txtKokyakuCdFrom" style="HEIGHT: 20px; WIDTH:70px; text-align:right" maxlength="8">
	　～　<input name="txtKokyakuCdTo" style="HEIGHT: 20px; WIDTH:70px; text-align:right" maxlength="8"></td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">氏名</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	＊<input name="txtKokyakuNm" style="HEIGHT: 20px; WIDTH:180px; text-align:left" maxlength="20">＊</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">電話番号</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	＊<input name="txtTel" style="HEIGHT: 20px; WIDTH:180px; text-align:left" maxlength="13">＊</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">住所</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	＊<input name="txtAddress" style="HEIGHT: 20px; WIDTH:247px; text-align:left" maxlength="40">＊</td></tr>
<tr HEIGHT="22px">
	<td noWrap bgcolor="<% = GI_TABLE_TITLE %>" ALIGN="center">
	<font color="white">会社名</font></td>
	<td noWrap bgcolor="<% = GI_TABLE_FIELD %>">
	＊<input name="txtKaisyaNm" style="HEIGHT: 20px; WIDTH:180px; text-align:left" maxlength="30">＊</td></tr>
<tr HEIGHT="22px">
	<td bgcolor="<% = GI_TABLE_TITLE %>" nowrap ALIGN="center">
		<font color="white">登録店舗</font>
	</td>
	<%if agintKBN <> "0" then%>
		<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
			<select name="selTenpo" style="WIDTH: 150px">
				<option value="NOSELECT">選択無し</option>
			<%
				for apintidx=0 to ubound(agstrTenpoDataTbl,2)
			%>
				<option value="<% = agstrTenpoDataTbl(0,apintidx)%>"><% = agstrTenpoDataTbl(1,apintidx) %></option>
			<%
				next
			%>
			</select>
		</td>
	<%else%>
		<td width="80%" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap>
			<label><% = agstrTenpoDataTbl(1,0)%></label>
			<input type="hidden" name="selTenpo" value="<% = agstrTenpoDataTbl(0,0)%>">
		</td>
	<%end if%>
</tr>
</table><br>
<table WIDTH="350px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr><td ALIGN="center">
	<input type="button" name="BtnKensaku" value="検索開始" style="HEIGHT: 25px; WIDTH: 100px"
		onclick="Kensaku();">
</td></tr></table>
<input type="hidden" name="hidPhase" value="1">
<input type="hidden" name="selTenpoList" value="<% = agstrTenpoCd %>">
<input type="hidden" name="hidYoyakuDate" value="<% = agstrYoyakuDate %>">
<input type="hidden" name="txtYoyakuNum" value="<% = agstrYoyakuNum %>">
<input type="hidden" name="KetteiKokyakuCd" value="<% = agstrKetteiKokyakuCd %>">
</form>
</td></tr></table>
</body></html>
<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apstrMsg
	select case apintMsgCd
	case 1
		apstrMsg = "対象データはありませんでした。再検索してください"
		call MakeKensakuHTML(apintMsgCd,apstrMsg)
		exit sub
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "登録されている顧客データがマスタから削除されているので、<br>登録が解除されました"
		agstrKetteiKokyakuCd = 0
		call MakeKensakuHTML(apintMsgCd,apstrMsg)
		exit sub
	case 99
		apstrMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GI_StyleSheet %>">
	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 
	function ClearSyosai(){
		parent.fraSyosai.EndSyosai();
	}
	function ChgKetteiKokyakuCd(){
		parent.fraCommand.xKetteiKokyakuCd = '<% = Request("hidSentakuKokyakuCd") %>';
	}
	function ChgKetteiKokyakuCd_None(){
		parent.fraCommand.xKetteiKokyakuCd = '0';
	}
	//--></script></head>
	<%select case apintMsgCd
	case 2%>
		<body onload="ClearSyosai();ChgKetteiKokyakuCd();"><%
	case 3%>
		<body onload="ClearSyosai();ChgKetteiKokyakuCd_None();"><%
	case else%>
		<body onload="ClearSyosai();"><%
	end select%>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font>
			</center></td></tr>
	</table>
	</body>
	
	</html>
	<% 

End sub
%>

