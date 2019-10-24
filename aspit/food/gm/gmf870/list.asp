<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  機能概要　　　: 配送基本（締時間）マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/06/04 Rev1.0.0  版数を001とする  by 中本
'*                : 2005/07/07 Rev.5.7.15  仕入先配送パターン追加対応 by 安倍
'*                : 2007/06/12 Rev7.6.13 通常配送に全て配送設定無しの設定を可能とする by 安倍
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
function KensakuKaishi()
{
	parent.fraList.document.frmSearch.submit();
	parent.fraUpdate.location.href="../null.asp";	
	
}
function asSetCookie(apintKensu)
{
	csSetCookie("DefaultKensu",apintKensu);
}

function asSetHTML()
{
//	if (frmSearch.selKigyo.value=="NOSELECT"){
	if((frmSearch.selKigyo.value=="NOSELECT")
	|| (frmSearch.selKigyo.value=="0")){
		selectField.innerHTML="&nbsp;";}
	else{
		selectField.innerHTML = "<INPUT type='radio' name='chkSel' value='2' >営業所"
							  + "<INPUT type='radio' name='chkSel' value='3' >店舗"
							  + "<INPUT type='radio' name='chkSel' value='4' checked>設定済営業所･店舗";}
}
-->
</script>
</head>

<%

	call csSetCookie
	
	Dim aglngGyoshaCd			'引継仕入先ｺｰﾄﾞ
	dim agstrUserId				'引継ﾕｰｻﾞID
	Dim agintHyoujiKensu		'表示件数
	Dim agstrKigyoMTbl()		'企業ﾃﾞｰﾀ格納用配列
	Dim agintKigyoCnt			'企業データ検索数
	Dim agintKigyoResult		'企業データ検索結果
	Dim agstrHaisoMTbl()		'仕入先配送パターン格納用配列
	Dim agintHaisoCnt			'仕入先配送パターン検索数
	Dim agintHaisoResult		'仕入先配送パターン検索結果
	Dim agintError				'エラーコード
	
	'メイン
	call Main

Sub Main()
	Dim apintIndx
	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngGyoshaCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")
	agintHyoujiKensu = Request("selKensu")

	'検索条件の企業データ取得
	if afGetKigyo = false then
'		call asErrorHTML
		exit sub
	end if

	'検索条件の仕入先配送パターン取得
	if afGetHaiso = false then
		exit sub
	end if

	' 企業データと仕入先配送パターンデータとで親子コンボボックスを作成
	Call asCreate_Combobox

%>
	<!-- 初期表示状態では企業名、仕入れ配送先パターン名称は「基本配送」、明細画面を基本配送選択状態で表示 -->
	<body onload="csChgSecondListValue(frmSearch.selHaisoPattern,frmSearch.selKigyo.selectedIndex,0,false,false,valPattern,txtPattern,cntPattern);
		parent.fraList.document.frmSearch.action='meisai.asp';
		parent.fraList.document.frmSearch.submit();
		parent.fraUpdate.location.href='../null.asp';">
	<center>
	<form method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<p>
	<table WIDTH="380px" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
			bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
			bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" 
			bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align=center>
<%	'検索結果表示件数%>
		<tr>
			<td NOWRAP WIDTH="130px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
				<tr>
					<td width="70%">
						<select size="1" name="selKensu" style="WIDTH:45px" onchange="asSetCookie(frmSearch.selKensu.value);">
				<%		for apintIndx=5 to 25 step 5
							if apintIndx=cint(agintHyoujiKensu) then
				%>
								<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
				<%			else%>
								<option value="<%=apintIndx%>"><%=apintIndx%></option>
				<%			end if
						next%>
						</select>
						<font color=black>件</font>
					</td>
					<td width="30%">
						<input type="button" value="入力リセット" 
							style="WIDTH: 80px" id="reset1" name="resClear" onclick="Javascript:reset();asSetHTML();">
					</td>
				</tr>
				</table>
			</td>
		</tr>
<%
'企業名 
	call asSet_Kigyo
%>
		<tr height="26px">
			<td NOWRAP WIDTH="130px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">選択</font>
			</td>
			<td NOWRAP WIDTH="250px" bgcolor="<% = MASTER_TABLE_FIELD %>" id="selectField">&nbsp;
			</td>
		</tr>
		<tr height="26px">
			<td NOWRAP WIDTH="130px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">検索条件</font>
			</td>
			<td NOWRAP WIDTH="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" value="0" name="rdoJoken" checked>配送
				<input type="radio" value="1" name="rdoJoken">締時間
			</td>
		</tr>
	</table>

	<input type="hidden" name="hidGyoshaCd" value="<%=aglngGyoshaCd%>">
	<input type="hidden" name="hidUserId" value="<%=agstrUserId%>">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidSentaku">

	</form>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'*            : 2005/07/08 Rev 5.7.15 仕入先配送パターン追加対応 by H.Abe 
'************************************************************************
	Dim xStr
	afGetKigyo = false
	
	'M_企業選択からデータ取得
	xStr = "SELECT M_企業選択.企業CD,M_企業.企業略称 "
	xStr = xStr & " FROM M_企業 INNER JOIN M_企業選択 ON "
	xStr = xStr & " M_企業.企業CD=M_企業選択.企業CD "
	xStr = xStr & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD")
	xStr = xStr & " UNION SELECT 0, '選択無し' FROM M_企業選択 "
	xStr = xStr & " ORDER BY M_企業選択.企業CD"
		   
	agintKigyoResult = cfMkArraySearchData(xStr,agintKigyoCnt,agstrKigyoMTbl,true)
	select case agintKigyoResult
	case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "afGetKigyo(list.asp)" & ":" & Err.Description & ":" & xStr, "Error", "gmf870")
		agintError="99"
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError="1"
		exit function
	end select
	
	afGetKigyo = true
End function
%>

<%
function afGetHaiso()
'************************************************************************
'*  関数名　　: function afGetHaiso() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の仕入先配送パターンデータ取得
'*  引数　　　: 無し
'*  戻り値　　: true: 正常, false: 異常
'*  備考　　　:
'*  更新履歴　: 2005/07/08 Rev.5.7.15 版数を001とする  by 安倍
'************************************************************************
	Dim xStr
	afGetHaiso = false

	' 仕入先配送パターンマスタテーブルよりデータを取得
	xStr = " SELECT M_仕入先配送パターン.企業CD "
	xStr = xStr & " , M_仕入先配送パターン.配送パターンCD "
	xStr = xStr & " , M_仕入先配送パターン.配送パターン名称 "
	xStr = xStr & " FROM M_仕入先配送パターン "
	xStr = xStr & " WHERE M_仕入先配送パターン.仕入先CD = " & Session("wk_ComCD")
	xStr = xStr & " UNION SELECT M_企業選択.企業CD "
	xStr = xStr & "  , 0 , '基本配送' FROM M_企業選択 "
	xStr = xStr & "  WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD")
	xStr = xStr & " UNION SELECT 0, 0, '基本配送' FROM M_企業選択 "
	xStr = xStr & " ORDER BY M_仕入先配送パターン.企業CD ASC, "
	xStr = xStr & "  M_仕入先配送パターン.配送パターンCD ASC "

	agintHaisoResult = cfMkArraySearchData(xStr, agintHaisoCnt, agstrHaisoMTbl, true) 
	select case agintHaisoResult
		case SQL_NG
			' SQLエラー発生
			Call csOutputLogtxt(Err.Number, "afGetHaiso(list.asp)" & ":" & Err.Description & ":" & xStr, "Error", "gmf870")
			agintError = "99"
			exit function
		case SQL_DATA_NONE
			' 検索該当データなし	
			agintError = "1"
			exit function
	end select

	afGetHaiso = true
End function
%>

<%
Sub asCreate_Combobox()
'************************************************************************
'*  関数名　　: Sub asCreate_Combobox() 
'*  版数　　　: 001
'*  機能概要　: 企業データを親、仕入先配送パターンを子とする親子関係を持つ
'*            : コンボボックスデータを作成する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/07/08 Rev.5.7.15 版数を001とする  by 安倍
'************************************************************************
	' リストボックスVALUE JavaScript格納配列名を設定
	cgstrSecondValueNm = "valPattern"
	' リストボックスTEXT JavaScript格納配列名を設定
	cgstrSecondTextNm = "txtPattern"
	' リストボックス仕入先配送パターン毎カウント JavaScript格納配列名を設定
	cgstrSecondCountNm = "cntPattern"

	' 取得している企業データをJavaScript配列に設定
	Call csMoveArray(agstrKigyoMTbl, cgintFirst)
	' 取得している仕入先配送パターンデータをJavaScript配列に設定
	Call csMoveArray(agstrHaisoMTbl, cgintSecond)

	' 親コンボボックスに対応して子コンボボックスが変化する動的コンボボックスを作成する
	Call csMakeSecondArray(agintHaisoResult, agintKigyoCnt, 0, 0, 1, 2)
	' コンボボックスを初期状態に設定
	Call csResetSel

	' 動的コンボボックスを親子ともに初期状態に設定
	Call csChgSecondListValue

End Sub
%>

<%
Sub asSet_Kigyo()
'************************************************************************
'*  関数名　　: Sub asSet_Kigyo() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
'*            : 2005/07/08 Rev.5.7.15 仕入先配送パターン追加対応 by H.Abe
'************************************************************************
%>
<tr>
	<td NOWRAP WIDTH="130px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
	<font color="white">企業名</font>
	</td>
	<td NOWRAP WIDTH="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<select size="1" id="selKigyo" name="selKigyo" style="WIDTH:100%"
		onchange="csChgSecondListValue(frmSearch.selHaisoPattern,frmSearch.selKigyo.selectedIndex,0,false,false,valPattern,txtPattern,cntPattern);asSetHTML();">
		<% call csMakeList(agstrKigyoMTbl,0,1,0,false,agintKigyoCnt) %>
		</select>
	</td>
</tr>
<tr>
	<td NOWRAP WIDTH="130px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
	<font color="white">配送パターン</font>
	</td>
	<td NOWRAP WIDTH="250px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<select size="1" id="selHaisoPattern" name="selHaisoPattern" style="WIDTH:100%">
		<% Call csMakeList(agstrHaisoMTbl,1,2,0,false,agintHaisoResult) %>
		</select>
	</td>
</tr>
<%
End Sub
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
'*  更新履歴　: 2002/06/05 Ver 001 版数を001とする  by 中本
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



