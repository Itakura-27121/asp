<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ﾌｧｲﾙ名		    : list.asp
'*  機能概要		: 配送カレンダ（締時間）の画面を作成
'*  備考			:
'*  更新履歴　　	: 2005/08/30 Ver 001 版数を001とする  by 山村
'*                  : 2007/04/16 Rev7.4.16 発注締時間表示対応 by 安倍
'*                  : 2010/04/01 Rev10.4.1 ＳＶＲ対応、FCｼﾞｰ対応、FCｻﾞｰ対応、閉店対応 by 宮本
'*					: 2012/12/21 Rev 12.12.21 帳票のポップアップ機能追加　by 渡邉
'*          　      : 2014/02/05 Rev 14.2.5 仕入先ログイン時、データ移行済み先を対象外とする by 内田
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>配送カレンダ　プレビュー</title>
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajSearch(){

	<% csChkDate "frmSearch.selYear","frmSearch.selMonth","frmSearch.selDay" %>
	if (frmSearch.hidPop.value==0){
		parent.fraCommand.imgPreview.disabled=true;
		parent.fraCommand.imgPreview.src="../images/preview_disable.gif";
		frmSearch.target = "fraMeisai";
		frmSearch.submit();
	} else {
		parent.fraCommand.imgPreview.disabled=false;
		Win = window.open("","RptFrame","width=789,height=545,toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
		parent.fraCommand.imgPreview.src="../images/preview.gif";
		frmSearch.target = "RptFrame";
		frmSearch.submit();
	
	}
}

// ｳｲﾝﾄﾞｳを閉じる
var Win
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}


//-->
</script>
</head>

<%
Dim aplngKigyo			'企業CD
Dim aplngTenpo			'店舗CD
Dim aplngGyosya			'仕入先CD
Dim apintComType		'起動区分

Dim apstrComData()		'企業ﾃﾞｰﾀ or 仕入先ﾃﾞｰﾀ
Dim aplngComCnt
Dim apintComResult
Dim apstrTenpoData()	'店舗ﾃﾞｰﾀ
Dim aplngTenpoCnt
Dim apintTenpoResult
	
Dim agstrDateG_F					   '決算月
Dim astrReqSelKigyoTenpoCSV			   '企業+店舗CSV(閉店店舗対応)

	'メイン
	call Main
	'データベース接続解除
	call cfCloseDatabase
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	call cfConnectDatabase
			

	'起動区分【2:仕入先 3:本部 4:店舗】
	apintComType=Session("wk_ComType")
	
	if cint(apintComType)=2 then
	'仕入先ﾛｸﾞｲﾝ
		aplngKigyo = 0	'企業CD
		aplngTenpo = 0	'店舗CD
		aplngGyosya = session("wk_comcd")	'仕入先CD
				
		'企業,店舗ﾃﾞｰﾀ取得
		if Not(afGetMst_Gyosya) then exit sub
		'親子コンボ作成
		cgstrSecondValueNm	= "valTenpo"									'リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtTenpo"									'リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"									'リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(apstrComData,cgintFirst)							'配列セット(企業)
		call csMoveArray(apstrTenpoData,cgintSecond)						'配列セット(店舗)
		call csMakeSecondArray(apintTenpoResult,aplngComCnt,0,0,1,2)		'Java配列セット
		
		call csChgSecondListValue()
		
	else
	'企業ﾛｸﾞｲﾝ
		aplngKigyo = session("wk_comcd")	'企業CD
		aplngTenpo = session("wk_BrcCD")	'店舗CD
		aplngGyosya = 0
		
		'決算月度取得
		if Not (afGetHiduke()) then
			exit sub
		end if

		'店舗CSVを取得(閉店店舗対応)
		if Not (afGetTenpoCSV()) then
			exit sub
		end if

		'仕入先,店舗ﾃﾞｰﾀ取得
		if Not(afGetMst_Kigyo) then exit sub
		if cint(apintComType)=3 then
			' 本部ログイン時は店舗-仕入先セレクトボックスを親子にする
			cgstrSecondValueNm	= "valTenpo"									'リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm	= "txtTenpo"									'リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntTenpo"									'リスト店舗毎カウント JAVA格納配列名
			call csMoveArray(apstrTenpoData,cgintFirst)							'配列セット(店舗)
			call csMoveArray(apstrComData,cgintSecond)							'配列セット(仕入先)
			call csMakeSecondArray(apintComResult,aplngTenpoCnt,0,2,0,1)		'Java配列セット

			call csChgSecondListValue()
		End If
	end if
	
	'HTML文作成
	call asEditHTML
	
end sub

Sub asEditHTML
Dim xOnload

	if cint(apintComType)=2 then
		xOnload="csChgSecondListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,0,false,true,valTenpo,txtTenpo,cntTenpo);"
		
	end if
	If CInt(apintComType) = 3 Then
		xOnload="csChgSecondListValue(frmSearch.selGyosya,frmSearch.selTenpo.selectedIndex,0,false,true,valTenpo,txtTenpo,cntTenpo);"
		xOnload = xOnload & "afGetCookie();"
	End If

	xOnload = xOnload & "afGetCookie_Pop();"
	
	Call csGetCookie()
%>
<script language="JavaScript">
<!--//
function afGetCookie() {
	var	apTemp;

	apTemp = csGetCookie("DefaultHyoujiTani");
	if(apTemp == ""){apTemp = 0;}

	if(apTemp == 0) {
		frmSearch.rdoDisp[0].checked = true;
	} else {
		frmSearch.rdoDisp[1].checked = true;
	}
}

function afGetCookie_Pop() {

	var xintPop       = csGetCookie("DefaultPop");

	if (xintPop       == "") {xintPop = 0};
	// ポップアップ確認
	if (frmSearch.chkPop != undefined) {
		if (xintPop == 0) {	
			frmSearch.chkPop.checked = false;
			frmSearch.chkPop.value = xintPop;
			frmSearch.hidPop.value=0;
		} else {
			frmSearch.chkPop.checked = true;
			frmSearch.chkPop.value = xintPop;
			frmSearch.hidPop.value=1;
		} 
	}	
}

//-->
</script>
	<body onload="<%=xOnload%>">
		<form action="crw.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="20px">
			<td nowrap bgcolor="<%= SELL_TABLE_TITLE %>" width="20%">
				<font color="white">表示パターン</font></td>
			<td nowrap bgcolor="<%= SELL_TABLE_FIELD %>">
				<input type="radio" name="rdoHyoujiPattern" value="0" checked>配送情報
				<input type="radio" name="rdoHyoujiPattern" value="1" >締情報
			</td>
		</tr>
<%	select case cint(apintComType)
	case 2	'仕入先ﾛｸﾞｲﾝ%>
		<tr HEIGHT="20px">
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>" width="20%">
				<font color="white">企業名</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<select name="selKigyo" style="WIDTH:100%"
				 onchange="csChgSecondListValue(frmSearch.selTenpo,frmSearch.selKigyo.selectedIndex,0,false,true,valTenpo,txtTenpo,cntTenpo);" 　>
					<%call csMakeList(apstrComData,0,1,0,false,aplngComCnt)%>
				</select>
				<input type="hidden" name="selGyosya" value="<%=aplngGyosya%>"></td></tr>
		<tr HEIGHT="20px">
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">店舗名</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<select name="selTenpo" style="WIDTH:100%">
				</select>
				<input type="hidden" name="rdoDisp" value="1"></td></tr>
<%	case 3	%>
		<tr HEIGHT="20px">
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>" width="20%">
				<font color="white">店舗名</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<select name="selTenpo" style="WIDTH:100%"
				 onchange="csChgSecondListValue(frmSearch.selGyosya,frmSearch.selTenpo.selectedIndex,0,false,true,valTenpo,txtTenpo,cntTenpo);">
<%					call csMakeList(apstrTenpoData,0,1,0,false,aplngTenpoCnt)	%>
				</select></td></tr>
		<tr HEIGHT="20px">
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">仕入先名</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<select name="selGyosya" style="WIDTH:100%">
<%			''		call csMakeList(apstrComData,0,1,0,true,aplngComCnt)	%>
				</select>
				<input type="hidden" name="selKigyo" value="<%=aplngKigyo%>"></td></tr>
		<tr HEIGHT="20px">
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">表示単位</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" name="rdoDisp" value="0" checked>店舗単位
				<input type="radio" name="rdoDisp" value="1">仕入先単位</td></tr>
<%	case else	%>
		<tr HEIGHT="20px">
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>" width="20%">
				<font color="white">仕入先名</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<select name="selGyosya" style="WIDTH:100%">
<%					call csMakeList(apstrComData,0,1,0,true,aplngComCnt)	%>
				</select>
				<input type="hidden" name="selKigyo" value="<%=aplngKigyo%>">
				<input type="hidden" name="selTenpo" value="<%=aplngTenpo%>">
				<input type="hidden" name="rdoDisp" value="0" ></td></tr>
<%	end select  
	'対象年月
	call asSet_Taishokikan 
%>
	<%'----- 出力方法(hidPop = 0:通常 1:ポップアップ) -----%>	
	<input type="hidden" name="hidPop" value="0">
	<tr>
		<td nowrap WIDTH="90px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">出力方法</font>
		</td>
		<td nowrap WIDTH="250px" colspan="4" bgcolor="<% = SELL_TABLE_FIELD %>">
			<label for="chkPop_0">
				<input type="checkbox" name="chkPop" id="chkPop_0" onclick="if(chkPop.checked==true){frmSearch.hidPop.value=1}else{frmSearch.hidPop.value=0};">ポップアップ
			</label>
		</td>
	</tr>

	</table>
	</form>
	
</body>
</html>

<%
end sub
%>

<%
Sub asSet_Taishokikan()
'************************************************************************
'*  関数名　　: Sub asSet_Taishokikan() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の対象期間データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: デフォルト値：システム日付～システム日付の1ヶ月後
'*  更新履歴　: 2005/03/03 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xIdx			'ループカウンタ

%>	
	<tr HEIGHT="20px">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">対象期間</font></td>
		<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
	<%'年Fromセット%>
			<select id="TaishoFrom_Year" name="selYear" style="HEIGHT: 20px; WIDTH: 55px">
<%
			for xIdx = DatePart("yyyy",now) to DatePart("yyyy",now)+1
				if xIdx = DatePart("yyyy",now) then	'システム年か？%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
%>
			</select>年
			
	<%'月Fromセット%>
			<select id="TaishoFrom_Month" name="selMonth" style="HEIGHT: 20px; WIDTH: 40px">
			<%
			for xIdx = 1 to  12
				if xIdx = DatePart("m",now) then	'システム月か？%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
			%>
			</select>月
	<%'日Fromセット%>
			<select id="TaishoFrom_Day" name="selDay" style="HEIGHT: 20px; WIDTH: 40px">
			<%
			for xIdx = 1 to  31
				if xIdx = DatePart("d",now) then	'システム日か？%>
					<option value="<%=xIdx%>" selected><%=xIdx%></option>
				<%else%>
					<option value="<%=xIdx%>"><%=xIdx%></option><%
				end if			
			next 
			%>
			</select>日　～31日間
		</td>
	</tr>
<%
end sub
%>

<%
function afGetMst_Gyosya()
'************************************************************************
'*  関数名　　: afGetMst_Gyosya() 
'*  版数　　　: 001
'*  機能概要　: 企業,店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/24 Ver 001 版数を001とする  by 山村
'*          　: 2014/02/05 Rev 14.2.5 データ移行済み先を対象外とする by 内田
'************************************************************************
Dim xSql	'SQL文
Dim xTemp	'Temp

	afGetMst_Gyosya = false
	
	xSql = " SELECT M_企業選択.企業CD,企業略称"
	xSql = xSql & " FROM M_企業選択"
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql & "   ON M_企業選択.企業CD=M_企業.企業CD"
	xSql = xSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ"
	xSql = xSql & "   ON M_企業選択.企業CD=M_発注ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & " WHERE M_企業選択.仕入先CD=" & aplngGyosya
	xSql = xSql & " AND   M_発注ｺﾝﾄﾛｰﾙ.企業CD IS NULL"
	xSql = xSql & " ORDER BY M_企業選択.企業CD"
	
	apintComResult=cfMkArraySearchData(xSql,aplngComCnt,apstrComData,false)
	select case apintComResult
	case SQL_NG'ｴﾗｰ
		Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc00")
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE'検索ﾃﾞｰﾀ無し
		call asMessageHTML(1)
		exit function
	case SQL_SUCCESS
	end select

	'決算月度取得
	if Not (afGetHiduke()) then
		exit function
	end if

	'店舗CSVを取得(閉店店舗対応)
	if Not (afGetTenpoCSV()) then
		exit function
	end if

	xSql = " SELECT M_店舗仕入先選択.企業CD,M_店舗仕入先選択.店舗CD,店舗名称"
	xSql = xSql & " FROM (SELECT * FROM M_店舗仕入先選択 WHERE 店舗CD<>0) M_店舗仕入先選択"
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & "   ON M_店舗仕入先選択.企業CD=M_店舗.企業CD"
	xSql = xSql & "  AND M_店舗仕入先選択.店舗CD=M_店舗.店舗CD"
	xSql = xSql & " LEFT JOIN M_発注ｺﾝﾄﾛｰﾙ"
	xSql = xSql & "   ON M_店舗仕入先選択.企業CD=M_発注ｺﾝﾄﾛｰﾙ.企業CD"
	xSql = xSql & " WHERE M_店舗仕入先選択.仕入先CD=" & aplngGyosya
	xSql = xSql & " AND   M_発注ｺﾝﾄﾛｰﾙ.企業CD IS NULL"
	xSql = xSql & " ORDER BY M_店舗仕入先選択.企業CD,M_店舗仕入先選択.店舗CD"
	
	apintTenpoResult=cfMkArraySearchData(xSql,aplngTenpoCnt,apstrTenpoData,false)
	select case apintTenpoResult
	case SQL_NG'ｴﾗｰ
		Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc00")
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE'検索ﾃﾞｰﾀ無し
		call asMessageHTML(2)
		exit function
	case SQL_SUCCESS
	end select

	afGetMst_Gyosya = true

End function
%>

<%
function afGetMst_Kigyo()
'************************************************************************
'*  関数名　　: afGetMst_Kigyo() 
'*  版数　　　: 001
'*  機能概要　: 仕入先,店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/24 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL文
Dim xTemp	'Temp

	afGetMst_Kigyo = false

	if cint(apintComType)=3 then
		xSql = " SELECT 店舗CD,店舗名称"
		xSql = xSql & " FROM M_店舗"
		xSql = xSql & " WHERE 企業CD=" & aplngKigyo
		xSql = xSql & "   AND 店舗CD IN(" & astrReqSelKigyoTenpoCSV & ")"
''
		xSql = xSql & " union select 0 as 店舗CD, '選択なし' as 店舗名称 from M_店舗 where 企業CD = " & aplngKigyo
		xSql = xSql & "   AND 店舗CD IN(" & astrReqSelKigyoTenpoCSV & ")"
''
		xSql = xSql & " ORDER BY 店舗CD"
	
		apintTenpoResult=cfMkArraySearchData(xSql,aplngTenpoCnt,apstrTenpoData,false)
		select case apintTenpoResult
		case SQL_NG'ｴﾗｰ
			Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc00")
			call asMessageHTML(SQL_NG)
			exit function
		case SQL_DATA_NONE'検索ﾃﾞｰﾀ無し
			call asMessageHTML(2)
			exit function
		case SQL_SUCCESS
		end select

'' chg-sta 2007/04/18
		xSql = " SELECT M_店舗仕入先選択.仕入先CD, 仕入先略称, M_店舗仕入先選択.店舗CD "
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗仕入先選択 WHERE 店舗CD<>0) M_店舗仕入先選択"
		xSql = xSql & "   ON M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
		xSql = xSql & "  AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD"
		xSql = xSql & " WHERE M_店舗仕入先選択.企業CD=" & aplngKigyo
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD IN(" & astrReqSelKigyoTenpoCSV & ")"
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT 100000000 + 配送部門CD,'(配送)' + 店舗名称, WK_配送.店舗CD "
		xSql = xSql & " FROM (SELECT 企業CD, 配送部門CD, 店舗CD FROM VM_企業店舗食材"
		xSql = xSql & "       WHERE 企業CD=" & aplngKigyo
		xSql = xSql & "         AND 配送部門CD<>0"
		xSql = xSql & "       GROUP BY 企業CD, 配送部門CD, 店舗CD) WK_配送"
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & "   ON WK_配送.企業CD=M_店舗.企業CD"
		xSql = xSql & "  AND WK_配送.配送部門CD=M_店舗.店舗CD"
		xSql = xSql & "  AND WK_配送.店舗CD IN(" & astrReqSelKigyoTenpoCSV & ")"
''
		xSql = xSql & " union select 仕入先CD, 仕入先略称, 0 as 店舗CD from M_企業仕入先 where 企業CD = " & aplngKigyo
''
		xSql = xSql & " ORDER BY 3, 1"
''		xSql = " SELECT 仕入先CD,仕入先略称"
''		xSql = xSql & " FROM M_企業仕入先"
''		xSql = xSql & " WHERE 企業CD=" & aplngKigyo
''		xSql = xSql & " UNION"
''		xSql = xSql & " SELECT 100000000 + 店舗CD,'(配送)' + 店舗名称"
''		xSql = xSql & " FROM M_店舗"
''		xSql = xSql & " WHERE 企業CD=" & aplngKigyo & " AND 店舗区分=2"
''		xSql = xSql & " ORDER BY 1"
'' chg-end 2007/04/18
	else
		xSql = " SELECT M_店舗仕入先選択.仕入先CD,仕入先略称"
		xSql = xSql & " FROM M_企業仕入先"
		xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗仕入先選択 WHERE 店舗CD<>0) M_店舗仕入先選択"
		xSql = xSql & "   ON M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
		xSql = xSql & "  AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD"
		xSql = xSql & " WHERE M_店舗仕入先選択.企業CD=" & aplngKigyo
		xSql = xSql & "   AND M_店舗仕入先選択.店舗CD =" & aplngTenpo
		xSql = xSql & " UNION"
		xSql = xSql & " SELECT 100000000 + 配送部門CD,'(配送)' + 店舗名称"
		xSql = xSql & " FROM (SELECT 企業CD,配送部門CD FROM VM_企業店舗食材"
		xSql = xSql & "       WHERE 企業CD=" & aplngKigyo
		xSql = xSql & "         AND 店舗CD =" & aplngTenpo
		xSql = xSql & "         AND 配送部門CD<>0"
		xSql = xSql & "       GROUP BY 企業CD,配送部門CD) WK_配送"
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & "   ON WK_配送.企業CD=M_店舗.企業CD"
		xSql = xSql & "  AND WK_配送.配送部門CD=M_店舗.店舗CD"
		xSql = xSql & " ORDER BY 1"
	end if
	
	apintComResult=cfMkArraySearchData(xSql,aplngComCnt,apstrComData,false)
	select case apintComResult
	case SQL_NG'ｴﾗｰ
		Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc00")
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE'検索ﾃﾞｰﾀ無し
		call asMessageHTML(1)
		exit function
	case SQL_SUCCESS
	end select

	afGetMst_Kigyo = true

End function
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: true or false
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xintGetudoFlg
	Dim xstrKessanM
	Dim xstrKessanD
	Dim xstrGetudo
	Dim xstrSysDate
	Dim xstrDateG_T
	Dim xstrDateG_F
	
	Dim xlngKigyoCd
	
	if cint(apintComType)=2 then '【仕入先】
		'仕入先起動の場合 -- 選択企業CDの1件目を対象企業とする
		xlngKigyoCd = apstrComData(0,0)
	else
		'企業起動の場合 -- ログイン企業CD
		xlngKigyoCd = aplngKigyo
	end if
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & xlngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","")
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asMessageHTML(1)
		exit function
	case SQL_SUCCESS
	end select

	'月度ﾌﾗｸﾞ
	xintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	xstrKessanM = right("00" & clng(apstrData(0,0)),2) '決算月
	xstrKessanD = right("00" & clng(apstrData(1,0)),2) '決算日
	
	'月度を検索
	call csGetGetudo(format(xstrSysDate,"yyyy/mm/dd"),xstrKessanD,xintGetudoFlg,xstrGetudo)
	'年度を検索
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,xstrDateG_F,xstrDateG_T)

	agstrDateG_F = xstrDateG_F
	afGetHiduke = true 

End function
%>

<%
function afGetTenpoCSV()
'************************************************************************
'*  関数名　　: function afGetTenpoCSV() 
'*  版数　　　: 001
'*  機能概要　: 店舗CSVを取得(閉店店舗対応)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'************************************************************************
	afGetTenpoCSV= false
	
	'閉店店舗を含まない店舗データを取得：本部＋店舗＋配送
	If Not cfGetTenpoCSV(aplngKigyo, Session("LogonId"), 99, Right(Session("PROCID"),1), astrReqSelKigyoTenpoCSV, True, false, agstrDateG_F, false) Then
		Call csOutputLogTxt(err.number, "afGetTenpoCSV(list.asp):店舗CSV取得ｴﾗｰ", "Error", "gmrc00")
		Call asMessageHTML(SQL_NG)
		Exit Function
	End If
		
	afGetTenpoCSV= true
	
End function
%>

<%
function afGetPattern()
'************************************************************************
'*  関数名　　: function afGetPattern() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の配送パターンデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************

	afGetPattern = false
	
	'M_配送パターンからデータ取得
	xStr = " SELECT 配送部門CD,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
	xStr = xStr & "  FROM M_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
	if agintKidouFlg = 4 then
		xStr = xStr & "   AND 配送部門CD=" & agintTenpo
	end if
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT 店舗CD,0,'基本配送'"
	xStr = xStr & "   FROM M_店舗"
	xStr = xStr & "  WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & "    AND 店舗区分=2"
	if agintKidouFlg = 4 then
		xStr = xStr & "   AND 店舗CD=" & agintTenpo
	end if	
	xStr = xStr & " ORDER BY 配送部門CD,配送ﾊﾟﾀｰﾝCD"	

	agbooPatternRes=cfMkArraySearchData(xStr,agintPatternCnt,agstrPatternMTbl,True)
	
   	select case agbooPatternRes
	case SQL_SUCCESS	
	'正常
	case SQL_NG
	'エラー
		Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc00")
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asMessageHTML(SQL_DATA_NONE)
		exit function
	end select
	
	afGetPattern = true
	
End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/04 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim apstrSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ

	afGetTenpo = false
	
	apstrSql = " SELECT 店舗CD,店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 店舗区分<>2"
			   
	select case cfMkArraySearchData(apstrSql,agstrTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG'ｴﾗｰ
		Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc00")
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE'検索ﾃﾞｰﾀ無し
		call asMessageHTML(2)
		exit function
	case SQL_SUCCESS
	end select

	afGetTenpo = true

End function
%>

<%
sub asMessageHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
Dim xMsg

	select case clng(pErr)
	case 1
		xMsg="対象となる企業が登録されていません"
	case 2
		xMsg="対象となる企業が登録されていません"
	case SQL_DATA_DEL
		xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
	case SQL_DATA_NONE
		xMsg = "検索データがありませんでした"
	case SQL_NG
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>	
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= xMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>
