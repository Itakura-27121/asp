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
'*  備考			: SVR機能
'*  更新履歴　　	: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'*					: 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<title>配送カレンダ　プレビュー</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajSearch(){
	
	//ポップアップのsetCookie
	var xintPop       = frmSearch.hidPop.value;
	csSetCookie("DefaultPop"       , xintPop);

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

Dim apstrComData()		'企業ﾃﾞｰﾀ
Dim aplngComCnt
Dim apintComResult
Dim apstrTenpoData()	'店舗ﾃﾞｰﾀ
Dim aplngTenpoCnt
Dim apintTenpoResult
	
Dim agstrDateG_F					   '決算月
Dim astrReqSelKigyoTenpoCSV			   '企業+店舗CSV(閉店店舗対応)

	Dim aplngSvrKigyoCd		'SVR企業CD(ﾛｸﾞｵﾝ企業)
	Dim apstrSvrUserId		'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)

	'店舗選択用データ
	Dim apstrAllKigyoTenpoCd'全抽出店舗データ

	'クッキー操作関数の呼出
	Call csGetCookie
	Call csSetCookie

	'メイン
	call Main
	'データベース接続解除
	call cfCloseDatabase
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	call cfConnectDatabase
				
	'企業ﾛｸﾞｲﾝ
	aplngKigyo = session("wk_comcd")	'企業CD
	aplngTenpo = session("wk_BrcCD")	'店舗CD
	aplngSvrKigyoCd = Session("wk_ComCD")
	apstrSvrUserId = Session("LogonId")
		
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
		' 本部ログイン時は店舗-仕入先セレクトボックスを親子にする
		cgstrSecondValueNm	= "valTenpo"									'リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtTenpo"									'リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"									'リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(apstrTenpoData,cgintFirst)							'配列セット(店舗)
		call csMoveArray(apstrComData,cgintSecond)							'配列セット(仕入先)
'		call csMakeSecondArray(apintComResult,aplngTenpoCnt,0,3,0,1)		'Java配列セット
		call csMakeSecondArray(apintComResult,aplngTenpoCnt,3,3,0,1)		'Java配列セット

		call csChgSecondListValue()
	
	'HTML文作成
	call asEditHTML
	
end sub

Sub asEditHTML
Dim xOnload

	xOnload="csChgSecondListValue(frmSearch.selGyosya,frmSearch.selTenpo.selectedIndex,0,false,true,valTenpo,txtTenpo,cntTenpo);"
	xOnload = xOnload & "afGetCookie();"
	xOnload = xOnload & "afGetCookie_Pop();"
	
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
		<form action="../gmrc00/crw.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<table WIDTH="370px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="20px">
			<td nowrap bgcolor="<%= SELL_TABLE_TITLE %>" width="20%">
				<font color="white">表示パターン</font></td>
			<td nowrap bgcolor="<%= SELL_TABLE_FIELD %>">
				<input type="radio" name="rdoHyoujiPattern" value="0" checked>配送情報
				<input type="radio" name="rdoHyoujiPattern" value="1" >締情報
			</td>
		</tr>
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
				<input type="hidden" name="selKigyo" value="<%=aplngSvrKigyoCd%>"></td></tr>
		<tr HEIGHT="20px">
			<td nowrap bgcolor="<% = SELL_TABLE_TITLE %>">
				<font color="white">表示単位</font></td>
			<td nowrap bgcolor="<% = SELL_TABLE_FIELD %>">
				<input type="radio" name="rdoDisp" value="0" checked>店舗単位
				<input type="radio" name="rdoDisp" value="1">仕入先単位</td></tr>
<%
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
'*  更新履歴　　	: 2010/04/01 Rev10.4.1 新規作成 by 宮本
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
Function afGetMst_Kigyo()
'************************************************************************
'*  関数名　　: function afGetMst_Kigyo() 
'*  版数　　　: 001
'*  機能概要　: 仕入先,店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/04/01 Rev10.4.1 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xIdx

	Dim apstrAllKigyoCd
	Dim apstrAllKigyoTenpoCd

	afGetMst_Kigyo = False
	
	'店舗配列取得
	Select Case cfGetTenpoSVR_withNoSelect(aplngSvrKigyoCd, apstrSvrUserId, agstrDateG_F, "", aplngTenpoCnt, apstrTenpoData, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetMst_Kigyo(list.asp):" & err.Description, "Error","gmrc03")
			call asMessageHTML(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			call asMessageHTML(1)
			Exit Function
	End Select

	'全取得企業CD+店舗CDのCSVを生成
	apstrAllKigyoTenpoCd = ""
	'全取得企業CDのCSVを生成
	apstrAllKigyoCd = ""
	For xIdx = 0 To aplngTenpoCnt-1
		If apstrAllKigyoTenpoCd <> "" Then
			apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & ","
			apstrAllKigyoCd = apstrAllKigyoCd & ","
		End If
		apstrAllKigyoTenpoCd = apstrAllKigyoTenpoCd & CStr(apstrTenpoData(0,xIdx))
		apstrAllKigyoCd = apstrAllKigyoCd & left(CStr(apstrTenpoData(0,xIdx)),8)
	Next

'	xSql = " SELECT M_店舗仕入先選択.仕入先CD, 仕入先略称, M_店舗仕入先選択.店舗CD "
'	xSql = xSql & " ,Right('0000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8)"
'	xSql = xSql & "  + Right('000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) AS 店舗CD2"
'	xSql = xSql & " FROM M_企業仕入先"
'	xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗仕入先選択 WHERE 店舗CD<>0) M_店舗仕入先選択"
'	xSql = xSql & "   ON M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
'	xSql = xSql & "  AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD"
'	xSql = xSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗仕入先選択.企業CD) ,8)"
'	xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) ) IN (" & apstrAllKigyoTenpoCd & ")"
'	xSql = xSql & " UNION"
'	xSql = xSql & " SELECT 100000000 + 配送部門CD,'(配送)' + 店舗名称, WK_配送.店舗CD "
'	xSql = xSql & " ,Right('0000000' + Convert(Varchar, WK_配送.企業CD), 8)"
'	xSql = xSql & "  + Right('000' + Convert(Varchar, WK_配送.店舗CD), 4) AS 店舗CD2"
'	xSql = xSql & " FROM (SELECT 企業CD, 配送部門CD, 店舗CD FROM VM_企業店舗食材"
'	xSql = xSql & "		  WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
'	xSql = xSql & "                         + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrAllKigyoTenpoCd & ")"
'	xSql = xSql & "         AND 配送部門CD<>0"
'	xSql = xSql & "       GROUP BY 企業CD, 配送部門CD, 店舗CD) WK_配送"
'	xSql = xSql & " LEFT JOIN M_店舗"
'	xSql = xSql & "   ON WK_配送.企業CD=M_店舗.企業CD"
'	xSql = xSql & "  AND WK_配送.配送部門CD=M_店舗.店舗CD"
'	xSql = xSql & " union select 仕入先CD, 仕入先略称, 0 as 店舗CD , '0' as 店舗CD2 from M_企業仕入先"
'	xSql = xSql & "	WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)) IN (" & apstrAllKigyoCd & ")"
'	xSql = xSql & " ORDER BY 3, 1"
	
	xSql = " SELECT M_店舗仕入先選択.仕入先CD, 仕入先略称, M_店舗仕入先選択.店舗CD "
	xSql = xSql & " ,CASE WHEN M_店舗仕入先選択.企業CD = " & aplngSvrKigyoCd
	xSql = xSql & "            THEN '00000000'"
	xSql = xSql & "  ELSE Right('0000000' + Convert(Varchar, M_店舗仕入先選択.企業CD), 8)"
	xSql = xSql & "  END + Right('000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & " FROM M_企業仕入先"
	xSql = xSql & " INNER JOIN (SELECT * FROM M_店舗仕入先選択 WHERE 店舗CD<>0) M_店舗仕入先選択"
	xSql = xSql & "   ON M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
	xSql = xSql & "  AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗仕入先選択.企業CD) ,8)"
	xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗仕入先選択.店舗CD), 4) ) IN (" & apstrAllKigyoTenpoCd & ")"
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT 100000000 + 配送部門CD,'(配送)' + 店舗名称, WK_配送.店舗CD "
	xSql = xSql & " ,CASE WHEN WK_配送.企業CD = " & aplngSvrKigyoCd
	xSql = xSql & "            THEN '00000000'"
	xSql = xSql & "  ELSE Right('0000000' + Convert(Varchar, WK_配送.企業CD), 8)"
	xSql = xSql & "  END + Right('000' + Convert(Varchar, WK_配送.店舗CD), 4) AS 企業店舗CD"
	xSql = xSql & " FROM (SELECT 企業CD, 配送部門CD, 店舗CD FROM VM_企業店舗食材"
	xSql = xSql & "		  WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
	xSql = xSql & "                         + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrAllKigyoTenpoCd & ")"
	xSql = xSql & "         AND 配送部門CD<>0"
	xSql = xSql & "       GROUP BY 企業CD, 配送部門CD, 店舗CD) WK_配送"
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql & "   ON WK_配送.企業CD=M_店舗.企業CD"
	xSql = xSql & "  AND WK_配送.配送部門CD=M_店舗.店舗CD"
	xSql = xSql & " union select 仕入先CD, 仕入先略称, 0 as 店舗CD , '0' as 企業店舗CD from M_企業仕入先"
	xSql = xSql & "	WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)) IN (" & apstrAllKigyoCd & ")"
	xSql = xSql & " ORDER BY 4, 1"

	apintComResult=cfMkArraySearchData(xSql,aplngComCnt,apstrComData,false)
	select case apintComResult
	case SQL_NG'ｴﾗｰ
		Call csOutputLogtxt(SQL_NG, "検索処理エラー：" & xSql, "Error", "gmrc03")
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE'検索ﾃﾞｰﾀ無し
		call asMessageHTML(1)
		exit function
	case SQL_SUCCESS
	end select

	'正常終了
	afGetMst_Kigyo = True

End Function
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
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aplngSvrKigyoCd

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
	
	'閉店店舗を含まない店舗データを取得
	If Not cfGetTenpoCSV(aplngSvrKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), astrReqSelKigyoTenpoCSV, True, false, agstrDateG_F, false) Then
		Call csOutputLogTxt(err.number, "afGetTenpoCSV(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gmrc03")
		Call asMessageHTML(SQL_NG)
		Exit Function
	End If
		
	afGetTenpoCSV= true
	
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
'*  更新履歴　: 2010/04/01 Rev10.4.1 新規作成 by 宮本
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
