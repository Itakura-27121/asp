<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : koushin.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 更新を行う
'*  備考　　　　　:
'*  更新履歴　　　: 2001/02/21 Ver 001 版数を001とする  by 山本
'*				 : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*               : 2008/03/19 支払日・支払先名のﾃﾞﾌｫﾙﾄ値を設定・自社仕入先CDでのソート機能追加 by 大庭
'*               : 2012/01/16 支払伝票自動起票機能追加 by 酒匂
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
<link rel="StyleSheet" type="text/css" href="<% = Buying_STYLESHEET %>">
<title>支払伝票</title>
</head>

<script language="javascript">
<!--

	history.forward(); 

function asOpenWin()
{
	//Win = window.open("","ReloadWin","toolbar=no,location=no,width=775,height=480,directories=no,status=no,menubar=no,scrollbars=no,resizable=no");
	//Win.moveTo(0,0);
	parent.opener.parent.opener.asjOpenWindow();
	frmKoushin.submit();
}

-->
</script>


<script Language="JavaScript">
<!--

//-->
</script>
<%
dim xSQL
dim apstrData
dim apstrShimeDate


Dim agstrKoushinbi			'更新日

'************ヘッダーファイル用***************
Dim agintKigyoCd			'企業CD
Dim aglngDenpyouNo			'伝票番号
Dim aglngShiiresakiCd		'仕入先コード
Dim agstrShiharaibi 		'支払日	
Dim aglngGoukeiKin          '伝票合計金額
Dim agstrUserId			    'ﾕｰｻﾞｰID

'****************明細ファイル用****************
Dim agintGyoNo				'行番号
Dim agcurShiharaiHou		'支払方法
Dim agcurShiharaiKin		'支払金額
Dim aglngTegataNo			'手形番号
Dim agstrTegataMankibi		'手形満期日
Dim agintMeisaiCnt          '明細行数

'****************企業マスタ用*****************
Dim agstrDataH				'支払伝票ﾍｯﾀﾞｰF情報
Dim agstrDataM				'支払伝票明細F情報
Dim agintPhase				'新規登録・更新判定フラグ
Dim agintErrCd				'エラーコード用変数
Dim agstrErrMsg				'エラーメッセージストリング

Dim apobjCommand
Dim i						'添え字

	call asMain()

Sub asMain()

	apstrShimeDate = ""
	'SQL作成
	xSQL = "SELECT 買掛締年月日 FROM S_買掛締F" & _
		   " WHERE 企業CD=" & clng(Session("wk_ComCD")) & _
		   " AND 仕入先CD=" & request("hidShiharaiCd") & _
		   " AND 買掛締年月日>='" & request("hidShiharaibi") & "'" & _
		   " order by 買掛締年月日 desc"
	select case cfGetSearchData(xSQL,apstrData,true) 
	case SQL_SUCCESS 
		'検索結果HTML
		' call asErrShime(apstrData)
		' exit sub
		apstrShimeDate = apstrData
		
	case SQL_NG
		
	    call csOutputLogTxt(err.number, "asMain(koushin.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkf080")
		agstrErrMsg="データベースエラー(管理者に問い合わせてください)"
		call asErrorHTML
		exit sub
	end select

	'S_買掛仮締Fもチェック　2012/01/16
	xSQL = "SELECT 買掛締年月日 FROM S_買掛仮締F" & _
		   " WHERE 企業CD=" & clng(Session("wk_ComCD")) & _
		   " AND 仕入先CD=" & request("hidShiharaiCd") & _
		   " AND 買掛締年月日>='" & request("hidShiharaibi") & "'" & _
		   " order by 買掛締年月日 desc"

	select case cfGetSearchData(xSQL,apstrData,true) 
	case SQL_SUCCESS 
		'検索結果HTML
		' call asErrShime(apstrData)
		' exit sub
		if apstrShimeDate = "" or apstrShimeDate < apstrData then
			apstrShimeDate = apstrData
		end if
	case SQL_NG
		
	    call csOutputLogTxt(err.number, "asMain(koushin.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkf080")
		agstrErrMsg="データベースエラー(管理者に問い合わせてください)"
		call asErrorHTML
		exit sub
	end select

	'買掛締済、買掛仮締済の場合はエラー
	if apstrShimeDate <> "" then
		call asErrShime(apstrShimeDate)
		exit sub
	end if

	'セッションチェック
	if not cfSessionChk then exit sub
	agintPhase = request("hidPhase")							'更新フラグ
	agintKigyoCd = clng(Session("wk_ComCD"))					'企業CD
	if (Request("hidDenpyouNo")="*") then
		aglngDenpyouNo=0
	else
		aglngDenpyouNo =clng(Request("hidDenpyouNo"))				'伝票番号
	end if
	
	aglngShiiresakiCd = cfZeroFmt(Request("hidShiharaiCd"),8)	'仕入先CD
	agstrShiharaibi = Request("hidShiharaibi")					'支払日
	agstrKoushinbi = Request("hidLastKoushinbi")				'更新日
	
	if ccur(Request("hidGoukeiKingaku"))<0 then
		aglngGoukeiKin = "-" & cfZeroFmt(ccur(Request("hidGoukeiKingaku"))*(-1),9)	'伝票合計金額
	else
		aglngGoukeiKin = "+" & cfZeroFmt(Request("hidGoukeiKingaku"),9)	'伝票合計金額
	end if
	
	agstrUserId = Session("LogonID")							'ﾕｰｻﾞｰID
	agintMeisaiCnt = cint(Request("hidMeisaiCnt"))-1			'明細行数
	'ﾍｯﾀﾞｰ情報	
	agstrDataH = aglngShiiresakiCd & agstrShiharaibi & aglngGoukeiKin 
	'明細情報
	agstrDataM=""
	
	For	i=0 to cint(Request("hidMeisaiCnt"))-1
		'手形ナンバー
		if Request("txtTegataNo" & i) = "" then
			aglngTegataNo = "00000000"
		else
			aglngTegataNo = cfZeroFmt(Request("txtTegataNo" & i),8)
		end if	
		
		'手形満期日
		if Request("selMankibi_Year" & i) = "NOSELECT" then
			agstrTegataMankibi = "0000000000"
		else
			agstrTegataMankibi = cfFormatDate(Request("selMankibi_Year" & i),Request("selMankibi_Month" & i),Request("selMankibi_Day" & i))
		end if
		
		'支払金額(マイナスチェック)
		if ccur(Request("txtKingaku" & i))<0 then
			agcurShiharaiKin="-" & cfZeroFmt(ccur(Request("txtKingaku" & i))*(-1),9)
		else
			agcurShiharaiKin="+" & cfZeroFmt(Request("txtKingaku" & i),9)
		end if
		
		agstrDataM = agstrDataM & Request("hidKoushinFlg" & i) & cfZeroFmt(Request("hidGyoNo" & i),2) & _
					 Request("selShiharaiMethod" & i) & agcurShiharaiKin & _
					 aglngTegataNo & agstrTegataMankibi
	Next

	'DB接続
	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	if (aglngDenpyouNo=0) then
		xSQL = " select 支払最終伝票番号,支払終了伝票番号,支払開始伝票番号 from M_企業" & _
			   " Where 企業CD=" & agintKigyoCd	
		
		objRS.Open xSQL,objConn,3,3
	
		'最新伝票番号取得
		if objRS.EOF then 
		'データベース接続解除
			call cfCloseDatabase
			agstrErrMsg="データがありませんでした（企業M）"
			call asErrorHTML
			exit sub
		else
			if clng(objRS("支払最終伝票番号")) >= clng(objRS("支払終了伝票番号")) then
				aglngDenpyouNo = clng(objRS("支払開始伝票番号"))	
			else
				aglngDenpyouNo = clng(objRS("支払最終伝票番号")) + 1
			end if
			objRS.close
			xSQL = "UPDATE M_企業 SET" & _
				   " 支払最終伝票番号=" & aglngDenpyouNo & _
				   " ,ﾕｰｻﾞID='" & Session("LogonID") & "'" & _
				   " ,更新日付='" & cfSetDatetime() & "'" & _ 
				   " WHERE 企業CD=" & agintKigyoCd
			
			objConn.execute(xSQL)
		end if
	end if	
	
	With apobjCommand
		'ｺﾈｸﾄ
		Set .ActiveConnection = objConn
		'TimeOut時間の設定
		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
		.CommandText = "PK_支払伝票"
		'ﾊﾟﾗﾒｰﾀ設定
		.Parameters.Append .CreateParameter("ErrCd",3,4)								'エラーCD
		.Parameters.Append .CreateParameter("KigyoCd",3,1,,agintKigyoCd)				'企業CD
		.Parameters.Append .CreateParameter("DenpyouNo",3,1,,aglngDenpyouNo)			'企業伝票番号
		.Parameters.Append .CreateParameter("UserId",200,1,8,agstrUserId)				'ﾕｰｻﾞｰID
		.Parameters.Append .CreateParameter("Phase",3,1,,agintPhase)					'更新フラグ
		.Parameters.Append .CreateParameter("DataH",200,1,28,agstrDataH)				'ﾍｯﾀﾞｰﾃﾞｰﾀ
		.Parameters.Append .CreateParameter("MeisaiCnt",3,1,,agintMeisaiCnt)			'明細カウント
		.Parameters.Append .CreateParameter("DataM",200,1,224,agstrDataM)				'明細ﾃﾞｰﾀ
		.Parameters.Append .CreateParameter("LastKoushinbi",200,1,19,agstrKoushinbi)	'更新日付
		'実行
		.Execute	
	end with

	
	agintErrCd = apobjCommand.Parameters("ErrCd").value
	agstrErrMsg = ""
	if cint(agintErrCd) <> 0 then
		select case agintErrCd
			case 777
				agstrErrMsg = "企業コード「" & agintKigyoCd & "」は他ユーザーによって削除されています。"
			case 900
				agstrErrMsg = "伝票番号" & aglngDenpyouNo & "は他ユーザーによって更新されています"
			case 950
				agstrErrMsg = "伝票番号" & aglngDenpyouNo & "のデータは他ユーザーによって登録されています"
			case else
				agstrErrMsg = "データベースエラー(管理者に問い合わせてください)<エラーコード>" & agintErrCd
		end select
		call asErrorHTML
	else
		call KekkaHtml
	end if
	
end sub
%>

<%
Sub KekkaHtml()
'************************************************************************
'*  関数名　　: Sub KekkaHtml() 
'*  版数　　　: 001
'*  機能概要　: 更新済みHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
Dim xDisabled

	if cstr(trim(request("hidShiharaiCd"))) = cstr(trim(request("hidLastShiharaiCd"))) then
		xDisabled = "disabled"
	else
		xDisabled = ""
	end if 

%>
	<body>
	<form action="default.asp" method="post" name="frmKoushin" target="ReloadWin">
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr>
	<td align="center"><font color="red"><strong>正常に更新が終了しました</strong></font><br><br>
	
	<input type="button" value="閉じる" name="btnClose" style="width:100px" 
	       onclick="opener.parent.close();">&nbsp;
	       
	<input type="button" value="新規登録" name="btnShinki" style="width:100px" 
	       onclick="opener.parent.close();hidNextFlg.value=0;asOpenWin();" >&nbsp;
	       
	<input type="button" value="次支払先登録" name="btnNext" style="width:100px" 
	       onclick="opener.parent.close();hidNextFlg.value=1;asOpenWin();" <%=xDisabled%>>
	
	</td></tr>
	</table>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidShiharaibi" value="<%=agstrShiharaibi%>">
	<input type="hidden" name="hidSort" value="<%=request("hidSort")%>">
	<input type="hidden" name="hidNextFlg">
	<input type="hidden" name="hidShiharaiCd" value="<%=request("hidShiharaiCd")%>">
	<input type="hidden" name="hidLastShiharaiCd" value="<%=request("hidLastShiharaiCd")%>">
	</form>
	</body>
<%
end sub
%>

<%
Sub asErrShime(apStrShimebi)
'************************************************************************
'*  関数名　　: Sub asErrShime() 
'*  版数　　　: 001
'*  機能概要　: 更新済みHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
dim xErrMsg

if right(apStrShimebi,2)=99 then
	xErrMsg = left(apStrShimebi,8) & "末日"
else
	xErrMsg = apStrShimebi
end if

%>
	
	<body>
	<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr>
	<td align="center"><font color="red"><strong><%=xErrMsg%>より新しい支払日を入力してください</strong><br><br>
	<input type="button" value="閉じる" id=button2 name=button2 style="width:70px" onclick="window.close();">
	</td></tr>
	</table>
	</body>
<%
end sub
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
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errMsg=<% = agstrErrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>

<%
End Sub
%>


