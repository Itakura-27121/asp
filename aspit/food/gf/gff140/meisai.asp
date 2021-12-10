<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 小口現金締の明細画面を作成
'*  備考        :
'*  更新履歴    : 2008/03/14 Ver 001 版数を001とする  by 姫原
'*              : 2008/11/13 Ver 002                  by 土井
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->

<html>
<head><STRONG></STRONG>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">

<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script Language="JavaScript">
<!--

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}

//検索画面初期時のコマンド画面、明細画面の変更処理（実行中）
function afCommandRedraw_Execute()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=2";
}

//検索実行後のコマンド画面の変更処理(検索データ無しまたは実行可能仕入先無し)
function afCommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
}

//締済み件数=表示件数の場合ボタンをdisableにする
function afDisableBtn()
{
	var RecCnt = parent.fraMeisai.document.frmIchiran.hidRecCnt.value;
	var ZumiCnt =parent.fraMeisai.document.frmIchiran.hidZumiCnt.value;
	//if (RecCnt == ZumiCnt) {
	if (RecCnt == 0) {
		parent.fraMeisai.document.frmIchiran.btnChecked_All.disabled=true;
		parent.fraMeisai.document.frmIchiran.btnChecked_None.disabled=true;
		afExecimg3();
	}
	else {
		CommandRedrawOK();
	}
}
function afExecimg3()
{
	parent.fraCommand.imgExec.setAttribute("disabled", true);
	parent.fraCommand.imgExec.src="../images/jikko_disable.gif";
}

//全行チェック
function afSentakuChecked(apFlg)
{
	var apIdx = 1;
	while (apIdx <= document.frmIchiran.hidRecCnt.value){
		parent.fraMeisai.document.frmIchiran.elements["chkSentaku" + apIdx].checked = apFlg;
		apIdx++;
	}

	if (document.frmIchiran.hidAllCnt.value==1) {
		if (apFlg==true) {
			if (document.frmIchiran.chkSentakuFlg.value=='chk') {
				document.frmIchiran.hidSentaku.value='on';
			}else{
				parent.fraMeisai.document.frmIchiran.hidSentaku.value='';
			}
		}else{
			parent.fraMeisai.document.frmIchiran.hidSentaku.value='';
		}
		return true;	
	}
	
	apIdx = 0;
	while (apIdx <= document.frmIchiran.hidAllCnt.value-1){
		if (apFlg==true) {
			if (document.frmIchiran.chkSentakuFlg[apIdx].value=='chk') {
				document.frmIchiran.hidSentaku[apIdx].value='on';
			}else{
				parent.fraMeisai.document.frmIchiran.hidSentaku[apIdx].value='';
			}
		}else{
			parent.fraMeisai.document.frmIchiran.hidSentaku[apIdx].value='';
		}
		apIdx++;
	}	
	return true;
}

function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle,xMsg){
	var url
	var option
	var intLeft
	var intTop
	
	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0)  intTop  = 0;
	
	url = '../../common/status.asp';
	url =  url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle + '&str_msg=' + xMsg;
	
	option = 'width=400px,height=50px,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'
	
	subWin = window.open(url,'subWindow',option)
}	
//-->
</script>
</head>
<%
	'■変数■
	Dim aglngKigyoCd				'引継企業CD
	Dim agstrUserId					'引継ﾕｰｻﾞID
	Dim agstrSessionID  			'ｾｯｼｮﾝID
	Dim agstrDateTime   		    '現在日時
	Dim agstrCommandPhase			'引継ﾌｪｲｽﾞ
	Dim agstrShimeYM				'締年月
	Dim agstrShimeBYM				'前締年月
	Dim agstrShimeDD				'締日(決算日)
	Dim agstrGetudoFlg				'月度ﾌﾗｸﾞ
	Dim agstrShimeFlg				'締ﾌﾗｸﾞ（0：締　1：締解除）

	Dim agstrStartDate				'開始日
	Dim agstrEndDate				'終了日
	Dim agstrSysDate				'system
	
	Dim apstrCommandPhase			'実行ﾌｪｰｽﾞ
	Dim agstrStatus					'処理ステータス
	Dim agstrSyoriFlg				'実行結果
	Dim agstrErrCd
	
	Dim apstrTaisyoData()	'締対象格納
	Dim apintTaisyoCnt		'締対象件数
	Dim apstrShimeData()	'締ﾃﾞｰﾀ格納
	Dim apintShimeCnt		'締ﾃﾞｰﾀ件数
	Dim agstrTblData()				'検索結果データ
	Dim aglngTotalData				'検索データ総数
	Dim agblnResultFlg				'検索結果フラグ
	Dim agstrSql					'SQL
	Dim agstrBiko					'備考
	Dim apstrWkTime

	Dim agSimebi
	Dim agGFlg
	
	dim strMessage

	Const NOT_EXECUTE_COLOR = "DarkGray"

	'■定数■
	Const EXC_ERR = 99				'実行ｴﾗｰ

	'メイン
	call Main

Sub Main()

    on error resume next
    
	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")			'引継企業CD
	agstrUserId = Session("LogonID")
	agstrSessionID = session.SessionID			'ｾｯｼｮﾝID
	agstrDateTime  = cfSetDatetime			    '現在日時
	'引継ﾌｪｲｽﾞ
	apstrCommandPhase = Request("hidCommandPhase")  
	'締年月
	agstrShimeYM = Request("Taisho_Year") & "/" & Request("Taisho_Month")
	agstrShimeDD = Request("hidShimeDD")
	'締日が一桁の場合
	if len(agstrShimeDD)=1 then
		agstrShimeDD = "0" & agstrShimeDD
	end if
	'締日が月末の場合
	if agstrShimeDD = 99 then
		agstrShimeDD = right(dateadd("d", -1, dateadd("m",1,agstrShimeYM & "/01")),2)
	end if
	if Request("hidWkTime")="" then
		apstrWkTime=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	else
		apstrWkTime=Request("hidWkTime")
	end if
	'締ﾌﾗｸﾞ
	agstrShimeFlg = Request("rdoShime")
	'明細表示
	call asMain
	'DB接続解除
	call cfCloseDatabase
	
end sub
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************

	'データベース接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
	end if

	'各ファイル存在チェック
	if not afFirstCheck() then exit sub		'表示対象ﾃﾞｰﾀ取得
	if cint(agstrGetudoFlg) = 0 and Request("hidShimeDD")<>99 then
		agstrShimeYM = Format(dateadd("m",1,agstrShimeYM),"yyyy/mm")
	end if
	
	if Request("hidSyoriFlg")<>"" then
		if Request("hidSyoriFlg") = 1 then	'EXE正常終了
			'表示対象ﾃﾞｰﾀ取得
			if not afGetTaisyo() then exit sub
			'ﾜｰｸﾃｰﾌﾞﾙﾃﾞｰﾀ取得
			if not afGetWKData(2) then exit sub
			call asEditHTML2
		else
			if agstrShimeFlg = 0 then
				asErrorHTML(4)	'締処理の場合
			else
				asErrorHTML(5)	'締解除処理の場合
			end if
		end if
		exit sub
	end if
		
	select case apstrCommandPhase
	case "EXECUTE"
	'実行
		if agstrShimeFlg = 0 then	'締処理の場合のみ
			''各ファイル存在チェック
			'if not afFirstCheck() then exit sub
		end if
		'表示対象ﾃﾞｰﾀ取得
		if not afGetTaisyo() then exit sub
		'ﾜｰｸﾃｰﾌﾞﾙに登録
		if not afWKUpd() then
			call csOutputLogTxt(err.number, "afWKUpd(meisai.asp):" & err.Description, "Error","gff140")
			call asErrorHTML(99)
			exit sub
		end if
		'ﾜｰｸﾃｰﾌﾞﾙﾃﾞｰﾀ取得
		if not afGetWKData(1) then exit sub
		call asEditHTML
		'VB起動
		call asExecute_Run
	case "DOING"
	'実行中or実行終了
		'if Not(afExecuteDone) then exit sub
		'call asEditHTML
	case else
	'初期表示
		if Not(afGetTaisyo()) then exit sub
		call asEditHTML
	end select
	
end sub
%>

<%
function afGetTaisyo()
'************************************************************************
'*  関数名　　: function afGetTaisyo() 
'*  版数　　　: 001
'*  機能概要　: 締対象データの取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功,false:失敗
'*  備考　　　:
'*  更新履歴　: 2006/08/23 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2008/11/13 Ver 002                  by 土井
'************************************************************************
Dim xSql				'SQL
Dim xIsankin			'違算金額
Dim xIdx				'ｲﾝﾃﾞｯｸｽ
Dim xTemp()				'Temp
Dim xCnt				'件数
Dim xZenKaiShime		'前月買掛締日
Dim xstrShimeDD
Dim xstrShimeYM
Dim xstrStartDate
Dim xstrEndDate

On Error Resume Next

	afGetTaisyo=false
	

	'処理終了日取得
	if Request("hidShimeDD")=99 then
		xstrShimeDD = 99
	else
		xstrShimeDD = agstrShimeDD
	end if
	if cint(agstrGetudoFlg) = 0 and Request("hidShimeDD")<>99 then
		xstrShimeYM = Format(dateadd("m",-1,agstrShimeYM),"yyyy/mm")
	else
		xstrShimeYM = agstrShimeYM
	end if
	call csGetGetudoDate(xstrShimeYM, xstrShimeDD, agstrGetudoFlg, xstrStartDate, xstrEndDate)	
	
	xSql = "SELECT M_店舗.店舗CD, M_店舗.店舗名称, A.締年月日, A.処理ﾒｯｾｰｼﾞ "
	xSql = xSql & "FROM M_店舗 LEFT JOIN "
	xSql = xSql & "(SELECT F_小口現金締F.企業CD, F_小口現金締F.店舗CD, F_小口現金締F.締年月日, WF_小口現金締管理.処理ﾒｯｾｰｼﾞ " 
	xSql = xSql & "FROM F_小口現金締F LEFT JOIN WF_小口現金締管理 ON (F_小口現金締F.企業CD = WF_小口現金締管理.企業CD "
	xSql = xSql & "AND F_小口現金締F.店舗CD = WF_小口現金締管理.店舗CD AND F_小口現金締F.締年月日 = WF_小口現金締管理.締年月日) "
	xSql = xSql & "WHERE LEFT(F_小口現金締F.締年月日,7) = '" & agstrShimeYM & "') as A "
	xSql = xSql & "ON (M_店舗.企業CD = A.企業CD AND M_店舗.店舗CD = A.店舗CD) " 
	xSql = xSql & "LEFT JOIN M_小口現金基本 ON (M_小口現金基本.企業CD = A.企業CD) "
	xSql = xSql & "LEFT JOIN M_店舗詳細 ON (M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD) "
	xSql = xSql & "LEFT JOIN M_企業修正 ON (M_店舗.企業CD = M_企業修正.企業CD) "
	xSql = xSql & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " AND M_店舗.店舗区分 = 0 "
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & xstrStartDate & "'"
	xSql = xSql & "ORDER BY M_店舗.店舗CD"
		
	select case cfMkArraySearchData(xSql,apintTaisyoCnt,apstrTaisyoData,true)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTaisyo(meisai.asp):【SQL】(" & xSql & ") " &  err.Description, "Error","gff140")
		call asErrorHTML(SQL_NG)
		exit function
	end select

	afGetTaisyo=true
	
End function
%>

<%
function afGetWKData(ByVal pStatus)
'************************************************************************
'*  関数名　　: function afGetWKData() 
'*  版数　　　: 001
'*  機能概要　: 締対象データの取得
'*  引数　　　: 1：実行時　2：実行後
'*  戻り値　　: True:成功,false:失敗
'*  備考　　　:
'*  更新履歴　: 2008/11/13 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xSql				'SQL
Dim xIsankin			'違算金額
Dim xIdx				'ｲﾝﾃﾞｯｸｽ
Dim xTemp()				'Temp
Dim xCnt				'件数
Dim xZenKaiShime		'前月買掛締日

On Error Resume Next

	afGetWKData=false
	
	xSql = "SELECT 店舗CD FROM WF_小口現金締管理"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd & " AND 締年月日='" & agstrShimeYM & "/" & agstrShimeDD & "' AND 処理ｽﾃｰﾀｽ=" & cint(pStatus)
	xSql = xSql & " ORDER BY 店舗CD"

	select case cfMkArraySearchData(xSql,apintShimeCnt,apstrShimeData,true)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetWKData(meisai.asp):【SQL】(" & xSql & ") " &  err.Description, "Error","gff140")
		call asErrorHTML(SQL_NG)
		exit function
	end select

	afGetWKData=true
	
End function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成(企業-仕入先)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/08/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xRow			'ｲﾝﾃﾞｯｸｽ
Dim xShime			'種類(項目)
Dim xBiko			'備考
Dim xBgColor		'背景色
Dim xFrColor		'字色
Dim xCheck			'選択
Dim xZenShimeMonth	'前回買掛締月
Dim xShimeFrom		'今回買掛締期間
Dim xShimeTo		'今回買掛締期間
Dim xBk_Kigyo		'企業CDﾊﾞｯｸｱｯﾌﾟ
Dim xEnable			'使用可否
Dim aplngIdx2		'表示件数
Dim aplngZumi		'締済みﾌﾗｸﾞ
Dim xShimeMsg
Dim xSql
Dim xValue
Dim xNyukin
Dim xShukin
Dim xChkTaisyo		'ﾁｪｯｸ対象店舗(0:対象外 1:対象)

aplngZumi = 0

if apstrCommandPhase = "" then
%>
<body onload="afDisableBtn()">
<%
else
%>
<body onload="afCommandRedraw_Execute();">
<%
end if
%>
<br>
<form method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
	<%
	if agstrShimeFlg = 1 then	'締解除処理
	%>
	<table ALIGN="center" width="500px" height="40px" BORDER="0">
		<tr><td align="left"><img SRC="images/kaijo.gif" align="left" height="40px"></td></tr>
		<!--testdoi-->
		<tr><td><%=strMessage%></td></tr>	
	</table>
	<br>	
	<%
	end if
	%>
<%	select case apstrCommandPhase
	case "" 	'初期検索時のみ
%>
	<table ALIGN="center" width="500px" height="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="23px">
		<td noWrap ALIGN="center">
			<INPUT type="button" value="全件選択" name="btnChecked_All" style="WIDTH: 90px" onclick="afSentakuChecked(true);"></td>
		<td width="10px"></td>
		<td noWrap ALIGN="center">
			<INPUT type="button" value="全件選択解除" name="btnChecked_None" style="WIDTH: 90px" onclick="afSentakuChecked(false);"></td>
	</tr>
	</table>
<%	case "EXECUTE"
%>
	<table ALIGN="center" width="500px" height="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="23px">
		<td noWrap ALIGN="center">
			<INPUT type="button" value="全件選択" name="btnChecked_All" style="WIDTH: 90px" disabled></td>
		<td width="10px"></td>
		<td noWrap ALIGN="center">
			<INPUT type="button" value="全件選択解除" name="btnChecked_None" style="WIDTH: 90px" disabled></td>
	</tr>
	</table>
<%	end select	%>
	<INPUT type="hidden" name="hidSentaku" value="">
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="650px"
	 bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px" bgcolor="<% = GF_TABLE_TITLE %>">
			<td noWrap width="10%" ALIGN="center"><font color="white">選択</font></td>
			<td noWrap width="40%" ALIGN="center"><font color="white">店舗名称</font></td>
			<td noWrap width="10%" ALIGN="center"><font color="white">種類</font></td>
			<td noWrap width="40%" ALIGN="center"><font color="white">備考</font></td>
		</tr>
<%
	xBk_Kigyo=0
	xEnable="true"
	aplngIdx2=0
	for xRow=0 to apintTaisyoCnt-1
%>
<%	select case apstrCommandPhase
	case "" 	'初期検索時のみ

	if agstrShimeFlg = 0 then	'締処理時

		'初期値ｾｯﾄ	
		xBgColor=NOT_EXECUTE_COLOR
		'xFrColor="white"
		xFrColor=GF_TABLE_FIELD
		if apstrTaisyoData(2,xRow)<>"" then
		'締済みﾁｪｯｸ
			aplngZumi = aplngZumi + 1
			xShime="締済"
			xCheck=1
			xShimeMsg = apstrTaisyoData(3,xRow)
		else
			'今回初締かﾁｪｯｸ
			xSql = "SELECT 締年月日 FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
			select case cfGetSearchData(xSql, xValue, true)
			case SQL_DATA_NONE, SQL_NG
				'締処理ﾃﾞｰﾀが過去にない場合、入出金が発生した年月度(最古)のみﾁｪｯｸができるようにする。
				xSql = "SELECT MIN(年月日) FROM F_小口現金入金F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
				call cfGetSearchData(xSql, xNyukin, true)
				xSql = "SELECT MIN(年月日) FROM F_小口現金出金F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
				call cfGetSearchData(xSql, xShukin, true)
				if isnull(xNyukin) and isnull(xShukin) then
					xChkTaisyo = 0	'入出金ﾃﾞｰﾀが過去に1件もないため、締処理対象外
				else
					if isnull(xNyukin) then
						if left(xShukin,7) <> agstrShimeYM then
							xChkTaisyo = 0	'出金ﾃﾞｰﾀの最古年月日が今回の締対象日でないため、処理対象外
						else
							xChkTaisyo = 1	'処理対象
						end if
					elseif isnull(xShukin) then
						if left(xNyukin,7) <> agstrShimeYM then
							xChkTaisyo = 0	'入金ﾃﾞｰﾀの最古年月日が今回の締対象日でないため、処理対象外
						else
							xChkTaisyo = 1	'処理対象
						end if
					else
						if left(xNyukin,7) >= left(xShukin,7) then
							xValue = left(xNyukin,7)
						else
							xValue = left(xShukin,7)
						end if
						if xValue <> agstrShimeYM then
							xChkTaisyo = 0	'入出ﾃﾞｰﾀの最古年月日が今回の締対象日でないため、処理対象外
						else
							xChkTaisyo = 1	'処理対象
						end if
					end if
				end if
			case else
				xChkTaisyo = 0	'前月ﾃﾞｰﾀがある場合ﾁｪｯｸ対象とする
			end select
			
			'前回締済みかﾁｪｯｸ
			xSql = "SELECT 締年月日 FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
			xSql = xSql & " AND LEFT(締年月日,7)='" & Format(dateadd("m", -1, agstrShimeYM),"yyyy/mm") & "'"
			select case cfGetSearchData(xSql, xValue, true)
			case SQL_DATA_NONE, SQL_NG	'前月ﾃﾞｰﾀ無
			
			case else	'前月ﾃﾞｰﾀ有
				xChkTaisyo = 1
			end select
			
			if xChkTaisyo = 0 then
				aplngZumi = aplngZumi + 1
				xShime="前無"
				xCheck=2
				xShimeMsg = ""
			else
				'今回締対象のデータをﾜｰｸにInsert
				xSql = "SELECT 締年月日 FROM WF_小口現金締管理 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
				xSql = xSql & " AND LEFT(締年月日,7)='" & agstrShimeYM & "'"
				select case cfGetSearchData(xSql, xValue, true)
				case SQL_SUCCESS
					if not cfConnectDatabase() then
						exit sub
					end if
					xSql = "UPDATE WF_小口現金締管理 SET 処理ｽﾃｰﾀｽ=0, 処理終了日='', 処理開始日='" & Now() & "', "
					xSql = xSql & "締年月日='" & agstrShimeYM & "/" & agstrShimeDD & "' "
					xSql = xSql & "WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow) & " "
					xSql = xSql & "AND LEFT(締年月日,7)='" & agstrShimeYM & "'"
					objConn.execute xSql
					if err<>0 then
						Call asMsgHTML(99)
					end if
				case SQL_DATA_NONE
					if not cfConnectDatabase() then
						exit sub
					end if
					xSql = "INSERT INTO WF_小口現金締管理 VALUES(" & aglngKigyoCd & "," & apstrTaisyoData(0,xRow)
					xSql = xSql & ",'" & agstrShimeYM & "/" & agstrShimeDD & "',0,'','" & Now() & "','')"
					objConn.execute xSql
					if err<>0 then
						Call asMsgHTML(99)
					end if
				end select
				'xBgColor = "white"
				xBgColor = GF_TABLE_FIELD
				xFrColor = "black"
				xShime = ""
				xCheck=0
				aplngIdx2 = aplngIdx2 + 1
				xShimeMsg = ""
			end if
		end if

	else	'締解除処理時
		'初期値ｾｯﾄ
		xBgColor=NOT_EXECUTE_COLOR
		'xFrColor="white"
		xFrColor=GF_TABLE_FIELD
		if apstrTaisyoData(2,xRow)<>"" then
			'次月以降の締済みﾁｪｯｸ
			xValue = ""
			xSql = "SELECT 締年月日 FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
			xSql = xSql & " AND LEFT(締年月日,7)>='" & Format(dateadd("m", 1, agstrShimeYM),"yyyy/mm") & "'"
			call cfGetSearchData(xSql, xValue, true)
			if xValue="" then	
				'今回締解除対象のデータをﾜｰｸにInsert
				xSql = "SELECT 締年月日 FROM WF_小口現金締管理 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
				xSql = xSql & " AND LEFT(締年月日,7)='" & agstrShimeYM & "'"
				select case cfGetSearchData(xSql, xValue, true)
				case SQL_SUCCESS
					if not cfConnectDatabase() then
						exit sub
					end if
					xSql = "UPDATE WF_小口現金締管理 SET 処理ｽﾃｰﾀｽ=0, 処理終了日='', 処理開始日='" & Now() & "' "
					xSql = xSql & "WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow) & " "
					xSql = xSql & "AND LEFT(締年月日,7)='" & agstrShimeYM & "'"
					objConn.execute xSql
					if err<>0 then
						Call asMsgHTML(99)
					end if
				case SQL_DATA_NONE
					if not cfConnectDatabase() then
						exit sub
					end if
					xSql = "INSERT INTO WF_小口現金締管理 VALUES(" & aglngKigyoCd & "," & apstrTaisyoData(0,xRow)
					xSql = xSql & ",'" & agstrShimeYM & "/" & agstrShimeDD & "',0,'','" & Now() & "','')"
					objConn.execute xSql
					if err<>0 then
						Call asMsgHTML(99)
					end if
				end select
				aplngIdx2 = aplngIdx2 + 1
				xShime="締済"
				xCheck=0
				xShimeMsg = ""
				'xBgColor = "white"
				xBgColor = GF_TABLE_FIELD
				xFrColor = "black"
			else
				xShime = ""
				xCheck=1
				xShimeMsg = "翌月以降の締データが存在します。"			
			end if
		else
			xShime = ""
			xCheck=1
			xShimeMsg = "締処理は行われていません。"
		end if
	end if
%>
		<tr height="20px" bgcolor="<%=xBgColor%>">
			<td noWrap ALIGN="center">
			<INPUT type="hidden" name="hidSentaku" value="">
			<%if xCheck=0 then%>
				<INPUT type="checkbox" name="chkSentaku<%=aplngIdx2%>" value="<%=cfSetSpace(apstrTaisyoData(0,xRow))%>" 
						onclick="if (this.checked){frmIchiran.hidSentaku[<%=xRow%>].value='<%=cfSetSpace(apstrTaisyoData(0,xRow))%>'}else{frmIchiran.hidSentaku[<%=xRow%>].value=''}">
				<INPUT type="hidden" name="chkSentakuFlg" value='chk'>
			<%else%>
				<INPUT type="hidden" name="chkSentakuFlg" value=''>
			<%end if%>
			</td>
			<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%=cfSetSpace(apstrTaisyoData(1,xRow))%></font></td>
			<td noWrap ALIGN="center"><font color="<%=xFrColor%>"><%=cfSetSpace(xShime)%></font></td>
			<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%=cfSetSpace(xShimeMsg)%></font></td>
		</tr>
<%			
	case "EXECUTE"	'実行
		dim xChexk2
		dim xRow2
		'初期値ｾｯﾄ	
		xBgColor=NOT_EXECUTE_COLOR
		'xFrColor="white"
		xFrColor=GF_TABLE_FIELD
		xChexk2=""
		'ﾁｪｯｸ済か判別
		for xRow2=0 to apintShimeCnt-1
			if cint(apstrTaisyoData(0,xRow)) = cint(apstrShimeData(0,xRow2)) then
				xChexk2 = "checked"
				exit for
			end if
		next
		
		if agstrShimeFlg = 0 then	'締処理時
			if apstrTaisyoData(2,xRow)<>"" then
			'締済みﾁｪｯｸ
				xShime="締済"
				xCheck=1
			else
				'今回初締かﾁｪｯｸ
				xSql = "SELECT 締年月日 FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
				select case cfGetSearchData(xSql, xValue, true)
				case SQL_DATA_NONE, SQL_NG
					'締処理ﾃﾞｰﾀが過去にない場合、入出金が発生した年月度(最古)のみﾁｪｯｸができるようにする。
					xSql = "SELECT MIN(年月日) FROM F_小口現金入金F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
					call cfGetSearchData(xSql, xNyukin, true)
					xSql = "SELECT MIN(年月日) FROM F_小口現金出金F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
					call cfGetSearchData(xSql, xShukin, true)
					if isnull(xNyukin) and isnull(xShukin) then
						xChkTaisyo = 0	'入出金ﾃﾞｰﾀが過去に1件もないため、締処理対象外
					else
						if isnull(xNyukin) then
							if left(xShukin,7) <> agstrShimeYM then
								xChkTaisyo = 0	'出金ﾃﾞｰﾀの最古年月日が今回の締対象日でないため、処理対象外
							else
								xChkTaisyo = 1	'処理対象
							end if
						elseif isnull(xShukin) then
							if left(xNyukin,7) <> agstrShimeYM then
								xChkTaisyo = 0	'入金ﾃﾞｰﾀの最古年月日が今回の締対象日でないため、処理対象外
							else
								xChkTaisyo = 1	'処理対象
							end if
						else
							if left(xNyukin,7) >= left(xShukin,7) then
								xValue = left(xNyukin,7)
							else
								xValue = left(xShukin,7)
							end if
							if xValue <> agstrShimeYM then
								xChkTaisyo = 0	'入出ﾃﾞｰﾀの最古年月日が今回の締対象日でないため、処理対象外
							else
								xChkTaisyo = 1	'処理対象
							end if
						end if
					end if
				case else
					xChkTaisyo = 0	'前月ﾃﾞｰﾀがある場合ﾁｪｯｸ対象とする
				end select
				'前回締済みかﾁｪｯｸ
				xSql = "SELECT 締年月日 FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
				xSql = xSql & " AND LEFT(締年月日,7)='" & Format(dateadd("m", -1, agstrShimeYM),"yyyy/mm") & "'"
				select case cfGetSearchData(xSql, xValue, true)
				case SQL_DATA_NONE, SQL_NG
				case else
					xChkTaisyo = 1
				end select
				
				if xChkTaisyo = 0 then
					aplngZumi = aplngZumi + 1
					xShime="前無"
					xCheck=2
					xShimeMsg = ""
				else
					'xBgColor = "white"
					xBgColor = GF_TABLE_FIELD
					xFrColor = "black"
					xShime = ""
					xCheck=0
					xShimeMsg = ""
				end if
			end if
		
		else	'締解除処理時
			if apstrTaisyoData(2,xRow)<>"" then
				'次月以降の締済みﾁｪｯｸ
				xValue = ""
				xSql = "SELECT 締年月日 FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
				xSql = xSql & " AND LEFT(締年月日,7)>='" & Format(dateadd("m", 1, agstrShimeYM),"yyyy/mm") & "'"
				call cfGetSearchData(xSql, xValue, true)
				if xValue="" then	
					'締済みﾁｪｯｸ
					aplngIdx2 = aplngIdx2 + 1
					xShime="締済"
					xCheck=0
					xShimeMsg = ""
					'xBgColor = "white"
					xBgColor = GF_TABLE_FIELD
					xFrColor = "black"
				else
					xShime = ""
					xCheck=1
					xShimeMsg = "翌月以降の締データが存在します。"
				end if			
			else
				xShime = ""
				xCheck=1
				xShimeMsg = "締処理は行われていません。"
			end if		
		end if 	
%>
		<tr height="20px" bgcolor="<% = xBgColor %>">
			<td noWrap ALIGN="center">
			<%if xCheck=0 then%>
				<INPUT type="checkbox" name="chkSentaku<%=aplngIdx2%>" value="<%=cfSetSpace(apstrTaisyoData(0,xRow))%>" <%=xChexk2%> disabled>
			<%end if%>
			<INPUT type="hidden" name="hidSentaku" value="">
			</td>
			<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%= cfSetSpace(apstrTaisyoData(1,xRow)) %></font></td>
			<td noWrap ALIGN="center"><font color="<%=xFrColor%>"><%=cfSetSpace(xShime)%></font></td>
			<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%=cfSetSpace(xShimeMsg)%></font></td>
		</tr>
<%	end select	%>

<%	
	next	
%>
	</table>
		<input type="hidden" name="hidFcKigyo" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="Shime_Year" value="<%=Request("Taisho_Year")%>">
		<input type="hidden" name="Shime_Month" value="<%=Request("Taisho_Month")%>">
		<input type="hidden" name="hidShimeDD" value="<%=Request("hidShimeDD")%>">
		<input type="hidden" name="hidShimeYM" value="<%=agstrShimeYM%>">
		<input type="hidden" name="hidShimePatern" value="<%=Request("hidShimePatern")%>">
		<input type="hidden" name="hidCommandPhase" value="EXECUTE">
		<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
		<input type="hidden" name="hidRecCnt" value="<%=aplngIdx2%>">
		<input type="hidden" name="hidZumiCnt" value="<%=aplngZumi%>">
		<input type="hidden" name="rdoShime" value="<%=Request("rdoShime")%>">
		<input type="hidden" name="hidAllCnt" value="<%=apintTaisyoCnt%>">
		<input type="hidden" name="hidSyoriFlg">
</form>
	
</body>
</script>
</html>

<%
end sub
%>

<%
Sub asEditHTML2()
'************************************************************************
'*  関数名　　: Sub asEditHTML2() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成(企業-仕入先)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/13 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xRow			'ｲﾝﾃﾞｯｸｽ
Dim xShime			'種類(項目)
Dim xBiko			'備考
Dim xBgColor		'背景色
Dim xFrColor		'字色
Dim xCheck			'選択
Dim xZenShimeMonth	'前回買掛締月
Dim xShimeFrom		'今回買掛締期間
Dim xShimeTo		'今回買掛締期間
Dim xBk_Kigyo		'企業CDﾊﾞｯｸｱｯﾌﾟ
Dim xEnable			'使用可否
Dim aplngIdx2		'表示件数
Dim aplngZumi		'締済みﾌﾗｸﾞ
Dim xShimeMsg
Dim xSql
Dim xValue
Dim xNyukin
Dim xShukin
Dim xChkTaisyo		'ﾁｪｯｸ対象店舗(0:対象外 1:対象)

aplngZumi = 0
%>
<body onload="afDisableBtn()">
<br>
<form method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
	<%
	if agstrShimeFlg = 1 then	'締解除処理
	%>
	<table ALIGN="center" width="500px" height="40px" BORDER="0">
		<tr><td align="left"><img SRC="images/kaijo.gif" align="left" height="40px"></td></tr>	
	</table>
	<br>	
	<%
	end if
	%>
	<table ALIGN="center" width="500px" height="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="23px">
		<td noWrap ALIGN="center">
			<INPUT type="button" value="全件選択" name="btnChecked_All" style="WIDTH: 90px" onclick="afSentakuChecked(true);"></td>
		<td width="10px"></td>
		<td noWrap ALIGN="center">
			<INPUT type="button" value="全件選択解除" name="btnChecked_None" style="WIDTH: 90px" onclick="afSentakuChecked(false);"></td>
	</tr>
	</table>
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="650px"
	 bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
		<tr height="23px" bgcolor="<% = GF_TABLE_TITLE %>">
			<td noWrap width="10%" ALIGN="center"><font color="white">選択</font></td>
			<td noWrap width="40%" ALIGN="center"><font color="white">店舗名称</font></td>
			<td noWrap width="10%" ALIGN="center"><font color="white">種類</font></td>
			<td noWrap width="40%" ALIGN="center"><font color="white">備考</font></td>
		</tr>
<%
	xBk_Kigyo=0
	xEnable="true"
	aplngIdx2=0
	for xRow=0 to apintTaisyoCnt-1

		dim xChexk2
		dim xRow2
		'初期値ｾｯﾄ	
		xBgColor=NOT_EXECUTE_COLOR
		'xFrColor="white"
		xFrColor=GF_TABLE_FIELD
		xChexk2=""
		'ﾁｪｯｸ済か判別
		for xRow2=0 to apintShimeCnt-1
			if cint(apstrTaisyoData(0,xRow)) = cint(apstrShimeData(0,xRow2)) then
				xChexk2 = "checked"
				exit for
			end if
		next
		'初期値ｾｯﾄ
		xBgColor=NOT_EXECUTE_COLOR
		'xFrColor="white"
		xFrColor=GF_TABLE_FIELD

	if agstrShimeFlg = 0 then	'締処理時

		if apstrTaisyoData(2,xRow)<>"" then
		'締済みﾁｪｯｸ
			aplngZumi = aplngZumi + 1
			xShime="締済"
			xCheck=1
			xShimeMsg = apstrTaisyoData(3,xRow)
		else
			'今回初締かﾁｪｯｸ
			xSql = "SELECT 締年月日 FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
			select case cfGetSearchData(xSql, xValue, true)
			case SQL_DATA_NONE, SQL_NG
				'締処理ﾃﾞｰﾀが過去にない場合、入出金が発生した年月度(最古)のみﾁｪｯｸができるようにする。
				xSql = "SELECT MIN(年月日) FROM F_小口現金入金F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
				call cfGetSearchData(xSql, xNyukin, true)
				xSql = "SELECT MIN(年月日) FROM F_小口現金出金F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
				call cfGetSearchData(xSql, xShukin, true)
				if isnull(xNyukin) and isnull(xShukin) then
					xChkTaisyo = 0	'入出金ﾃﾞｰﾀが過去に1件もないため、締処理対象外
				else
					if isnull(xNyukin) then
						if left(xShukin,7) <> agstrShimeYM then
							xChkTaisyo = 0	'出金ﾃﾞｰﾀの最古年月日が今回の締対象日でないため、処理対象外
						else
							xChkTaisyo = 1	'処理対象
						end if
					elseif isnull(xShukin) then
						if left(xNyukin,7) <> agstrShimeYM then
							xChkTaisyo = 0	'入金ﾃﾞｰﾀの最古年月日が今回の締対象日でないため、処理対象外
						else
							xChkTaisyo = 1	'処理対象
						end if
					else
						if left(xNyukin,7) >= left(xShukin,7) then
							xValue = left(xNyukin,7)
						else
							xValue = left(xShukin,7)
						end if
						if xValue <> agstrShimeYM then
							xChkTaisyo = 0	'入出ﾃﾞｰﾀの最古年月日が今回の締対象日でないため、処理対象外
						else
							xChkTaisyo = 1	'処理対象
						end if
					end if
				end if
			case else
				xChkTaisyo = 0	'前月ﾃﾞｰﾀがある場合ﾁｪｯｸ対象とする
			end select

			'前回締済みかﾁｪｯｸ
			xSql = "SELECT 締年月日 FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
			xSql = xSql & " AND LEFT(締年月日,7)='" & Format(dateadd("m", -1, agstrShimeYM),"yyyy/mm") & "'"
			select case cfGetSearchData(xSql, xValue, true)
			case SQL_DATA_NONE, SQL_NG
			case else
				xChkTaisyo = 1
			end select
			
			if xChkTaisyo = 0 then
				aplngZumi = aplngZumi + 1
				xShime="前無"
				xCheck=2
				xShimeMsg = ""			
			else
				'xBgColor = "white"
				xBgColor = GF_TABLE_FIELD
				xFrColor = "black"
				xShime = ""
				xCheck=0
				aplngIdx2 = aplngIdx2 + 1
				if xChexk2<>"" then
					'処理ﾒｯｾｰｼﾞ取得
					xValue = ""
					xSql = "SELECT 処理ﾒｯｾｰｼﾞ FROM WF_小口現金締管理 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
					xSql = xSql & " AND LEFT(締年月日,7)='" & agstrShimeYM & "'"
					call cfGetSearchData(xSql, xValue, true)
					xShimeMsg = xValue
				else
					xShimeMsg = ""
				end if
			end if
		end if

	else	'締解除処理時
		if apstrTaisyoData(2,xRow)<>"" then
		'締済みﾁｪｯｸ
			'次月以降の締済みﾁｪｯｸ
			xValue = ""
			xSql = "SELECT 締年月日 FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
			xSql = xSql & " AND LEFT(締年月日,7)>='" & Format(dateadd("m", 1, agstrShimeYM),"yyyy/mm") & "'"
			call cfGetSearchData(xSql, xValue, true)
			if xValue="" then	
				'締済みﾁｪｯｸ
				aplngIdx2 = aplngIdx2 + 1
				xShime="締済"
				xCheck=0
				'xBgColor = "white"
				xBgColor = GF_TABLE_FIELD
				xFrColor = "black"
				'処理ﾒｯｾｰｼﾞ取得
				xValue = ""
				if xChexk2<>"" then
					xSql = "SELECT 処理ﾒｯｾｰｼﾞ FROM WF_小口現金締管理 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
					xSql = xSql & " AND LEFT(締年月日,7)='" & agstrShimeYM & "'"
					call cfGetSearchData(xSql, xValue, true)				
				end if
				xShimeMsg = xValue		
			else
				xShime = ""
				xCheck=1
				xShimeMsg = "翌月以降の締データが存在します。"
			end if

		else
			xShime = ""
			xCheck=1
			if xChexk2<>"" then
				'処理ﾒｯｾｰｼﾞ取得
				xValue = ""
				xSql = "SELECT 処理ﾒｯｾｰｼﾞ FROM WF_小口現金締管理 WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & apstrTaisyoData(0,xRow)
				xSql = xSql & " AND LEFT(締年月日,7)='" & agstrShimeYM & "'"
				call cfGetSearchData(xSql, xValue, true)				
				xShimeMsg = xValue
			else
				xShimeMsg = "締処理は行われていません。"
			end if
		end if
	end if
%>
		<tr height="20px" bgcolor="<%=xBgColor%>">
			<td noWrap ALIGN="center">
			<%if xCheck=0 then%>
				<INPUT type="checkbox" name="chkSentaku<%=aplngIdx2%>" value="<%=cfSetSpace(apstrTaisyoData(0,xRow))%>" 
						onclick="if (this.checked){frmIchiran.hidSentaku[<%=xRow%>].value='<%=cfSetSpace(apstrTaisyoData(0,xRow))%>'}else{frmIchiran.hidSentaku[<%=xRow%>].value=''}">
			<%end if%>
			<INPUT type="hidden" name="hidSentaku" value="">
			</td>
			<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%=cfSetSpace(apstrTaisyoData(1,xRow))%></font></td>
			<td noWrap ALIGN="center"><font color="<%=xFrColor%>"><%=cfSetSpace(xShime)%></font></td>
			<td noWrap ALIGN="left"><font color="<%=xFrColor%>"><%=cfSetSpace(xShimeMsg)%></font></td>
		</tr>
<%	
	next	
%>
	</table>
		<input type="hidden" name="hidFcKigyo" value="<%=aglngKigyoCd%>">
		<input type="hidden" name="Shime_Year" value="<%=Request("Taisho_Year")%>">
		<input type="hidden" name="Shime_Month" value="<%=Request("Taisho_Month")%>">
		<input type="hidden" name="hidShimeDD" value="<%=Request("hidShimeDD")%>">
		<input type="hidden" name="hidShimeYM" value="<%=agstrShimeYM%>">
		<input type="hidden" name="hidShimePatern" value="<%=Request("hidShimePatern")%>">
		<input type="hidden" name="hidCommandPhase" value="EXECUTE">
		<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
		<input type="hidden" name="hidRecCnt" value="<%=aplngIdx2%>">
		<input type="hidden" name="hidZumiCnt" value="<%=aplngZumi%>">
		<input type="hidden" name="rdoShime" value="<%=Request("rdoShime")%>">
		<input type="hidden" name="hidAllCnt" value="<%=apintTaisyoCnt%>">
		<input type="hidden" name="hidSyoriFlg">
</form>
	
</body>
</script>
</html>

<%
end sub
%>

<%
function afFirstCheck() 
'************************************************************************
'*  関数名　　: afFirstCheck 
'*  版数　　　: 001
'*  機能概要　: 締処理が可能か判断
'*  引数　　　: 
'*  戻り値　　: エラーコード
'*  備考　　　:
'*  更新履歴　: 2008/03/14 Ver 001 版数を001とする  by 姫原
'*  　　　　　: 2008/11/13 Ver 002 　　　　　　　　 by 土井
'************************************************************************
Dim xExistFlg

	afFirstCheck = false
	xExistFlg = 0
	
		'小口現金基本マスタ存在チェック
		agstrSql = " SELECT 月度ﾌﾗｸﾞ FROM M_小口現金基本 WHERE 企業CD = " & aglngKigyoCd
		select case cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,true)
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afFirstCheck(meisai.asp):" & err.Description, "Error","gff140")
			call asErrorHTML(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			call asErrorHTML(1)
			exit function
		case else
			agstrGetudoFlg = agstrTblData(0,0)
		end select

		'小口現金締F存在チェック
		agstrSql = " SELECT 締年月日 FROM F_小口現金締F WHERE 企業CD = " & aglngKigyoCd
		select case cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,true)
		case SQL_NG
			call csOutputLogTxt(err.number, "afFirstCheck(meisai.asp):" & err.Description, "Error","gff140")
			call asErrorHTML(99)
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			'call asErrorHTML(2)
			xExistFlg = 1
		end select

		if xExistFlg = 1 then
			'入金F存在チェック
			agstrSql = " SELECT 年月日 FROM F_小口現金入金F WHERE 企業CD = " & aglngKigyoCd
			select case cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,true)
			case SQL_NG
			'エラー
				call csOutputLogTxt(err.number, "afFirstCheck(meisai.asp):" & err.Description, "Error","gff140")
				call asErrorHTML(99)
				exit function
			case SQL_DATA_NONE
			'検索データ無し
				xExistFlg = 2
			case else
				xExistFlg = 0
			end select

			if xExistFlg = 2 then
				'出金F存在チェック
				agstrSql = " SELECT 年月日 FROM F_小口現金出金F WHERE 企業CD = " & aglngKigyoCd
				select case cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,true)
				case SQL_NG
				'エラー
					call csOutputLogTxt(err.number, "afFirstCheck(meisai.asp):" & err.Description, "Error","gff140")
					call asErrorHTML(99)
					exit function
				case SQL_DATA_NONE
				'検索データ無し
					xExistFlg = 3
				case else
					xExistFlg = 0 
				end select
			end if
		end if
		
		if xExistFlg <> 0 then
			call asErrorHTML(2)
			exit function
		end if
	
	afFirstCheck = true
	
end function
%>

<%
function afWKUpd() 
'************************************************************************
'*  関数名　　: afWKUpd 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙに登録
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2008/11/13 Ver 001 版数を001とする  by 土井
'************************************************************************
Dim xIdx
Dim xUpddate
Dim	xUpdCheck
Dim xLineCnt

	afWKUpd = false

	on error resume next

	xUpddate = Now
	xUpdCheck = Split(Request("hidSentaku"),",")

	xLineCnt=ubound(xUpdCheck)

	if Not cfConnectDatabase then exit function
	
	objConn.BeginTrans
	
	agstrSql = "UPDATE WF_小口現金締管理 SET 処理ｽﾃｰﾀｽ=0 WHERE 企業CD=" & aglngKigyoCd
	agstrSql = agstrSql & " AND 締年月日='" & agstrShimeYM & "/" & agstrShimeDD & "'"
	objConn.execute agstrSql
	if err<>0 then
		call csOutputLogTxt(err.number, "afWKUpd(meisai.asp):【SQL】(" & agstrSql & ") " &  err.Description, "Error","gff140")
		objConn.RollbackTrans
	end if
	
	for xIdx=0 to xLineCnt
		if Trim(xUpdCheck(xIdx))<>"" then
			agstrSql = "UPDATE WF_小口現金締管理 SET 処理ｽﾃｰﾀｽ=1 WHERE 企業CD=" & aglngKigyoCd
			'agstrSql = agstrSql & " AND 店舗CD=" & Trim(xUpdCheck(xIdx))
			agstrSql = agstrSql & " AND 店舗CD=" & cint(apstrTaisyoData(0,xIdx))
			agstrSql = agstrSql & " AND 締年月日='" & agstrShimeYM & "/" & agstrShimeDD & "'"
			objConn.execute agstrSql
			if err<>0 then
				call csOutputLogTxt(err.number, "afWKUpd(meisai.asp):【SQL】(" & agstrSql & ") " &  err.Description, "Error","gff140")
				objConn.RollbackTrans
			end if
		end if
	next 

	objConn.CommitTrans
	
	afWKUpd = true
	
end function
%>

<%
Sub asExecute_Run()
'************************************************************************
'*  関数名　　: Sub asExecute_Run() 
'*  版数　　　: 001
'*  機能概要　: 小口現金締処理実行Exe起動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/14 Ver 001 版数を001とする  by 姫原
'*          　: 2008/11/13 Ver 002                  by 土井
'************************************************************************

	Dim apstrCommand	'VBに渡す引数 [企業CD(8),締年月(7),締年月前月(7),締日(2),ﾕｰｻﾞｰ(8),締ﾌﾗｸﾞ(1)]
	Dim xEXE
	Dim xDate
	Dim xMsg
	
	'「処理結果」にステータスをセットする
	agstrStatus = left(agstrShimeYM,4) & "年" & right(agstrShimeYM,2) & "月度締処理中..."
	
	apstrCommand = apstrCommand & cstr(right("0000000000000000000" & agstrSessionID,20))	'ｾｯｼｮﾝID
	apstrCommand = apstrCommand & RIGHT("00000000" & cstr(aglngKigyoCd),8)  
	apstrCommand = apstrCommand & agstrDateTime
	if cint(agstrGetudoFlg) = 0 and Request("hidShimeDD")<>99 then
		agstrShimeYM = Format(dateadd("m",-1,agstrShimeYM),"yyyy/mm")
	end if
	apstrCommand = apstrCommand & cstr(agstrShimeYM)
	if Request("hidShimeDD")=99 then
		agstrShimeDD = 99
	end if
	apstrCommand = apstrCommand & cstr(agstrShimeDD)
	apstrCommand = apstrCommand & RIGHT("        " & cstr(agstrUserId),8)
	apstrCommand = apstrCommand & cint(agstrShimeFlg)
	apstrCommand = apstrCommand & ASPIT_TYPE
	
	xEXE = "GFP170.exe " & apstrCommand
	xMsg = "小口現金締処理中。しばらくお待ちください。"
	
	strMessage = apstrCommand
	
%>	
<script language="JavaScript">
<!--

	csOpenStatusWin('<%=agstrSessionID%>','<%=agstrDateTime%>',10,'<%=xEXE%>','<% = GF_STYLESHEET %>','<% =xMsg %>');
	
 -->
</script>
<%
end sub
%>

<%
'************************************************************************
'*  関数名　　: csExecute(xFlg)
'*  機能概要　: バッチ終了後の処理
'*  引数　　　: xFlg 999:異常終了
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/03/14 Rev 8.3.14 新規作成  by 姫原
'*            : 2008/11/13                      by 土井
'************************************************************************
%>
<script language="JavaScript">
function csExecute(xFlg){

	switch (xFlg)
	{
		case 100:
			document.frmIchiran.hidSyoriFlg.value="1";
			break;
		case 999:	//データベースエラー
			document.frmIchiran.hidSyoriFlg.value="999";
	}
		document.frmIchiran.submit();
}
</script>

<%
Sub asErrorHTML(apintMsgCD)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintMsgCD :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/13 Ver 001 版数を001とする  by 土井
'************************************************************************
	Dim apstrMsg  '表示メッセージ

	select case apintMsgCD
	case 1
		apstrMsg = "小口現金基本マスタに登録がありません。"
	case 2
		apstrMsg = "対象データがありませんでした。"
	case 3
		apstrMsg = "締対象データがありませんでした。"
	case 4
		apstrMsg = "締処理に失敗しました。"
	case 5
		apstrMsg = "締解除処理に失敗しました。。"
	case EXC_ERR					'実行ｴﾗｰ
		apstrMsg = "締処理中にエラーが発生しました。管理者にご連絡ください。"
	case else
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

	'HTML作成
%>
	<body onload="afCommandRedrawNone();">
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub
%>

<%
Sub asDispMsg(apintMsgCD)
'************************************************************************
'*  関数名　　: asDispMsg() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成(全画面)
'*  引数　　　: apintMsgCD :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/14 Ver 001 版数を001とする  by 姫原
'************************************************************************
	Dim apstrMsg  '表示メッセージ
	Dim DispYY
	Dim DispMM
	
	if trim(agstrShimeYM) <> "" then
		DispYY = left(trim(agstrShimeYM),4)
		DispMM = right(trim(agstrShimeYM),2)
	end if
		
	select case apintMsgCD
	case 1
		apstrMsg = "締年月日取得に失敗しました。"
	case 2
		apstrMsg = "締処理は実行済です。"
	case EXC_ERR					'実行ｴﾗｰ
		apstrMsg = "締処理中にエラーが発生しました。管理者にご連絡ください。"
	end select
	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asErr_HTML()
	{
		parent.location.href="data_none.asp?xMsg=<%=apstrMsg%>";
	}
	-->
	</script>
	<body onload="asErr_HTML();">
	</body>
	</html>
<%
end sub
%>

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//実行ﾎﾞﾀﾝ押下時のコマンド画面再表示
function afCommandRedraw()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=<%=agstrCommandPhase%>&hidShimeBYM=<%=agstrShimeBYM%>&hidShimeYM=<%=agstrShimeYM%>&hidShimeDD=<%=agstrShimeDD%>&hidGetudoFlg=<%=agstrGetudoFlg%>";

}
-->
</script>