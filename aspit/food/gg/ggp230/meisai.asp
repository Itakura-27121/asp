<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 在庫締の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/21 Ver 001 版数を001とする  by にしむら
'************************************************************************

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
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">

</head>
<%
	'■変数■
	Dim aglngKigyoCd				'引継企業CD
	Dim agstrUserId					'引継ﾕｰｻﾞID
	Dim agstrCommandPhase			'引継ﾌｪｲｽﾞ
	Dim agstrShimeYM				'締年月
	Dim agstrShimeDD				'締日(決算日)
	Dim agstrGetudoFlg				'月度ﾌﾗｸﾞ
	Dim agstrStartDate				'開始日
	Dim agstrEndDate				'終了日
	Dim agstrSysDate				'system
	
	Dim agstrTblData()				'検索結果データ
	Dim aglngTotalData				'検索データ総数
	Dim agblnResultFlg				'検索結果フラグ
	Dim agstrSql					'SQL
	Dim agstrBiko					'備考
	Dim agstrTableColor				'色
	Dim agstrFieldColor				'色
	Dim agstrTitleColor				'色
	Dim agstrForeColor				'色
	
	'■定数■
	Const EXC_ERR = 1				'実行ｴﾗｰ
	Const EXC_ANOTHER = 2			'他ﾕｰｻﾞｰが実行中
	Const EXC_ON = 3				'在庫締処理中
	Const EXC_OFF = 4				'在庫締処理中でない
	Const EXC_CHECK = 5				'在庫ﾃﾞｰﾀがない
	Const CNTRL_NON = 6				'在庫ﾌｧｲﾙ・在庫ｺﾝﾄﾛｰﾙﾏｽﾀ無し
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")			'引継企業CD
	agstrUserId = Session("LogonID")
	
	'/-----締年月取得-----/
	if Request("hidShimeYM") <> empty or Request("hidShimeYM") <> "" then		'実行ﾎﾞﾀﾝｸﾘｯｸ時
		agstrShimeYM = Request("hidShimeYM")
		agstrShimeDD = Request("hidShimeDD")
		agstrGetudoFlg = Request("hidGetudoFlg")
		agstrStartDate = Request("hidStartDate")
	else

		agstrShimeYM = afgetSimeYm
		if agstrShimeYM = "" then 
			exit sub
		end if 
		
		'★未来日付チェック★
		'在庫締年月終了日>=ｼｽﾃﾑ日付の時
		if agstrEndDate >= agstrSysDate then 
			agstrCommandPhase = "3"				'在庫締不可
		end if
	end if 
	
	'背景色設定
	agstrTableColor = BUYING_TABLE_BORDERCOLOR
	agstrTitleColor = BUYING_TABLE_TITLE
	if agstrCommandPhase = "3" then				'在庫締不可
		agstrForeColor = "white"
		agstrFieldColor = "DarkGray"
	else
		agstrForeColor = "black"
		agstrFieldColor = BUYING_TABLE_FIELD
	end if
	
	'★在庫締処理中かﾁｪｯｸ・備考取得★
	select case afChk_ShimeShoriOn
	case EXC_ERR								'実行時ｴﾗｰ
		call asErrorHTML_All(EXC_ERR)
		exit sub
	case EXC_ANOTHER							'他ﾕｰｻﾞｰが実行中
		call asErrorHTML_All(EXC_ANOTHER)
	case EXC_ON 								'在庫締処理中
		'/-----在庫締処理表示-----/
		agstrCommandPhase = "2"					'在庫締処理中				
		%>
		<META HTTP-EQUIV=Refresh CONTENT="10;URL=meisai.asp
						?hidCommandPhase=<%=agstrCommandPhase%>
						&hidShimeYM=<%=agstrShimeYM%>
						&hidShimeDD=<%=agstrShimeDD%>
						&hidGetudoFlg=<%=agstrGetudoFlg%>">
		<center>
		<body onload="afCommandRedraw();">
		<table width="100%" height="100%" border="0" align="center" valign="center">
		<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidCommandPhase" value="<%=agstrCommandPhase%>">
			<input type="hidden" name="hidShimeYM" value="<%=agstrShimeYM%>">
			<input type="hidden" name="hidShimeDD" value="<%=agstrShimeDD%>">
			<input type="hidden" name="hidGetudoFlg" value="<%=agstrGetudoFlg%>">
		</form>
		<tr><td>

			<table width=100% height=100%>
			<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai"></form>
			<tr><td align="center" valign="center">
				<table>
				<tr><td width="500px" height="20px" align="center" noWrap >１０秒おきに自動的に更新されます。</td></tr>
				<tr><td>
					<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = agstrTableColor %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
					<tr><td noWrap width=70px height="20px" bgcolor="<% = agstrTitleColor %>">
							<font color="white">締年月</font></td>
						<td noWrap width="430px" height="20px" bgcolor=<% = agstrFieldColor %>>
							<font color="<%=agstrForeColor%>"><%=year(agstrShimeYM & "/01") & "年" & month(agstrShimeYM & "/01") & "月度" %></font></td></tr>
					<tr><td noWrap width=70px height="20px" bgcolor="<% = agstrTitleColor %>">
							<font color="white">締日</font></td>
						<td noWrap width="430px" height="20px" bgcolor=<% = agstrFieldColor %>>
							<% if agstrShimeDD = 99 then %>
								<font color="<%=agstrForeColor%>">月末</font></td></tr>
							<% else %>
								<font color="<%=agstrForeColor%>"><%=agstrShimeDD & "日" %></font></td></tr>
							<% end if %>
					<tr><td noWrap width=70px height="20px" bgcolor="<% = agstrTitleColor %>">
							<font color="white">処理状況</font></td>
						<td noWrap width="430px" height="20px" bgcolor=<% = agstrFieldColor %>>
							<font color="#FD8679"><marquee><%=year(agstrShimeYM) & "年" & month(agstrShimeYM) & "月度処理中・・・"%></marquee></font></td></tr>
					</table>
				</td><tr></table>
			</td></tr>
			</table>
			
		</center>
		</body>
		</html>
	<%			
	case EXC_OFF									'在庫締処理中でない
		'■□実行ﾎﾞﾀﾝｸﾘｯｸ時□■
		if Request("hidCommandPhase") = "EXECUTE" then
			
			'★G_在庫F・M_在庫ｺﾝﾄﾛｰﾙ存在チェック★
			if not afChk_Kigyo then 
				call asErrorHTML_All(EXC_CHECK)
				exit sub
			end if 
			
			'/-----VB起動-----/
			call asExecute_Run
			
			'/-----在庫締処理表示-----/
			agstrCommandPhase = "2"					'在庫締処理中				
			%>
			<META HTTP-EQUIV=Refresh CONTENT="10;URL=meisai.asp
							?hidCommandPhase=<%=agstrCommandPhase%>
							&hidShimeYM=<%=agstrShimeYM%>
							&hidShimeDD=<%=agstrShimeDD%>
							&hidGetudoFlg=<%=agstrGetudoFlg%>">
			<center>
			<body onload="afCommandRedraw();">
			<table width="100%" height="100%" border="0" align="center" valign="center">
			<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidCommandPhase" value="<%=agstrCommandPhase%>">
				<input type="hidden" name="hidShimeYM" value="<%=agstrShimeYM%>">
				<input type="hidden" name="hidShimeDD" value="<%=agstrShimeDD%>">
				<input type="hidden" name="hidGetudoFlg" value="<%=agstrGetudoFlg%>">
			</form>
				
			<tr><td>
				<table width=100% height=100%>
				<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai"></form>
				<tr><td align="center" valign="center">
					<table>
					<tr><td width="500px" height="20px" align="center" noWrap >１０秒おきに自動的に更新されます。</td></tr>
					<tr><td>
						<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = agstrTableColor %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
						<tr><td noWrap width=70px height="20px" bgcolor="<% = agstrTitleColor %>">
								<font color="white">締年月</font></td>
							<td noWrap width="430px" height="20px" bgcolor=<% = agstrFieldColor %>>
								<font color="<%=agstrForeColor%>"><%=year(agstrShimeYM & "/01") & "年" & month(agstrShimeYM & "/01") & "月度" %></font></td></tr>
						<tr><td noWrap width=70px height="20px" bgcolor="<% = agstrTitleColor %>">
								<font color="white">締日</font></td>
							<td noWrap width="430px" height="20px" bgcolor=<% = agstrFieldColor %>>
								<% if agstrShimeDD = 99 then %>
									<font color="<%=agstrForeColor%>">月末</font></td></tr>
								<% else %>
									<font color="<%=agstrForeColor%>"><%=agstrShimeDD & "日" %></font></td></tr>
								<% end if %>
						<tr><td noWrap width=70px height="20px" bgcolor="<% = agstrTitleColor %>">
								<font color="white">処理状況</font></td>
							<td noWrap width="430px" height="20px" bgcolor=<% = agstrFieldColor %>>
								<font color="#FD8679"><marquee><%=year(agstrShimeYM) & "年" & month(agstrShimeYM) & "月度処理中・・・"%></marquee></font></td></tr>
						</table>
					</td><tr></table>
				</td></tr>
				</table>
			</tr></td>
			</table>		
				
			</center>
			</body>
			</html>
		<%				
		else
			if Request("hidCommandPhase") = "2" then			
				agstrCommandPhase = "1"							'実行後表示
				
			else
				if agstrCommandPhase = "3" then					'締処理不可
				else
					agstrCommandPhase = ""						'Default
				end if
			end if
			'/-----下画面に在庫処理情報を表示-----/
							
			%>
			<body onload="afCommandRedraw();">
			<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidCommandPhase" value="<%=agstrCommandPhase%>">
				<input type="hidden" name="hidShimeYM" value="<%=agstrShimeYM%>">
				<input type="hidden" name="hidShimeDD" value="<%=agstrShimeDD%>">
				<input type="hidden" name="hidGetudoFlg" value="<%=agstrGetudoFlg%>">
			</form>
			<table width=100% height=100%>
			<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai"></form>
			<tr><td align="center" valign="center">
				<table>
					<tr><td width="500px" height="20px" align="center" noWrap>&nbsp;</td></tr>
					<tr><td>
						<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = agstrTableColor %>" bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>">
						<tr><td noWrap width=70px height="20px" bgcolor="<% = agstrTitleColor %>">
								<font color="white">締年月</font></td>
							<td noWrap width="430px" height="20px" bgcolor=<% = agstrFieldColor %>>
								<font color="<%=agstrForeColor%>"><%=year(agstrShimeYM & "/01") & "年" & month(agstrShimeYM & "/01") & "月度" %></font></td></tr>
						<tr><td noWrap width=70px height="20px" bgcolor="<% = agstrTitleColor %>">
								<font color="white">締日</font></td>
							<td noWrap width="430px" height="20px" bgcolor=<% = agstrFieldColor %>>
								<% if agstrShimeDD = 99 then %>
									<font color="<%=agstrForeColor%>">月末</font></td></tr>
								<% else %>
									<font color="<%=agstrForeColor%>"><%=agstrShimeDD & "日" %></font></td></tr>
								<% end if %>
						<tr><td noWrap width="70px" height="20px" bgcolor="<% = agstrTitleColor %>">
								<font color="white">前回結果</font></td>
							<td noWrap width="430px" height="20px" bgcolor=<% = agstrFieldColor %>>
								<font color="<%=agstrForeColor%>"><%=agstrBiko %>&nbsp;</font></td></tr>
						</table>
					</td><tr></table>
			</td></tr>
			</table>

			</body>
			</html>
		<%
		end if
		 
	end select
	
end sub
%>

<%
function afChk_ShimeShoriOn()
'************************************************************************
'*  関数名　　: afChk_ShimeShoriOn 
'*  版数　　　: 001
'*  機能概要　: 在庫処理中かどうかチェックする。備考を取得する。
'*  引数　　　: 
'*  戻り値　　: True:在庫処理中,Fasel:在庫処理中でない
'*  備考　　　:
'*  更新履歴　: 2002/02/20 Ver 001 版数を001とする  by にしむら
'************************************************************************
On Error Resume Next
	
	agstrBiko = ""
	'/在庫締管理Fを取得/
	agstrSql = "SELECT ﾕｰｻﾞID,処理ｽﾃｰﾀｽ,処理ﾒｯｾｰｼﾞ FROM G_在庫締管理F WHERE 企業CD = " & aglngKigyoCd
	agstrSql = agstrSql & " AND 締年月 = '" & agstrShimeYM & "'"
	agblnResultFlg = cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,True)
		
	select case agblnResultFlg
	case SQL_SUCCESS
		if agstrTblData(1,0) = "1" then
			if agstrTblData(0,0) <> agstrUserId then
				afChk_ShimeShoriOn = EXC_ANOTHER	'他ﾕｰｻﾞｰが実行中
			else
				afChk_ShimeShoriOn = EXC_ON			'同ﾕｰｻﾞｰが実行中
			end if
		else
			afChk_ShimeShoriOn = EXC_OFF			'在庫処理中でない
		end if 
		agstrBiko = agstrTblData(2,0)				'備考
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		afChk_ShimeShoriOn = EXC_OFF				'在庫処理中でない
	case SQL_NG
		'Dbエラー時処理
		afChk_ShimeShoriOn = EXC_ERR		
		call csOutputLogTxt(err.number, "afChk_ShimeShoriOn(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","ggp230")		
		
	end select
	
end function
%>

<%
function afChk_Kigyo()
'************************************************************************
'*  関数名　　: afChk_Kigyo 
'*  版数　　　: 001
'*  機能概要　: G_在庫F・M_在庫ｺﾝﾄﾛｰﾙ存在ﾁｪｯｸ
'*  引数　　　: 
'*  戻り値　　: True:締めﾃﾞｰﾀあり,Fasel:締めﾃﾞｰﾀ無し
'*  備考　　　:
'*  更新履歴　: 2002/03/01 Ver 001 版数を001とする  by にしむら
'************************************************************************
On Error Resume Next
	
	afChk_Kigyo = false
	
	'/G_在庫Fを取得/
	agstrSql = "SELECT COUNT(*) FROM G_在庫F WHERE 企業CD = " & aglngKigyoCd
	agstrSql = agstrSql & " AND 年月 = '" & agstrShimeYM & "'"
	agblnResultFlg = cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,True)
		
	select case agblnResultFlg
	case SQL_SUCCESS
		'G_在庫Fに存在する時→在庫処理実行
		if agstrTblData(0,0) > 0 then
			afChk_Kigyo = true
			exit function
		end if 
		'G_在庫Fに存在しない時
        '--------------------------------------------
        'M_在庫ｺﾝﾄﾛｰﾙを取得
        '--------------------------------------------
		agstrSql = "SELECT COUNT(*) FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aglngKigyoCd
		agblnResultFlg = cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,True)
			
		select case agblnResultFlg
		case SQL_SUCCESS
			'M_在庫ｺﾝﾄﾛｰﾙに存在する時→在庫締管理F・M_在庫ｺﾝﾄﾛｰﾙのみ更新
			if agstrTblData(0,0) > 0 then
			'M_在庫ｺﾝﾄﾛｰﾙに存在しない時→処理無し	
			else
				exit function
			end if 
		
		case SQL_NG
			'Dbエラー時処理
			afChk_ShimeShoriOn = EXC_ERR		
			call csOutputLogTxt(err.number, "afChk_Kigyo(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","ggp230")	
		end select
		
	case SQL_NG
		'Dbエラー時処理
		afChk_ShimeShoriOn = EXC_ERR			
	end select
	
	afChk_Kigyo = true
	
end function
%>

<%
function afgetSimeYm()
'************************************************************************
'*  関数名　　: afgetSimeYm 
'*  版数　　　: 001
'*  機能概要　: 締年月を取得
'*  引数　　　: 無し
'*  戻り値　　: 締年月
'*  備考　　　:
'*  更新履歴　: 2002/02/20 Ver 001 版数を001とする  by にしむら
'************************************************************************
Dim apstrYm
Dim apstrMm
Dim apstrDd
Dim apstrKessanD				'決算日
Dim apstrKessanM				'決算月
Dim apintNendoFlg
Dim apintGetudoFlg
Dim apstrGetudo
Dim apintGetudoGet
Dim apstrSysDate

On Error Resume Next

	afgetSimeYm = ""	
	
	'/M_企業(決算日)・月度ﾌﾗｸﾞを取得/
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	agstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	agblnResultFlg = cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,True)
			
	Select Case agblnResultFlg
	case SQL_NG
		'Dbエラー時処理
		call asErrorHTML_All(EXC_ERR)
		call csOutputLogTxt(err.number, "afgetSimeYm(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","ggp230")
		exit function
	case SQL_DATA_NONE
		'データ無し時処理
		call asErrorHTML_All(KIGYOM_NON)
		exit function
	case SQL_SUCCESS
		'決算日を求める
		apstrKessanD = right("00" & agstrTblData(1,0),2)	'決算日
		apstrKessanM = right("00" & agstrTblData(0,0),2)	'決算月
		apintNendoFlg = agstrTblData(2,0)					'年度ﾌﾗｸﾞ
		apintGetudoFlg = agstrTblData(3,0)					'月度ﾌﾗｸﾞ
	end select
	agstrShimeDD = apstrKessanD								'決算日		
	agstrGetudoFlg = apintGetudoFlg							'月度ﾌﾗｸﾞ	
	
	apintGetudoGet = 0
	'/M_在庫ｺﾝﾄﾛｰﾙを取得/
	agstrSql = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aglngKigyoCd
	agblnResultFlg = cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,True)
		
	select case agblnResultFlg
	case SQL_SUCCESS
		'Not Nullの時
		if not (isNull(agstrTblData(0,0)) or agstrTblData(0,0)="") then
			'------------------------------------------
			'M_在庫ｺﾝﾄﾛｰﾙがある時
			'締年月 = 締年月(M_在庫ｺﾝﾄﾛｰﾙ)＋1ヶ月
			'------------------------------------------
			apstrYm = agstrTblData(0,0)
			if datepart("m",dateadd("m",1,apstrYm)) < 10 then
				apstrMm = "0" + cstr(datepart("m",dateadd("m",1,apstrYm)))
			else
				apstrMm = cstr(datepart("m",dateadd("m",1,apstrYm)))
			end if
			apstrYm = cstr(datepart("yyyy",dateadd("m",1,apstrYm))) + "/" + apstrMm
			apintGetudoGet = 1
		end if 
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
	case SQL_NG
		'Dbエラー時処理
		call asErrorHTML_All(EXC_ERR)
		exit function
	end select
	
	'M_在庫ｺﾝﾄﾛｰﾙに締年月が登録されていない時
	if apintGetudoGet = 0 then
		'/G_在庫Fを取得/
		agstrSql = "SELECT MIN(年月) AS 最古年月 FROM G_在庫F WHERE 企業CD = " & aglngKigyoCd
		agstrSql = agstrSql & " GROUP BY 企業CD,年月"
		agblnResultFlg = cfMkArraySearchData(agstrSql,aglngTotalData,agstrTblData,True)
			
		select case agblnResultFlg
		case SQL_SUCCESS
			'------------------------------------------
			'G_在庫Fがある時
			'締年月 = MIN(年月(G_在庫F))
			'------------------------------------------
			apstrYm = agstrTblData(0,0)
			
		case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			'------------------------------------------
			'G_在庫Fが無い時
			'締年月 = system年から算出した年度-1ヶ月度
			'------------------------------------------
			'system - 1ヶ月
			if datepart("m",dateadd("m",-1,agstrSysDate)) < 10 then
				apstrMm = "0" + cstr(datepart("m",dateadd("m",-1,agstrSysDate)))
			else
				apstrMm = cstr(datepart("m",dateadd("m",-1,agstrSysDate)))
			end if
			if datepart("d",dateadd("m",-1,agstrSysDate)) < 10 then
				apstrDd = "0" + cstr(datepart("d",dateadd("m",-1,agstrSysDate)))
			else
				apstrDd = cstr(datepart("d",dateadd("m",-1,agstrSysDate)))
			end if
			apstrSysDate = datepart("yyyy",dateadd("m",-1,agstrSysDate)) & "/" & apstrMm & "/" & apstrDd
			
			call csGetGetudo(apstrSysDate,apstrKessanD,apintGetudoFlg,apstrYm)
				
		case SQL_NG
			'Dbエラー時処理
			call asErrorHTML_All(EXC_ERR)
			call csOutputLogTxt(err.number, "afgetSimeYm(meisai.asp):" & err.Description & "【SQL】" & agstrSql, "Error","ggp230")
			exit function
		end select
	end if 
	
	afgetSimeYm = apstrYm						'対象年月度
	
	'終了日を取得
	call csGetGetudoDate(apstrYm,apstrKessanD,apintGetudoFlg,agstrStartDate,agstrEndDate)
	
	'★G_在庫F・M_在庫ｺﾝﾄﾛｰﾙ存在チェック★
	if not afChk_Kigyo then 
		call asErrorHTML_All(CNTRL_NON)
		exit function
	end if 

end function
%>

<%
Sub asExecute_Run()
'************************************************************************
'*  関数名　　: Sub asExecute_Run() 
'*  版数　　　: 001
'*  機能概要　: 在庫締処理実行Exe起動
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/25 Ver 001 版数を001とする  by にしむら
'************************************************************************
	Dim wshShell		'オブジェクト
	Dim apstrCommand	'VBに渡す引数 [企業CD(8),締年月(7),締日(2),月度ﾌﾗｸﾞ(1),ﾕｰｻﾞｰ(8)]

	apstrCommand = RIGHT("00000000" & cstr(aglngKigyoCd),8)  
	apstrCommand = apstrCommand & cstr(agstrShimeYM)
	apstrCommand = apstrCommand & cstr(agstrShimeDD)
	apstrCommand = apstrCommand & cstr(agstrGetudoFlg)
	apstrCommand = apstrCommand & RIGHT("        " & cstr(agstrUserId),8)
	
	Set wshShell = Server.CreateObject("WScript.Shell")
	
'	wshShell.Run "E:\TOHO\TohoVb\Food\exe\ggp230.exe " & apstrCommand & ASPIT_TYPE	'ﾛｰｶﾙで実行
	wshShell.Run SERVER_EXEPATH & "ggp230.exe " & apstrCommand & ASPIT_TYPE			'TohoDb

	Set wshShell=Nothing

end sub
%>

<%
Sub asErrorHTML_All(apintError)
'************************************************************************
'*  関数名　　: asErrorHTML_All() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成(全画面)
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/20 Ver 001 版数を001とする  by にしむら
'************************************************************************
	Dim apstrMsg  'エラーメッセージ

	select case apintError
	case EXC_ERR					'実行ｴﾗｰ
		apstrMsg ="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	case EXC_ANOTHER				'他ﾕｰｻﾞｰが実行中
		apstrMsg = "他のユーザーにより在庫締処理が実行されています"
	case EXC_CHECK
		apstrMsg = "締対象のデータが存在しません"
	case CNTRL_NON
		apstrMsg = "在庫基本マスタに必要なデータがありませんでした"
	case else
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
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
	parent.fraCommand.location.href="command.asp?hidCommandPhase=<%=agstrCommandPhase%>&hidShimeYM=<%=agstrShimeYM%>&hidShimeDD=<%=agstrShimeDD%>&hidGetudoFlg=<%=agstrGetudoFlg%>";
}
-->
</script>