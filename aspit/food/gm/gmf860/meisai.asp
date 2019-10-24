<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細登録画面を作成
'*  備考　　　　　:
'*  更新履歴		 : 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
	</head>

	<script Language="JavaScript">
	<!--
	//ブラウザの戻るﾎﾞﾀﾝの無効化
	history.forward(); 

	//検索実行後のコマンド画面の変更処理(検索データ有り)
	function CommandRedrawOK()
	{
		parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	}
	//検索実行後のコマンド画面の変更処理(検索データ無し)
	function CommandRedrawNone()
	{
		parent.fraCommand.location.href="command.asp";
	}

	//-->
	</script>
<%

	Dim agstrSQL
	Dim agintError
	Dim agstrData()			'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード
	Dim agstrUserId			'ﾕｰｻﾞID
	Dim agintTenpoCD		'店舗CD
	Dim agintGyosyaCD		'仕入先CD
	Dim agintMeisaiCnt		'明細件数
	Dim agstrMeisaiData()	'明細データ格納配列
	
	'メイン
	call asMain
	
sub asMain()
'************************************************************************
'*  関数名　　: asMain
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
	Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")			'企業コード
	agstrUserId = Session("LogonID")			'ﾕｰｻﾞID
	agintTenpoCD = request("selTenpoList")		'店舗CD
	agintGyosyaCD = request("selGyosyaList")	'仕入先CD
	agintMeisaiCnt = request("hidCnt")			'明細件数
	apintPhase = Request("hidPhase")			'フェイズ設定

	select Case apintPhase
	Case 0
	'明細表示
		if afGetMeisai() = false then 
			call asDisplayMsg(agintError)
			exit sub
		end if
		
		call asMeisaiHTML
	Case 1
	'更新
		call asGetData
		if afSetData() = false then
			call asDisplayMsg(agintError)
			exit sub
		end if
		call asDisplayMsg(1)
	End select
	
End sub

sub asGetData()
'************************************************************************
'*  関数名　　: afGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintidx
	
	redim agstrMeisaiData(3,agintMeisaiCnt)
	
	for apintidx = 0 to agintMeisaiCnt
		agstrMeisaiData(0,apintidx) = request("hidFlg" & apintidx & "")			'業店判断ﾌﾗｸﾞ
		agstrMeisaiData(1,apintidx) = request("hidHaccyuCD" & apintidx & "")	'発注分類CD
		agstrMeisaiData(2,apintidx) = request("check" & apintidx & "")			'設定有無
		if cint(request("rdoKiteichi")) = cint(apintidx) then '規定値
			agstrMeisaiData(3,apintidx) = 1
		else
			agstrMeisaiData(3,apintidx) = 0	
		end if
	next
	
end sub

function afSetData()
'************************************************************************
'*  関数名　　: afSetData
'*  版数　　　: 001
'*  機能概要　: データ削除＆格納
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintidx
Dim apstrSYSdate

	afSetData = false
	
	apstrSYSdate = format(now,"yyyy/mm/dd")
	
	'DB接続
	call cfConnectDatabase
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans	
	
	'==============================削除==================================
	agstrSQL = "DELETE M_発注分類選択 WHERE 企業CD = " & aglngKigyoCd
	agstrSQL = agstrSQL & " and 店舗CD = " & agintTenpoCD
	agstrSQL = agstrSQL & " and 仕入先CD = " & agintGyosyaCD
		
	if cfExecSql(agstrSQL) = false then
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call cfCloseDatabase 
		agintError = 99
		exit function
	end if	
	'===============================END==================================
	
	'===============================更新==================================
	for apintidx = 0 to ubound(agstrMeisaiData,2)
		if agstrMeisaiData(2,apintidx) = "on" then
			
			'agstrMeisaiData(2,apintidx) = 1

			agstrSQL = "INSERT INTO M_発注分類選択 (企業CD,店舗CD,仕入先CD"
			agstrSQL = agstrSQL & ",発注分類CD,業店判断ﾌﾗｸﾞ"
			agstrSQL = agstrSQL & ",規定値ﾌﾗｸﾞ"
			agstrSQL = agstrSQL & ",ﾕｰｻﾞID,更新日付) "
			agstrSQL = agstrSQL & " VALUES(" & aglngKigyoCd & "," & agintTenpoCD & "," & agintGyosyaCD 
			agstrSQL = agstrSQL & "," & agstrMeisaiData(1,apintidx) & "," & agstrMeisaiData(0,apintidx)
			agstrSQL = agstrSQL & "," & agstrMeisaiData(3,apintidx)
'2003/03/19 EDIT_S
'			agstrSQL = agstrSQL & ",'GMF860','" & apstrSYSdate & "')"
			agstrSQL = agstrSQL & ",' " & agstrUserId & "','" & cfSetDateTime() & "')"
'2003/03/19 EDIT_E
		
			if cfExecSql(agstrSQL) = false then
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				call cfCloseDatabase 
				agintError = 99
				exit function
			end if
		end if	
	next
	'===============================END==================================
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	'DB接続解除
	call cfCloseDatabase 
	
	afSetData = true
	
end function

function afGetMeisai()
'************************************************************************
'*  関数名　　: afGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
dim xTemp

	afGetMeisai = false
	
on error resume next
	
	agstrSQL = "select 0 as 業店判断ﾌﾗｸﾞ,M_業態発注分類.発注分類CD as 発注分類CD,M_業態発注分類.発注分類名称"
	agstrSQL = agstrSQL & ",CASE WHEN M_発注分類選択.発注分類CD IS NULL THEN 0 ELSE 1 END"
	agstrSQL = agstrSQL & ",CASE WHEN M_発注分類選択.規定値ﾌﾗｸﾞ IS NULL THEN 0 ELSE M_発注分類選択.規定値ﾌﾗｸﾞ END "
	agstrSQL = agstrSQL & "from M_業態発注分類 "
	agstrSQL = agstrSQL & "LEFT JOIN M_発注分類選択 ON "
	agstrSQL = agstrSQL & "M_業態発注分類.企業CD = M_発注分類選択.企業CD AND "
	agstrSQL = agstrSQL & "M_業態発注分類.発注分類CD = M_発注分類選択.発注分類CD AND "
	agstrSQL = agstrSQL & "M_発注分類選択.仕入先CD = " & agintGyosyaCD & " AND "
	agstrSQL = agstrSQL & "M_発注分類選択.業店判断ﾌﾗｸﾞ = 0 AND "
	agstrSQL = agstrSQL & "M_発注分類選択.店舗CD = " & agintTenpoCD & " "
	agstrSQL = agstrSQL & "INNER JOIN M_店舗 ON "
	agstrSQL = agstrSQL & "M_業態発注分類.企業CD = M_店舗.企業CD AND "
	agstrSQL = agstrSQL & "M_業態発注分類.業態CD = M_店舗.業態CD "
	agstrSQL = agstrSQL & "WHERE "
	agstrSQL = agstrSQL & "M_業態発注分類.企業CD = " & aglngKigyoCD & " AND "
	agstrSQL = agstrSQL & "M_店舗.店舗CD = " & agintTenpoCD 
	
	agstrSQL = agstrSQL & "UNION "
	
	agstrSQL = agstrSQL & "select 1 as 業店判断ﾌﾗｸﾞ,M_発注分類.発注分類CD as 発注分類CD,M_発注分類.発注分類名称"
	agstrSQL = agstrSQL & ",CASE WHEN M_発注分類選択.発注分類CD IS NULL THEN 0 ELSE 1 END"
	agstrSQL = agstrSQL & ",CASE WHEN M_発注分類選択.規定値ﾌﾗｸﾞ IS NULL THEN 0 ELSE M_発注分類選択.規定値ﾌﾗｸﾞ END "
	agstrSQL = agstrSQL & "from M_発注分類 "
	agstrSQL = agstrSQL & "LEFT JOIN M_発注分類選択 ON "
	agstrSQL = agstrSQL & "M_発注分類.企業CD = M_発注分類選択.企業CD AND "
	agstrSQL = agstrSQL & "M_発注分類.店舗CD = M_発注分類選択.店舗CD AND "
	agstrSQL = agstrSQL & "M_発注分類.発注分類CD = M_発注分類選択.発注分類CD AND "
	agstrSQL = agstrSQL & "M_発注分類選択.仕入先CD = " & agintGyosyaCD & " AND "
	agstrSQL = agstrSQL & "M_発注分類選択.業店判断ﾌﾗｸﾞ = 1 "
	agstrSQL = agstrSQL & "WHERE "
	agstrSQL = agstrSQL & "M_発注分類.企業CD = " & aglngKigyoCD & " AND "
	agstrSQL = agstrSQL & "M_発注分類.店舗CD = " & agintTenpoCD 
	agstrSQL = agstrSQL & " order by 業店判断ﾌﾗｸﾞ desc,発注分類CD asc"
	select case cfMkArraySearchData(agstrSql,xTemp,agstrData,True)
	case SQL_NG	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE	'検索データ無し
		agintError = 3
		exit function
	end select
	
	afGetMeisai = true
	
end function

Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintidx
Dim apFlg
%>
	<BODY OnLoad="CommandRedrawOK();">
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!--ボタン・件数部-->
	<TABLE  width="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<TR><TD>
		<TABLE width="200px" BORDER="1" CELLSPACING="1" CELLPADDING="1" ALIGN="center"
			bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
			bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
			bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
			<TR>			
				<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> 
					width="150px" height=21px rowspan="2">
					<font color="white">発注分類名</font>
				</TD>
				<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %>
					width="150px" height=21px colspan="2">
					<font color="white">設定</font>
				</TD>
			</TR>	
			<TR>
				<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
					<font color="white">有無</font>
				</TD>
				<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
					<font color="white">規定値</font>
				</TD>
			</TR>
			<%for apintidx = 0 to ubound(agstrData,2)%>
				<TR>
					<!--発注分類名-->
					<TD NOWRAP ALIGN="left" bgcolor=<% = MASTER_TABLE_FIELD %> height=21px>
					<%IF agstrData(0,apintidx) = 0 then%>(業態)<%end if%><%=agstrData(2,apintidx)%>
					</TD>
					<!--有無-->
					<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_FIELD %> height=21px>
						<%if agstrData(3,apintidx) = "1" then%>
							<input type="checkbox" name="check<%=apintidx%>" checked>
						<%else%>
							<input type="checkbox" name="check<%=apintidx%>">
						<%end if%>
					</TD>
					<!--規定値-->
					<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_FIELD %> height=21px>
						<%if agstrData(4,apintidx) = "1" or apintidx = 0 then
							apFlg = 1%>
							<input type="radio" name="rdoKiteichi" value="<%=apintidx%>" checked>
						<%else%>
							<input type="radio" name="rdoKiteichi" value="<%=apintidx%>">
						<%end if%>
					</TD>
				</TR>
				<INPUT type="hidden" name="hidFlg<%=apintidx%>"  value="<%=agstrData(0,apintidx)%>">
				<INPUT type="hidden" name="hidHaccyuCD<%=apintidx%>"  value="<%=agstrData(1,apintidx)%>">
			<%next%>
		</table>	
		</TD></TR>
	</TABLE>
	<INPUT type="hidden" name="hidPhase"  value="1">
	<INPUT type="hidden" name="hidCnt"  value="<%=apintidx%>">
	<INPUT type="hidden" name="selTenpoList" value="<%=agintTenpoCD%>">
	<INPUT type="hidden" name="selGyosyaList" value="<%=agintGyosyaCD%>">
	</form>
	</center>
	</body>
	</html>
<%
end sub

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "更新が終了しました"
	case 2
		apstrMsg = "更新に失敗しました"
	case 3
		apstrMsg = "検索データがありません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body onload="CommandRedrawNone();">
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

