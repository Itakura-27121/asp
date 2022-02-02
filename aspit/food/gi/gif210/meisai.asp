<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : RFM分析照会の明細画面を作成
'*  備考        :
'*  更新履歴    : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*              : Rev 16.3.23  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'*              : Rev 22.2.2 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'************************************************************************
Response.Buffer = TRUE 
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
	<link rel="StyleSheet" type="text/css" href="<% = GI_STYLESHEET %>">
	<script language="javascript">
	<!--
	//ブラウザの戻るボタンを無効化
		history.forward();
		
	<% call csFuncIsBlank %>
	<% call csFuncToHankaku %>
	<% call csFuncIsNumeric2 %>
	var Win;
//ｳｲﾝﾄﾞｳを閉じる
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
function afPluschk(xObject)
/* マイナス入力チェック*/
//メッセージ表示・セットフォーカス
{
var xVal = xObject.value;
if(xVal<0)
	{
		alert("0以上を入力して下さい");
		//ロックされていない場合のみセットフォーカス
		if(parent.fraCommand.afIsEnabled(xObject)){
			xObject.focus();
		}
		return false;
	}
}
-->
</script>
<%		
Dim agintError			'エラーコード
Dim aglngKigyoCD		'企業CD
Dim aglngTenpo			'店舗CD
Dim agintSort			'出力順
Dim agintRange			'範囲指定
Dim agstrDateFrom		'来店日From
Dim agstrDateTo			'来店日To
Dim aglngKaisuFrom		'回数From
Dim aglngKaisuTo		'回数To
Dim aglngKingakuFrom	'金額From
Dim aglngKingakuTo		'金額to
Dim agstrSQL			'SQL
Dim agarrMeisai()		'検索結果格納配列
Dim agTemp				
Dim agstrSessionID		'セッションID
Dim agstrSysDate		'作成日時
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintKensakuHoko	'検索方向
Dim agintPhase			'フェイズ
Dim agintHyojiKensu		'表示件数
Dim agintResultFlg		'検索結果
Dim agbooPrint

Dim agintSFrom
Dim agintRFrom
Dim agintFFrom
Dim agintMFrom
Dim agintSTo
Dim agintRTo
Dim agintFTo
Dim agintMTo

Dim agintKaishiichi

	call asMain
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain 
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*              : Rev 16.3.23  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 吉村
'************************************************************************
Dim apintidx
Dim apstrYear
Dim apstrMonth
Dim apstrDay

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agintKaishiichi = request("selPrint")
	aglngKigyoCD = Request("hidKigyoCD")							'企業Cd
	aglngTenpo = Request("selTenpo")								'店舗CD
	agintSort = Request("rdoSort")									'出力順
	'agintRange = Request("rdoRange")								'範囲指定
	'apstrYear = right("0000" & Request("selFromYear"),4)								
	'apstrMonth = right("00" & Request("selFromMonth"),2)							
	'apstrDay = right("00" & Request("selFromDay"),2)								
	'agstrDateFrom = apstrYear & "/" & apstrMonth & "/" & apstrDay	'来店日From
	'apstrYear = right("0000" & Request("selToYear"),4)
	'apstrMonth = right("00" & request("selToMonth"),2)
	'apstrDay = right("00" & Request("selToDay"),2)
	'agstrDateTo = apstrYear & "/" & apstrMonth & "/" & apstrDay		'来店日To
	'aglngKaisuFrom = Request("txtKaisuFrom")						'回数From
	'aglngKaisuto = Request("txtKaisuTo")							'回数To
	'aglngKingakuFrom = Request("txtKingakuFrom")					'金額From
	'aglngKingakuTo = Request("txtKingakuTo")						'金額to
	
	agstrDateFrom = Request("hidHaniFrom")							'分析範囲From
	agstrDateTo = Request("hidHaniTo")								'分析範囲To
	
	agstrSessionID	= Request("hidSessionID")						'セッションID
	agstrSysDate	= Request("hidSysDate")							'作成日付
	agintKensakuHoko = Request("hidKensakuHoukou")					'検索方向
	agintPhase		= Request("hidPhase")							'フェイズ(0:検索 1:改ページ 3:DM発行時画面情報更新)
	agintRcdNum		= cint(Request("hidRcdNumber"))					'検索開始位置
	agintHyojiKensu = request("selKensu")							'表示件数
	
	agintSFrom = request("rdoRangeSFrom")
	agintRFrom = request("rdoRangeRFrom")
	agintFFrom = request("rdoRangeFFrom")
	agintMFrom = request("rdoRangeMFrom")
	agintSTo = request("rdoRangeSTo")
	agintRTo = request("rdoRangeRTo")
	agintFTo = request("rdoRangeFTo")
	agintMTo = request("rdoRangeMTo")
	agintError = 0
	
	If agintPhase = 0 Then
		'アクセスログの出力
		Call csWriteAccessLog("RFM分析")
	End If
	
	for apintidx = 0 to 4
		select case apintidx
		case 0
			if agintPhase = 0 then call afSerchData()
		case 1
			if agintPhase = 0 then call afSetData()
		case 2
			if agintPhase <> 0 then call afUpdData()
		case 3
			call afGetData()
		case 4
			call asSetHTML
		end select	
		if agintError <> 0 then
			call asErrorHTML
			exit sub
		end if
	next
	
	If agintPhase = 0 Then
		'アクセスログの出力
		Call csWriteAccessLogSuccess("RFM分析")
	End If
	
end sub

function afSerchData
'************************************************************
'ファイル名	 ：sub afSetData
'版数		 ：001
'機能概要	 ：検索処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************
Dim apRange

	afSerchData = false
	
	agstrSessionID = session.SessionID
	agstrSysDate = cfSetdatetime()				'作成日付
	
	agstrSQL = "select '" & agstrSessionID & "' as SESSIONID,'" & agstrSysDate &"' as 作成日時,"
	agstrSQL = agstrSQL & " I_顧客.企業CD,I_顧客実績.顧客CD,I_顧客.電話番号,I_顧客.氏名,I_顧客.ｶﾅ氏名,I_顧客.会社名,"
	agstrSQL = agstrSQL & " I_顧客.住所,I_顧客実績.来店人数累計,I_顧客実績.来店日,I_顧客実績.回数,"
	agstrSQL = agstrSQL & " I_顧客実績.金額,I_顧客実績.Rﾗﾝｸ,I_顧客実績.Fﾗﾝｸ,I_顧客実績.Mﾗﾝｸ,"
	agstrSQL = agstrSQL & " I_顧客実績.RFM総合ﾗﾝｸ,I_顧客.DM区分"
	agstrSQL = agstrSQL & " from I_顧客 inner join I_顧客実績 "
	agstrSQL = agstrSQL & " on I_顧客.企業CD = I_顧客実績.企業CD"
	'JOIN条件追加
	if cstr(aglngTenpo) <> trim(request("hidHonbuCD")) then
		agstrSQL = agstrSQL & " and I_顧客.店舗CD = I_顧客実績.店舗CD "
	end if
	agstrSQL = agstrSQL & " and I_顧客.顧客CD = I_顧客実績.顧客CD "
	agstrSQL = agstrSQL & " where I_顧客.企業CD = " & aglngKigyoCD
	'if request("hidKbn") = "1" then
	'	agstrSQL = agstrSQL & " AND I_顧客実績.来店店舗 = " & Session("wk_BrcCD")
	'end if
	'agstrSQL = agstrSQL & " AND I_顧客実績.来店日 >= '" & agstrDateFrom & "'"
	'agstrSQL = agstrSQL & " AND I_顧客実績.来店日 <= '" & agstrDateTo & "'"
	
	'if aglngKaisuFrom <> "" then 
	'	agstrSQL = agstrSQL & " AND I_顧客実績.回数 >= " & aglngKaisuFrom 
	'end if
	'if aglngKaisuTo <> "" then 
	'	agstrSQL = agstrSQL & " AND I_顧客実績.回数 <= " & aglngKaisuTo 
	'end if
	agstrSQL = agstrSQL & " AND I_顧客実績.回数 <> 0" 
	'if aglngKingakuFrom <> "" then 
'		agstrSQL = agstrSQL & " AND I_顧客実績.金額 >= " & aglngKingakuFrom 
	'end if
	'if aglngKingakuTo <> "" then 
	'	agstrSQL = agstrSQL & " AND I_顧客実績.金額 <= " & aglngKingakuTo 
	'end if
		
	'if aglngTenpo <> "0" then
		agstrSQL = agstrSQL & " AND I_顧客実績.店舗CD = " & aglngTenpo
	'end if
	
	if agintSFrom <> 0 and agintSTo <> 0 then
		agstrSQL = agstrSQl & " AND RFM総合ﾗﾝｸ >= " & agintSFrom
		agstrSQL = agstrSQl & " AND RFM総合ﾗﾝｸ <= " & agintSTo
	end if
	
	if agintRFrom <> 0 and agintRTo <> 0 then
		agstrSQL = agstrSQl & " AND Rﾗﾝｸ >= " & agintRFrom
		agstrSQL = agstrSQl & " AND Rﾗﾝｸ <= " & agintRTo
	end if
	
	if agintFFrom <> 0 and agintFTo <> 0 then
		agstrSQL = agstrSQl & " AND Fﾗﾝｸ >= " & agintFFrom
		agstrSQL = agstrSQl & " AND Fﾗﾝｸ <= " & agintFTo
	end if
	
	if agintMFrom <> 0 and agintMTo <> 0 then
		agstrSQL = agstrSQl & " AND Mﾗﾝｸ >= " & agintMFrom
		agstrSQL = agstrSQl & " AND Mﾗﾝｸ <= " & agintMTo
	end if
		
	select case cfMkArraySearchData(agstrSQL,agTemp,agarrMeisai,True)	
	case SQL_NG
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afSerchData(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gif210")
		exit function
	case SQL_DATA_NONE	
		agintError = SQL_DATA_NONE
		exit Function
	end select
	
	afSerchData = true
	
end function

function afSetData
'************************************************************
'ファイル名	 ：sub afSetData
'版数		 ：001
'機能概要	 ：ワークテーブルに格納処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/07 Ver 001 版数を001とする  by 宮城
'*************************************************************
Dim apstrSQL 

	afSetData = false
		
	IF cfConnectDatabase = FALSE then
		agintError = SQL_NG
		EXIT FUNCTION
	END IF
	
	apstrSQL = "insert into WI_RFM分析 "
	apstrSQL = apstrSQL & "(SESSIONID,作成日時,"
	apstrSQL = apstrSQL & "企業CD,顧客CD,"
	apstrSQL = apstrSQL & "電話番号,氏名,"
	apstrSQL = apstrSQL & "ｶﾅ氏名,会社名,"
	apstrSQL = apstrSQL & "住所,人数,来店日,回数,金額,Rﾗﾝｸ,Fﾗﾝｸ,Mﾗﾝｸ,RFM総合ﾗﾝｸ,DM区分) "
	agstrSQL = apstrSQL & agstrSQL
	
	
	select case cfExecSql(agstrSQL)
	case FALSE
		call cfCloseDatabase 
		call csOutputLogTxt(err.number, "afSetData(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gif210")
		agintError = SQL_NG
		exit function
	case true	
		call cfCloseDatabase 
	end select
		
	afSetData = true

end function

function afGetData
'************************************************************
'*ファイル名		：sub afGetData
'*版数			：001
'*機能概要		：ワークテーブルからデータ取得
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/07 Ver 001 版数を001とする  by 宮城
'************************************************************

	afGetData = false
	agstrsql = " SELECT 顧客CD,氏名,ｶﾅ氏名,会社名,住所,電話番号,人数,来店日,回数,金額," & _
			   " Rﾗﾝｸ,Fﾗﾝｸ,Mﾗﾝｸ,RFM総合ﾗﾝｸ,DM区分 FROM WI_RFM分析 " & _
			   " WHERE SESSIONID = '" & agstrSessionID & "' and 作成日時= '" & agstrSysDate &"' " & _
			   " order by " 
	select case agintSort
	case 0
		agstrsql = agstrsql & "ｶﾅ氏名,氏名"	
	case 1
		agstrsql = agstrsql & "Rﾗﾝｸ desc"
	case 2
		agstrsql = agstrsql & "Fﾗﾝｸ desc"
	case 3
		agstrsql = agstrsql & "Mﾗﾝｸ desc"
	case 4
		agstrsql = agstrsql & "RFM総合ﾗﾝｸ desc"
	end select
	agstrsql = agstrsql & " ,顧客CD asc"
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agarrMeisai,true)
	select case agintResultFlg
	case SQL_DATA_NONE			'データ無し処理
		agintError = SQL_DATA_NONE
		exit function
	case SQL_DATA_DEL			'他ユーザからのデータ削除時の処理
		agintError = SQL_DATA_DEL
		exit function
	case SQL_NG
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & agstrsql, "Error","gif210")
		exit function
	end select

	afGetData = true
	
end function

function afUpdData
'************************************************************
'*ファイル名		：sub afUpdData
'*版数			：001
'*機能概要		：ワークテーブルのデータ更新
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/15 Ver 001 版数を001とする  by 宮城
'************************************************************
Dim apintKensu
Dim apintidx
Dim apintKokyakuCD
Dim apintPrint

	afUpdData = false 
	
	IF cfConnectDatabase = FALSE then
		agintError = SQL_NG
		EXIT FUNCTION
	END IF
	
	apintKensu = request("hidMeisaiKensu")
	
	for apintidx = 0 to apintKensu
		apintPrint = 0
		agbooPrint = request("chkPrint" & apintidx & "")
		apintKokyakuCD = request("hidKokyakuCD" & apintidx & "")
		
		if agbooPrint = "on" then
			apintPrint = 1
		end if
		
		'更新登録
		agstrSQL = "update WI_RFM分析 set DM区分 = " & apintPrint
		agstrSQL = agstrSQL & " where SESSIONID = '" & agstrSessionID & "'"
		agstrSQL = agstrSQL  &" and 作成日時 = '" & agstrSysDate &"' and 顧客CD = " & apintKokyakuCD
		
		select case cfExecSql(agstrSQL)
		case false
			call cfCloseDatabase 
			call csOutputLogTxt(err.number, "afUpdData(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gif210")
			agintError = SQL_NG
			exit function
		end select
	next

	call cfCloseDatabase 

	afUpdData = true
	
end function

sub asSetHTML
'************************************************************
'*ファイル名		：sub asSetHTML
'*機能概要		：検索結果HTML表示
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/07 Ver 001 版数を001とする  by 宮城
'*　　　　　　　 :2008/05/15 Ver 8.5.15 2重ｸﾘｯｸ防止処理追加 by 大庭
'*　　　　　　　 :Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************
Dim apintidx
Dim i
%>	
	<%if agintPhase <> 3 then  %>
		<body onload="CommandRedrawOK();asjDisable(0);">
	<%else%>
		<body onload="parent.fraMeisai.document.frmMeisai.action='crw.asp';
			parent.fraMeisai.document.frmMeisai.target='RptFrame';
			Win = window.open('','RptFrame','toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes');
			parent.fraMeisai.frmMeisai.submit();
			parent.fraMeisai.document.frmMeisai.target='fraMeisai';
			parent.fraMeisai.document.frmMeisai.action='meisai.asp';">
	 <%end if%>
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp">
	<center>
	<table height=100%  width="100%">
	<tr>
	<td width=350px>
		<div id="Layer_LEFT" style="position:absolute; width:100%; height:100%; z-index:1; overflow: no; left: 5px; ALIGN: left; top: 3px;">
		<!--ページ検索部-->
<% 
	select case agintResultFlg
	'ボタン表示なし
	case BUTTON_NONE
%>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
				<TR><TD width=25%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
				<TD width=50%>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
									
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=22px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件（<% = agintRcdNum / cint(agintHyojiKensu) + 1%> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
					</TABLE>	
				</TD>
				<TD width=25%><LABEL style="WIDTH: 75px" width=75px></LABEL></TD>
				</TR>
			</TABLE>			
<%
	'最後のページのときの処理
	case BUTTON_BACK
%>		
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
				<TR>
				<TD  width=25% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="asjDisable(1);frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();"></TD>
				<TD width=50% align=center>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件 (</FONT>
								<SELECT name=selPage style="WIDTH: 45px" onchange="asjDisable(1);MovePage(frmMeisai.selPage.value);">
								<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
									if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
										%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
									else
										%><OPTION value="<%=i%>"><%=i%></OPTION><%
									end if
								next%></SELECT>
								<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
							</TR>
					</TABLE>	
				</TD>
				<TD width=25% align=left><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
				</TR>
			</TABLE>			

<%		
	'途中のページのときの処理
	case BUTTON_BOTH
%>	
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
				<TR><TD width=25% align=right><INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
				  		onclick="asjDisable(1);frmMeisai.hidKensakuHoukou.value=2;frmMeisai.submit();"></TD>
				<TD width=50% align=center>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件 (</FONT>
								<SELECT name=selPage style="WIDTH: 45px" onchange="asjDisable(1);MovePage(frmMeisai.selPage.value);">
								<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
									if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
										%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
									else
										%><OPTION value="<%=i%>"><%=i%></OPTION><%
									end if
								next%></SELECT>
								<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
							</TR>	
					</TABLE>	
				</TD>
				<TD width=25% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
					onclick="asjDisable(1);frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();"></TD></TR>
			</TABLE>			

<%	 
	'最初のページのときの処理
	case BUTTON_NEXT
%>
			<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width=100%>
				<TR><TD width=25% align=right><LABEL style="WIDTH: 75px" width=75></LABEL></TD>
				<TD width=50% align=center>
					<TABLE width=100% BORDER="1" CELLSPACING="0" CELLPADDING="0" align=center
						   bordercolor		=<% = GI_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GI_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GI_TABLE_BORDERCOLORLIGHT %>>
							<TR>			
							<TD NOWRAP ALIGN="center" bgcolor=<% = GI_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
								<FONT color=white>件 (</FONT>
								<SELECT name=selPage style="WIDTH: 45px" onchange="asjDisable(1);MovePage(frmMeisai.selPage.value);">
								<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
									if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
										%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
									else
										%><OPTION value="<%=i%>"><%=i%></OPTION><%
									end if
								next%></SELECT>
								<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
								</FONT>
							</TD>
							</TR>
					</TABLE>	
				</TD><TD width=25% align=left><INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
					onclick="asjDisable(1);frmMeisai.hidKensakuHoukou.value=1;frmMeisai.submit();"></TD>
				</TR>
			</TABLE>			
<%	
	end select
%>
	<table WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="80px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">顧客コード</font></td>
			<td width="200px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">氏名</font></td>
			<td width="70px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">印刷</font></td>
		</tr>
		<tr height="22px">
		<%for apintidx = 0 to ubound(agarrMeisai,2) %>
			<td width="80px" height="22px" align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=agarrMeisai(0,apintidx)%></font></td>
			<td width="200px" height="22px" align="left" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfSetSpace(agarrMeisai(1,apintidx))%></font></td>
			<td width="70px" height="22px" align="center" bgcolor="<% = GI_TABLE_FIELD %>" >
			<%if agarrMeisai(14,apintidx) = "1" then%>
			<input type="checkbox" checked id=<%=apintidx%> name="chkPrint<%=apintidx%>" height="22px" >
			<%else%> 
				<input type="checkbox" id=<%=apintidx%> name="chkPrint<%=apintidx%>" height="22px" >
			<%end if%>
			</td>
		</tr>
		<%next%>
	</table>
	<table WIDTH="355px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td WIDTH="150px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap colspan="2">
				<font color="white">DMプリント開始位置</font>
			</td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" height="22px">
				<select name="selPrint">
					<option value="0">一段目左</option>
					<option value="1">一段目右</option>
					<option value="2">二段目左</option>
					<option value="3">二段目右</option>
					<option value="4">三段目左</option>
					<option value="5">三段目右</option>
					<option value="6">四段目左</option>
					<option value="7">四段目右</option>
					<option value="8">五段目左</option>
					<option value="9">五段目右</option>
					<option value="10">六段目左</option>
					<option value="11">六段目右</option>
				</select>
			</td>
			<td bgcolor="<% = GI_TABLE_FIELD %>" height="22px"  colspan="5">
			<input type="button" value="DM発行" bgcolor="<% = GI_TABLE_FIELD %>" style="WIDTH: 110px;align: center;" id="dm" name="btnReset" 
				onclick="if (parent.fraCommand.afUpdData()){}">
			</td>
		</tr>
	</table>
	</div></tr>
	<td><!--明細部-->
	<div id="Layer_RIGHT" style="position:absolute; width:calc(100% - 360px); height:auto; overflow: auto;z-index:1; ALIGN: left; left:360px; margin-top:26px; top: 0;">
	<table WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr>
				<td width="150px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">カナ氏名</font></td>
				<td width="150px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">会社名</font></td>
				<td width="*"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">住所</font></td>
				<td width="100px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">電話番号</font></td>
				<td width="80px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">累計人数</font></td>
				<td width="80px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">来店日</font></td>
				<td width="50px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">回数</font></td>
				<td width="80px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">金額合計</font></td>
				<td width="50px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">Rﾗﾝｸ</font></td>
				<td width="50px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">Fﾗﾝｸ</font></td>
				<td width="50px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">Mﾗﾝｸ</font></td>
				<td width="80px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">RFM総合ﾗﾝｸ</font></td></tr>
		<%for apintidx = 0 to ubound(agarrMeisai,2) %>
		<tr height="22px">
				<td width="150px" align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfSetSpace(agarrMeisai(2,apintidx))%></font></td>
				<td width="150px"align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfSetSpace(agarrMeisai(3,apintidx))%></font></td>
				<td width="*"align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfSetSpace(agarrMeisai(4,apintidx))%></font></td>
				<td width="100px"align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfSetSpace(agarrMeisai(5,apintidx))%></font></td>
				<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfChgKingaku(agarrMeisai(6,apintidx))%></font></td>
				<td width="80px"align="left" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfSetSpace(agarrMeisai(7,apintidx))%></font></td>
				<td width="50px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfChgKingaku(agarrMeisai(8,apintidx))%></font></td>
				<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfChgKingaku(agarrMeisai(9,apintidx))%></font></td>
				<td width="50px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfSetSpace(agarrMeisai(10,apintidx))%></font></td>
				<td width="50px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfSetSpace(agarrMeisai(11,apintidx))%></font></td>
				<td width="50px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfSetSpace(agarrMeisai(12,apintidx))%></font></td>
				<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap ><font color="black"><%=cfSetSpace(agarrMeisai(13,apintidx))%></font></td></tr>
		<%next%>
	</table></div></td></tr></table></center>
	<%for apintidx = 0 to ubound(agarrMeisai,2) %>
		<input type="hidden" name="hidKokyakuCD<%=apintidx%>" value="<%=agarrMeisai(0,apintidx)%>">
	<%next%>
	<%call ashidHTML%>
	</form>
	</body>
	<script language="javascript">
	<!--
		function MovePage(xNum)
		{
			frmMeisai.hidKensakuHoukou.value=1;
			frmMeisai.hidPhase.value=1;		
			frmMeisai.hidRcdNumber.value=<%=agintHyojiKensu%> * (xNum - 2);
			frmMeisai.submit();
		}
		
		//2重クリック防止
		function asjDisable(vFlg){
			if (vFlg ==0){
				if (frmMeisai.btnAfter !=undefined){
				    frmMeisai.btnAfter.removeAttribute("disabled");
				}
				if (frmMeisai.btnBefore !=undefined){
				    frmMeisai.btnBefore.removeAttribute("disabled");
				}			
				if (frmMeisai.selPage !=undefined){
				    frmMeisai.selPage.removeAttribute("disabled");
				}				
			}else{
				if (frmMeisai.btnAfter !=undefined){
				    frmMeisai.btnAfter.setAttribute("disabled", true);
				}
				if (frmMeisai.btnBefore !=undefined){
				    frmMeisai.btnBefore.setAttribute("disabled", true);
				}			
				if (frmMeisai.selPage !=undefined){
				    frmMeisai.selPage.setAttribute("disabled", true);
				}				
				parent.fraCommand.kensakuimg.setAttribute("disabled", true);
				parent.fraCommand.kensakuimg.src="../images/kensakukaishi_disable.gif";
			}
		}
		
		
		document.frmMeisai.selPrint.value=<%=request("selPrint")%>
	-->
	</script>
	</html>
<%
end sub

sub ashidHTML
%>
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<input type="hidden" name="selTenpo" value="<% = aglngTenpo %>">
	<INPUT type="hidden" name="hidPhase" value="1">
	<INPUT type="hidden" name="hidKensakuHoukou" value="<% = agintKensakuHoko%>">
	<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum%>">
	<INPUT type="hidden" name="selKensu" value="<% = agintHyojiKensu%>">
	<INPUT type="hidden" name="hidSysDate" value="<% = agstrSysDate%>">
	<INPUT type="hidden" name="hidSessionID" value="<% = agstrSessionID%>">
	<input type="hidden" name="hidMeisaiKensu" value="<%=ubound(agarrMeisai,2)%>">
	<input type="hidden" name="rdoSort" value="<%=request("rdoSort")%>">
	<input type="hidden" name="hidHonbuCD" value="<% = request("hidHonbuCD") %>">
	
<%
end sub

sub asErrorHTML()
'***********************************************
'*ファイル名   ：sub asErrorHTML
'*版数　　　　　:001
'*機能概要　　　:エラーメッセージ
'*戻り値　　　　:無し
'*備考　　　　　:
'*更新履歴　　　: 2002/01/07 Ver 001 版数を001とする  by 宮城
'***********************************************
dim apstrMsg

	select case agintError
	case SQL_NG
		apstrMsg = "処理がタイムアウトになりました時間をおいて再度実行してください"
	case SQL_DATA_DEL
		apstrMsg = "他のユーザによってデータが削除されました"
	case SQL_DATA_NONE
		apstrMsg = "対象データが存在しません"
	end select
	%>
	<body onload="CommandRedrawNone();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red"><strong><%=apstrMsg%></strong></font>
		</td>
	</tr>
	</table>
	</body>
	</html>
<%end sub%>