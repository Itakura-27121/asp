<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名　　: meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: デシル分析照会の明細画面を作成
'*  備考　　　　　:
'*  更新履歴　	 :  2002/01/17 Ver 001 版数を001とする  by 宮城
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
-->
</script>
<%		
Dim agintError			'エラーコード
Dim aglngKigyoCD		'企業CD
Dim aglngTenpo			'店舗CD
Dim agintSort			'出力順
Dim agstrSQL			'SQL
Dim agarrMeisai()		'検索結果格納配列
Dim agTemp				
Dim agintPhase			'フェイズ
Dim agintResultFlg		'検索結果
Dim agbooPrint
Dim agMidashi			'単位

	call asMain
	
Sub asMain()
'************************************************************
'ファイル名	 ：sub asmain
'版数		 ：001
'機能概要	 ：メイン処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/17 Ver 001 版数を001とする  by 宮城
'*************************************************************
Dim apintidx

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCD = Request("hidKigyoCD")							'企業Cd
	aglngTenpo = Request("selTenpo")								'店舗CD
	agintSort = Request("rdoSort")									'出力順
	agintPhase		= Request("hidPhase")							'フェイズ(0:検索 3:DM発行時画面情報更新)
	
	agintError = 0
	
	for apintidx = 0 to 4
		select case apintidx
		case 0
			if agintPhase <> 3 then call afSerchData()
		case 1
			if agintPhase <> 3 then call asSetHTML
		case 2 
			'if agintPhase = 3 then afDMHakkou
		end select	
		if agintError <> 0 then
			call asErrorHTML
			exit sub
		end if
	next
	
end sub

function afSerchData
'************************************************************
'ファイル名	 ：sub afSetData
'版数		 ：001
'機能概要	 ：検索処理
'戻り値		 ：無し
'備考　　　　 :
'更新履歴　	 : 2002/01/17 Ver 001 版数を001とする  by 宮城
'*************************************************************
Dim apSelest

	afSerchData = false
	
	select case agintSort
	case 0
		apSelest = "金額1,金額2,金額3,金額4,金額5,金額6,金額7,金額8,金額9,金額10,金額1計,金額2計,金額3計,金額4計"
		apSelest = apSelest & ",金額5計,金額6計,金額7計,金額8計,金額9計,金額10計,金額総合計"
		agMidashi = "円"
	case 1
		apSelest = "客数1,客数2,客数3,客数4,客数5,客数6,客数7,客数8,客数9,客数10,客数1計,客数2計,客数3計,客数4計"
		apSelest = apSelest & ",客数5計,客数6計,客数7計,客数8計,客数9計,客数10計,客数総合計"
		agMidashi = "人"
	case 2
		apSelest = "回数1,回数2,回数3,回数4,回数5,回数6,回数7,回数8,回数9,回数10,回数1計,回数2計,回数3計,回数4計"
		apSelest = apSelest & ",回数5計,回数6計,回数7計,回数8計,回数9計,回数10計,回数総合計"
		agMidashi = "回"
	end select
	
	agstrSQL = "select ﾗﾝｸ別人数1,ﾗﾝｸ別人数2,ﾗﾝｸ別人数3,ﾗﾝｸ別人数4,ﾗﾝｸ別人数5,ﾗﾝｸ別人数6,ﾗﾝｸ別人数7,ﾗﾝｸ別人数8,"
	agstrSQL = agstrSQL & "ﾗﾝｸ別人数9,ﾗﾝｸ別人数10," & apSelest & ",顧客総数 from I_デシル分析結果 where 企業CD = " & aglngKigyoCD 
	if aglngTenpo <> "NOSELECT" then
		agstrSQL = agstrSQL & " AND 店舗CD = " & aglngTenpo
	else
		agstrSQL = agstrSQL & " AND 店舗CD = 0"
	end if
		
	select case cfMkArraySearchData(agstrSQL,agTemp,agarrMeisai,True)	
	case SQL_NG
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afSerchData(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gif230")
		exit function
	case SQL_DATA_NONE	
		agintError = SQL_DATA_NONE
		exit Function
	end select
	
	afSerchData = true
	
end function

sub asSetHTML
'************************************************************
'*ファイル名		：sub asSetHTML
'*版数			：001
'*機能概要		：検索結果HTML表示
'*戻り値			：無し
'*備考         　:
'*更新履歴       :2002/01/17 Ver 001 版数を001とする  by 宮城
'************************************************************
Dim apintidx
Dim apRuikei
%>
	<body onload="CommandRedrawOK();">
	<form name="frmMeisai" method="post" target="fraMeisai" onsubmit="return false" action="meisai.asp">
	<table><tr><td height="20px"></td></tr></table>
	<table WIDTH="650px" align="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td width="70px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">ランク</font></td>
			<td width="100px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">人数</font></td>
			<td width="100px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">範囲(<%=agMidashi%>)</font></td>
			<td width="100px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">合計(<%=agMidashi%>)</font></td>
			<td width="70px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">構成比</font></td>
			<td width="80px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">累計構成比</font></td>
			<td width="80px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">平均(<%=agMidashi%>)</font></td>
			<td width="50px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">印刷<font></td>
		</tr>
		<%apRuikei = 0
		  for apintidx = 0 to 9 
			if ccur(agarrMeisai(30,0)) <> 0 then
				apRuikei = apRuikei + ccur(agarrMeisai(29 - cint(apintidx),0))	
			end if%>
		<tr>
			<td width="70px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><a HREF="../gif240/default.asp?hidDate=<%=request("hidDate")%>&hidTenpo=<%=request("selTenpo")%>&hidRank=<%=10 - cint(apintidx)%>
				&hidSort=<%=agintSort%>&hidMax=～<%=cfChgKingaku(agarrMeisai(19 - cint(apintidx),0))%>
				&hidTenpoFlg=<%=request("hidTenpoFlg")%>" target="_parent"><%=10 - cint(apintidx)%></a></font></td>
			<td width="100px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfChgKingaku(agarrMeisai(9 - cint(apintidx),0))%></font></td>
			<td width="100px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black">～<%=cfChgKingaku(agarrMeisai(19 - cint(apintidx),0))%></font></td>
			<td width="100px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfChgKingaku(agarrMeisai(29- cint(apintidx),0))%></font></td>
			<%if ccur(agarrMeisai(30,0)) <> 0 then%>
				<td width="70px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfRoundFormatNumber(ccur(agarrMeisai(29 - cint(apintidx),0)) / ccur(agarrMeisai(30,0)) * 100,2)%>%</font></td>
			<%else%>
				<td width="70px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black">0.00%</font></td>
			<%end if%>
			<%if ccur(apRuikei) <> 0 then%>	
				<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfRoundFormatNumber(apRuikei / ccur(agarrMeisai(30,0)) * 100,2)%>%</font></td>
			<%else%>
				<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black">0.00%</font></td>
			<%end if%>
			<%if ccur(agarrMeisai(9 - apintidx,0)) <> 0 then%>
				<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfChgKingaku(cfRoundFormatNumber(clng(agarrMeisai(29 - apintidx,0)) / clng(agarrMeisai(9 - apintidx,0)),0))%></font></td>
			<%else%>
				<td width="80px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" ><font color="black"><%=cfChgKingaku(clng(agarrMeisai(29 - apintidx,0)))%></font></td>
			<%end if%>
			<td width="50px"align="center" bgcolor="<% = GI_TABLE_FIELD %>" >
				<input type="checkbox" id=<%=apintidx%> name="chkPrint<%=apintidx%>">
			</td>
		</tr>
		<%next%>
		<tr height="20px">
			<td width="70px"align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap><font color="white">計</font></td>
			<td width="100px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=cfChgKingaku(agarrMeisai(31,0))%></font></td>
			<td width="100px"align="center" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black">　</font></td>
			<td width="100px"align="right" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black"><%=cfChgKingaku(agarrMeisai(30,0))%></font></td>
			<td width="70px"align="center" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black">　</font></td>
			<td width="80px" align="center" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black">　</font></td>
			<td width="80px"align="center" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black">　</font></td>
			<td width="50px"align="center" bgcolor="<% = GI_TABLE_FIELD %>" nowrap><font color="black">　<font></td>
		</tr>
	</table>
	<table ALIGN="center" WIDTH="325px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GI_TABLE_BORDERCOLOR %>" bordercolordark="<% = GI_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GI_TABLE_BORDERCOLORLIGHT %>">
	<tr>
			<td WIDTH="150px" align="center" bgcolor="<% = GI_TABLE_TITLE %>" nowrap>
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
			<td bgcolor="<% = GI_TABLE_FIELD %>" height="22px">
			<input type="button" value="DM発行" bgcolor="<% = GI_TABLE_FIELD %>" style="WIDTH: 110px;align: center;" id="dm" name="btnReset" 
				onclick="if (parent.fraCommand.afUpdData()){}">
			</td>

		</tr>
	</table>		
	<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
	<INPUT type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="rdoSort" value="<%=Request("rdoSort")%>">
	<input type="hidden" name="selTenpo" value="<%=aglngTenpo%>">
	<input type="hidden" name="selPrint" value="<%=request("selPrint")%>">
	<input type="hidden" name="hidFrom" value="<%=request("hidFrom")%>">
	<input type="hidden" name="hidTo" value="<%=request("hidTo")%>">
	</form>
	</body>
	</html>
<%
end sub

sub asErrorHTML()
'***********************************************
'*ファイル名   ：sub asErrorHTML
'*版数　　　　　:001
'*機能概要　　　:エラーメッセージ
'*戻り値　　　　:無し
'*備考　　　　　:
'*更新履歴　　　: 2002/01/17 Ver 001 版数を001とする  by 宮城
'***********************************************
dim apstrMsg

	select case agintError
	case SQL_NG
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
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