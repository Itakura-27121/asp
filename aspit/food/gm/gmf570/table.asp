<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : table.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 店舗ﾒﾆｭｰ表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--
//未更新確認
function AskNoKoushin()
{
	if (parent.fraTitle.KakuninFlg==true){
		if (confirm("更新して改頁します、よろしいですか？")==false){
			return false;
		}
	}
	return true;
}
//更新ﾌﾚｰﾑにデータをセット
function afSendData(apIdx)
{
	if (frmUpdate.hidTenpoCd.length>1){
		frmSend.hidTenpoCd.value=frmUpdate.hidTenpoCd[apIdx].value;
		frmSend.hidTenpoNm.value=frmUpdate.hidTenpoNm[apIdx].value;
		frmSend.hidBaika.value=frmUpdate.hidBaika[apIdx].value;
		frmSend.hidGenka.value=frmUpdate.hidGenka[apIdx].value;
		frmSend.hidGenkaRate.value=frmUpdate.hidGenkaRate[apIdx].value;
		frmSend.hidLineNo.value=apIdx;}
	else{
		frmSend.hidTenpoCd.value=frmUpdate.hidTenpoCd.value;
		frmSend.hidTenpoNm.value=frmUpdate.hidTenpoNm.value;
		frmSend.hidBaika.value=frmUpdate.hidBaika.value;
		frmSend.hidGenka.value=frmUpdate.hidGenka.value;
		frmSend.hidGenkaRate.value=frmUpdate.hidGenkaRate.value;
		frmSend.hidLineNo.value=-1}
	frmSend.submit();
}
//-->
</script>
<%
Dim aglngKigyoCd			'企業CD
Dim aglngMenuCd				'引継ぎﾒﾆｭｰCD
Dim aglngGyotaiCd			'引継ぎ業態CD
Dim agstrTenpoMenuM()		'表示用配列
Dim agintTenMenuCnt			'検索結果件数
Dim agblnResultFlg			'SQL実行結果
Dim agintHyojiKensu			'表示件数
Dim aglngRecNum				'ﾚｺｰﾄﾞ件数
Dim agintPhase				'フェーズ
Dim agintKensakuHoukou		'検索方向
Dim agintLoopCnt			'ﾙｰﾌﾟ数
		
'メイン
call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("WK_ComCD")				'企業CD
	'引継ぎデータ
	aglngGyotaiCd = Request("hidGyotaiCd")			'業態CD
	aglngMenuCd = Request("hidMenuCd")				'ﾒﾆｭｰCD
	agintHyojiKensu = Request("hidHyojiKensu")		'1ページの最大表示件数
	aglngRecNum = Request("hidRecNum")				'ページのﾚｺｰﾄﾞ件数
	agintPhase = Request("hidPhase")				'ﾌｪｰｽﾞ
	agintKensakuHoukou = Request("hidPageHoukou")
	
		
	select case Request("hidPhase")
	case "1"
	'データ更新
		'データ更新
		if afDataKoushin = false then exit sub 
		call asDisplayMsg(1)
		exit sub
	case "2"
	'データ更新後改ページ
		'データ更新
		if afDataKoushin = false then exit sub
	case else
	'検索初回時	
	end select
	'表示データ取得
	if afGetData = false then exit sub
	'HTML出力
	call asEditHTML
End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp

	afGetData = false
	
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd 
	select case cfGetSearchData(xStr,apstrTemp,true) 
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(2)
		exit function
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	end select
	
	xStr = "SELECT M_店舗ﾒﾆｭｰ.店舗CD, M_店舗.店舗名称, M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD, M_店舗ﾒﾆｭｰ.売価,M_店舗ﾒﾆｭｰ.原価,M_店舗ﾒﾆｭｰ.原価率 " & _
		   "FROM M_店舗ﾒﾆｭｰ LEFT JOIN M_店舗 ON M_店舗ﾒﾆｭｰ.企業CD = M_店舗.企業CD AND M_店舗ﾒﾆｭｰ.店舗CD = M_店舗.店舗CD " & _
		   "WHERE M_店舗ﾒﾆｭｰ.企業CD = " & aglngKigyoCd & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD = " & aglngMenuCd & " " & _
		   "ORDER BY M_店舗ﾒﾆｭｰ.店舗CD"
	agblnResultFlg = cfMkSearchTbl(xStr,agintKensakuHoukou,agintHyojiKensu,aglngRecNum,agintTenMenuCnt,agstrTenpoMenuM,true)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'検索データ無し
		'テーブルのタイトルだけ表示する
		agintLoopCnt=-1
		agblnResultFlg = BUTTON_NONE
	case SQL_NG
	'エラー
		asDisplayMsg(99)
		exit function
	case else
		agintLoopCnt=ubound(agstrTenpoMenuM,2)
	end select

	afGetData = true
End function
%>

<%
function afDataKoushin()
'************************************************************************
'*  関数名　　: function afDataKoushin() 
'*  版数　　　: 002
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim aplngTenpoCd		'店舗コード
Dim apcurBaika			'売価
Dim apcurGenka			'原価
Dim apcurGenkaRate		'原価率
Dim apblnUpdFlg			'更新フラグ
Dim apintIdx			'ｶｳﾝﾀ
Dim apstrTemp
Dim apintRecCont		'実行件数

on error resume next

	afDataKoushin = false	'戻り値初期化

	aplngTenpoCd = Split(Request("hidTenpoCd"),",")			'店舗コード
	apcurBaika = Split(Request("hidBaika"),",")				'売価
	apcurGenka = Split(Request("hidGenka"),",")				'原価
	apcurGenkaRate = Split(Request("hidGenkaRate"),",")		'原価率
	apblnUpdFlg = Split(Request("hidUpdFlg"),",")			'更新フラグ

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	select case cfGetSearchData(xStr,apstrTemp,true) 
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(3)
		exit function
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	end select
	'M_メニュー存在チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰCD = "  & aglngMenuCd
	select case cfGetSearchData(xStr,apstrTemp,true) 
	case SQL_DATA_NONE,SQL_DATA_DEL
		call asDisplayMsg(4)
		exit function
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	end select
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if

	objConn.beginTrans
	
	apintIdx = 0 
	Do until apintIdx > ubound(aplngTenpoCd)
		select case cint(apblnUpdFlg(apintIdx))
		case 1,2
			xStr = "SELECT ﾒﾆｭｰCD FROM M_店舗ﾒﾆｭｰ " & _
				   "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & clng(aplngTenpoCd(apintIdx)) & _
			       " AND 業態CD = " & aglngGyotaiCd & " AND ﾒﾆｭｰCD = " & aglngMenuCd
		
			objRS.Open xStr,objConn

			if err<>0 then
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				call asDisplayMsg(99)
				'データベース接続解除
				call cfCloseDatabase
				exit function
			else
				if objRS.EOF then
'					xStr = "INSERT INTO M_店舗ﾒﾆｭｰ (企業CD,業態CD,店舗CD,ﾒﾆｭｰCD,売価,原価,原価率,ﾕｰｻﾞID,更新日付) " & _
'						   "VALUES (" & aglngKigyoCd & "," & aglngGyotaiCd & "," & clng(aplngTenpoCd(apintIdx)) & "," & aglngMenuCd & _
'						   "," & ccur(apcurBaika(apintIdx)) & "," & ccur(apcurGenka(apintIdx)) & "," & ccur(apcurGenkaRate(apintIdx)) & _
'						   ",'"& Session("LogonID") & "','" & cfSetDatetime() & "'" & ")"
					xStr = "INSERT INTO M_店舗ﾒﾆｭｰ (企業CD,業態CD,店舗CD,ﾒﾆｭｰCD,ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD,売価,原価,原価率,ﾕｰｻﾞID,更新日付) " & _
						   "SELECT " & aglngKigyoCd & "," & aglngGyotaiCd & "," & clng(aplngTenpoCd(apintIdx)) & "," & aglngMenuCd & _
						   ",ﾒﾆｭｰ名称,ﾒﾆｭｰ部門CD" & _
						   "," & ccur(apcurBaika(apintIdx)) & "," & ccur(apcurGenka(apintIdx)) & "," & ccur(apcurGenkaRate(apintIdx)) & _
						   ",'"& Session("LogonID") & "','" & cfSetDatetime() & "'" & " " & _
						   "FROM M_ﾒﾆｭｰ WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & aglngGyotaiCd & " AND ﾒﾆｭｰCD = " & aglngMenuCd
				else
					xStr = "UPDATE M_店舗ﾒﾆｭｰ SET " & _
						   " 売価 = " & ccur(apcurBaika(apintIdx)) & _
						   ",原価 = " & ccur(apcurGenka(apintIdx)) & _
						   ",原価率 = " & ccur(apcurGenkaRate(apintIdx)) & _
						   ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
						   ",更新日付 = '" & cfSetDatetime() & "'" & _
						   "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & clng(aplngTenpoCd(apintIdx)) & _
					       " AND 業態CD = " & aglngGyotaiCd & " AND ﾒﾆｭｰCD = " & aglngMenuCd
				end if
			end if
			objRS.close
			'Set objRS = Nothing
		case -1
			xStr = "DELETE FROM M_店舗ﾒﾆｭｰ WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & clng(aplngTenpoCd(apintIdx)) & _
			       " AND 業態CD = " & aglngGyotaiCd & " AND ﾒﾆｭｰCD = " & aglngMenuCd
		case else
		end select

		if cint(apblnUpdFlg(apintIdx))<>0 and cint(apblnUpdFlg(apintIdx))<>9 then
			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				objConn.RollbackTrans
				'データベース接続解除
				call cfCloseDatabase
				exit function
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		end if
		
		apintIdx = apintIdx + 1
	Loop

	objConn.CommitTrans
	'データベース接続解除
	call cfCloseDatabase
	
	afDataKoushin = true	'戻り値設定

End function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/11 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
	'ページ判定処理
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	%>
<BODY>
	<TABLE  width="500px" ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
		<TR>
			<TD NOWRAP align=center height=27px valign=top width="25%">
<% if agblnResultFlg <> BUTTON_NONE then		%>
				<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
				onclick="frmUpdate.hidPageHoukou.value=2;if(AskNoKoushin()){frmUpdate.hidPhase.value=2;};frmUpdate.submit();parent.fraTitle.KakuninFlg = false;">
<% end if %>	</TD>
			<td width=50% align=center>
				<table WIDTH="100%" ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=2>
				<tr>
					<td width=100% height=20px align=center bgcolor=<%=MASTER_TABLE_TITLE%>>
					<font color=white>件数：</font>
					<font color=white><STRONG><% = agintTenMenuCnt %></STRONG></font>
					<font color=white>件（<% = aglngRecNum/agintHyojiKensu+1%> / <% = (agintTenMenuCnt+agintHyojiKensu-1)\agintHyojiKensu %>ページ）</FONT></td></tr></table></td>
			<TD NOWRAP align=center height=27px valign=top width="25%">
<% if agblnResultFlg <> BUTTON_NONE then		%>
				<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
				onclick="frmUpdate.hidPageHoukou.value=1;if(AskNoKoushin()){frmUpdate.hidPhase.value=2;};frmUpdate.submit();parent.fraTitle.KakuninFlg = false;">
<% end if %>	
	</TD></TR></TABLE>
	<center>
	<table><tr><td>
		<FORM action="table.asp" method="post" name="frmUpdate" target="_self">
			<INPUT type="hidden" name="hidPageHoukou">
			<INPUT type="hidden" name="hidRecNum" value=<% = aglngRecNum %>>
			<input type="hidden" name="hidHyojiKensu" value=<% = agintHyojiKensu %>>
			<input type="hidden" name="hidGyotaiCd" value="<%=aglngGyotaiCd%>">
			<input type="hidden" name="hidMenuCd" value="<%=aglngMenuCd%>">
			<input type="hidden" name="hidPhase" value="<%=agintPhase%>">
	<%
	
	'結果表示	
	call asMakeHTML
		%>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIdx
%>

</head>

	<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
	bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" width="500px">
	<tr height="20px">
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="46%" nowrap align=left><font color="white">店舗名称</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="18%" nowrap align=right><font color="white">売価</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="18%" nowrap align=right><font color="white">原価</font></td>
		<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="18%" nowrap align=right><font color="white">原価率</font></td>
<%	apintIdx=0	
	Do until apintIdx > agintLoopCnt
%>		<tr bgcolor="<% = MASTER_TABLE_FIELD %>" id="idColorLine">
			<!--店舗名称-->
			<td align="left">
			<a href="javascript:afSendData(<%=apintIdx%>)"><% = agstrTenpoMenuM(1,apintIdx) %></a>
				<input type="hidden" name="hidBaika" value="<%=agstrTenpoMenuM(3,apintIdx)%>">
				<input type="hidden" name="hidGenka" value="<%=agstrTenpoMenuM(4,apintIdx)%>">
				<input type="hidden" name="hidGenkaRate" value="<%=agstrTenpoMenuM(5,apintIdx)%>">
				<input type="hidden" name="hidTenpoCd" value="<%=agstrTenpoMenuM(0,apintIdx)%>">
				<input type="hidden" name="hidTenpoNm" value="<%=agstrTenpoMenuM(1,apintIdx)%>">
				<input type="hidden" name="hidUpdFlg" value="0"></td>
			<!--売価-->
			<td align="right" id="idBaika">				
			<% = formatnumber(agstrTenpoMenuM(3,apintIdx),0,-1,0,-1) %></td>
			<!--原価-->
			<td align="right" id="idGenka">				
			<% = formatnumber(agstrTenpoMenuM(4,apintIdx),0,-1,0,-1) %></td>
			<!--原価率-->
			<td align="right" id="idGenkaRate">				
			<% = formatnumber(agstrTenpoMenuM(5,apintIdx),2,-1,0,-1) %></td>
		</tr>
		<%
		 apintIdx = apintIdx + 1
	Loop
	%>	
		
</table>
		<div id="divHTML"></div></form></td></tr></table>
	<form action="update.asp" method="post" name="frmSend" target="fraUpdate" onsubmit="return false">
		<input type="hidden" name="hidGyotaiCd" value="<%=aglngGyotaiCd%>">
		<input type="hidden" name="hidMenuCd" value="<%=aglngMenuCd%>">
		<input type="hidden" name="hidTenpoCd">
		<input type="hidden" name="hidTenpoNm">
		<input type="hidden" name="hidBaika">
		<input type="hidden" name="hidGenka">
		<input type="hidden" name="hidGenkaRate">
		<input type="hidden" name="hidLineNo">
		<input type="hidden" name="hidCount" value="<%=apintIdx%>">
		<input type="hidden" name="hidPhase" value="2"></form>
	
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
		<input type="hidden" name="hidCommandPhase" value="0"></form>
</body>
<%	
End sub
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
'*  更新履歴　: 2001/07/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "更新が終了しました"
	case 2
		apstrMsg = "店舗マスタが他のユーザにより削除されています"
	case 3
		apstrMsg = "企業コード「" & aglngKigyoCd & "」は、他のユーザによりデータが削除されています"
	case 4
		apstrMsg = "メニューコード「" & aglngMenuCd & "」は、他のユーザによりデータが削除されています"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body onload="frmCommand.submit();frmUpd.submit();parent.fraTitle.KakuninFlg=false;">
		<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
			<input type="hidden" name="hidCommandPhase" value="0"></form>
		<form action="update.asp" method="post" name="frmUpd" target="fraUpdate" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="9"></form>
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

