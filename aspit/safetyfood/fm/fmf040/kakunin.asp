<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: マスタメンテのデータ更新を確認
'*  備考　　　　　:
'*  更新履歴　　　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();



-->
</script>
<%

	Dim agstrButtonNM			'フォームボタン名(value)
	dim Txtkigyoumei            '企業名
	Dim apintPhase	'ﾌｪｰｽﾞ
	Dim apstrMsg	'ﾒｯｾｰｼﾞ


	'メイン
	call asMain

Sub asMain()
%>
<body>

<%

	'セッションチェック
	if not cfSessionChk then exit sub

	select case Request("hidPhase")

	case 2
		if asTuikaHTMLchk = false then exit sub
	
		apintPhase = 2

		apstrMsg = "以下の内容を登録しますか？"
		agstrButtonNM = "登録"

	case 4
		apintPhase = 4

		apstrMsg = "以下の内容を削除しますか？"
		agstrButtonNM = "削除"

	case 9
	'更新
		'データチェック
	'if not afKoushinChk then exit sub

		apintPhase = 9

		apstrMsg = "以下の内容を更新しますか？"
		agstrButtonNM = "更新"
	End select
	
	
	if  afTourokuChk = false then exit sub
%>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center"  width="100%">
	<tr align="center">
		<td nowrap align="center">
			<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
			<center><strong><font color="red" ><%=apstrMsg%></font></strong></center>
			<input type="hidden" name="hidPhase" value="<%=apintPhase%>">
			<input type="hidden" name="txtKaiinCd" value="<%= Request("txtKaiinCd")%>">
			<input type="hidden" name="rdoKbn" value="<%= Request("hidrdoKbn") %>">

			<input type="hidden" name="hidcgintFirstidx"value="<%= Request("hidcgintFirstidx") %>">
			<input type="hidden" name="hidcgintSecondidx"value="<%= Request("hidcgintSecondidx") %>">
<%
	call asEditHTML
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	Dim apstrTemp
	dim aglngChkFlg		'チェックフラグ　１＝チェック
	dim agstrKinoNm     '機能名
	dim aglngKinouNo    '機能ナンバー
	dim agIntCotKinou        '機能項目数
	dim agstrkinoukoment   '機能ｺﾒﾝﾄ

	'HTML作成
	%>
	<table width="650px"  CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
 	<tr>
		<td  align="center"  class="tdHead font01" height="28px" width="200px"><font color="white">利用者</font></td>
		<td height="30px" width="50px"></td>
		<%	if clng(Request("TxtRiyouUserNm")) = 1 then  %>
				<td ><label>管理者</label>	
		<%  else  %>
				<td ><label>外食企業本部</label>	
		<%  end if %>		
			<input type="hidden" name="TxtRiyouUserNm" value="<%= Request("TxtRiyouUserNm") %>"></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr height="28px" width="200px">
		<td   align="center" class="tdHead .font01"><font color="white" height="28px" width="200px">企業</font></td>
		<td></td>
		<td    ><label><%= Txtkigyoumei %></label>
			<input type="hidden" name="TxtstrKigyoNm" value="<%= Txtkigyoumei %>"></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr height="28px" width="200px">
		<td  align="center" class="tdHead .font01"><font color="white" height="30px" width="50px">会員様コード</font></td>
		<td></td>
		<td><label><%= Request("TxtlngUserId") %></label>
			<input type="hidden" name="TxtlngUserId" value="<%= Request("TxtlngUserId") %>"></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr height="28px" width="200px">
		<td align="center" class="tdHead .font01"><font color="white">会員様名称</font></td>
		<td></td>
		<td    ><label><%= Request("TxtstrUserNm") %></label>
			<input type="hidden" name="TxtstrUserNm" value="<%= Request("TxtstrUserNm") %>"></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr height="28px" width="200px">
		<td align="center" class="tdHead .font01"><font color="white">パスワード</font></td>
		<td></td>
		<td    ><label><%= Request("TxtstrPasswd") %></label>
			<input type="hidden" name="TxtstrPasswd" value="<%= Request("TxtstrPasswd") %>"></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr height="28px" width="200px">
		<td  align="center" class="tdHead .font01"><font color="white">Ｅメール</font></td>
		<td></td>
		<td  ><label><%= Request("TxtstrMailAddress") %></label>
			<input type="hidden" name="TxtstrMailAddress" value="<%= Request("TxtstrMailAddress") %>"></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr height="28px" width="200px">
		<td  align="center"  class="tdHead .font01"><font color="white">ＩＰアドレス</font></td>
		<td></td>
		<td  ><label><%= Request("TxtstrIPadress") %></label>
			<input type="hidden" name="TxtstrIPadress" value="<%= Request("TxtstrIPadress") %>"></td>
	</tr>
	
	<tr><td height="15px"></td></tr>
	<tr height="28px" width="200px">
			<input type="hidden" name="txtKigyoCd" value="<%= Request("txtKigyoCd") %>"></td>
	
	</tr>
	
	<tr>
	
	
	
	
	
	
	</table>
		
	<p>		
		<table border="1" cellspacing="0" cellpadding="0" align="center" height="23px" width="600px">
		<tr height="27px" class="tdHead font01" ><td border="1" align="center" colspan=3 )>登録メニュー</td></tr>
		<%
		dim aglngCnt
		dim agIngCntsu
		aglngChkFlg = split(Request("hidCheckFlg"),",")
		agstrKinoNm = split(Request("hidKinouName"),",")
		aglngKinouNo = split(Request("hidKinouNo"),",")
		agstrkinoukoment=split(request("hidKinoukoment"),",")
		agIntCotKinou = cint(Request("hidkensakuSu"))
		aglngCnt = 0
		agIngCntsu = 0
		Do until aglngCnt > agIntCotKinou
		
			if cint(aglngChkFlg(aglngCnt)) = 1 then	
				agIngCntsu = agIngCntsu + 1	
				%>
				<tr class="tdData"height="23px" >
				<td  width="200px"  class="tdData"><%= agstrKinoNm(aglngCnt)%>
				<input type="hidden" name="TxtKinouNo" value="<%= aglngKinouNo(aglngCnt)%>"></td>
				
				<td class="tdData"><label><%= agstrkinoukoment(aglngCnt)%></label>　</td>
				</tr>
		
				<%
			end if
			%>
			<input type="hidden" name="hidCheckFlg" value = "<%= aglngChkFlg(aglngCnt) %>" ></font></td>
			<input type="hidden" name="hidKinouNo" value = "<%= aglngKinouNo(aglngCnt) %>" ></font></td>
			<input type="hidden" name="hidKinouName" value = "<%= agstrKinoNm(aglngCnt) %>" ></font></td>
			<%		
			aglngCnt = aglngCnt + 1

		Loop
		
		%>	
		<input type="hidden" name="TxtKinouNoSu" value="<%= aglngCnt%>"></td>
		<input type="hidden" name="TxtKinouNoSuchkon" value="<%= agIngCntsu%>"></td>
	</tr><tr>	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<td align="center">
			<input type="button" value="<%= agstrButtonNM%>" style="HEIGHT: 25px; WIDTH: 100px" onclick="frmKoushin.submit();" id="button1" name="button1"></td>
		<td align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="button2"  name="button2" onclick="if(2==<%= Request("hidPhase") %>){frmKoushin.hidPhase.value=1;}else{frmKoushin.hidPhase.value=5;}"></td>
	</table>
	</form></td></tr>
	</table>
</body>
</html>
<%
End sub
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
dim apUserIdCnt
dim apstrKinouTbl()
dim agstrResultFlg

	afTourokuChk = false
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	
	if clng(Request("txtKigyoCd"))=99999999 then
		
		Txtkigyoumei = "管理者"
		afTourokuChk = true
		exit function
	end if

	
	'データ重複チェック
	xStr ="select 企業CD, 企業名称 from M_企業 where 企業CD = " & clng(Request("txtKigyoCd"))
	


	agstrResultFlg = cfMkArraySearchData(xStr,apUserIdCnt, apstrKinouTbl, false)
	

	Select Case agstrResultFlg
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			Call asDisplayMsg(99)
			Exit function
		case SQL_DATA_NONE
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			Call asDisplayMsg(50)
			Exit function
		
		
	End Select
	
	
	Txtkigyoumei = apstrKinouTbl(1,0)
	afTourokuChk = true
	
	call cfCloseDatabase


end function
%>
<%
function asTuikaHTMLchk()
'************************************************************************
'*  関数名　　: Sub asKoushinHTMLchk() 
'*  版数　　　: 001
'*  機能概要　: ユーザーの重複チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
dim xxx
dim yyy
dim zzz()
	'exit sub 'test
	
	'on error resume next
	asTuikaHTMLchk = false
	
	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit function
	end if
	
	xStr = "SELECT M_ユーザ.ﾕｰｻﾞID FROM M_ユーザ "
	xStr = xStr & " WHERE M_ユーザ.ﾕｰｻﾞID='" & Request("TxtlngUserId") & "' AND M_ユーザ.企業CD=" & Request("txtKigyoCd")
	
	xxx = cfMkArraySearchData(xStr,yyy, zzz, false)


	Select Case xxx
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			Call asDisplayMsg(99)
			Exit function
		case SQL_DATA_NONE
		
			
		case else
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			call asDisplayMsg(11)
			exit function
	end select
	
	
	'SQL文作成
	xStr = "SELECT M_FDBﾕｰｻﾞ.ﾕｰｻﾞID FROM M_FDBﾕｰｻﾞ WHERE M_FDBﾕｰｻﾞ.ﾕｰｻﾞID='" & Request("TxtlngUserId") & "'"  
	
	xxx = cfMkArraySearchData(xStr,yyy, zzz, false)


	Select Case xxx
		Case SQL_NG
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			Call asDisplayMsg(99)
			Exit function
		case SQL_DATA_NONE
		
			
		case else
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "fmf040")
			call asDisplayMsg(7)
			exit function
	end select
	
	
	
	asTuikaHTMLchk = true
end function

%>
<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	afKoushinChk = false
	
	exit function
	
	if not(cfConnectDatabase) then
		call asErrorHTML
		exit function
	end if
	
	'データ削除チェック
	xStr = "select 企業CD from M_企業 where 企業CD = " & Request("txtKigyoCd")
	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
		%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>企業CD「<% = Request("txtKigyoCd") %>」は、ユーザにより<br>
		すでにデータが削除されています</strong></font>
		</center>
		</td></tr></table>
		</body>
		</html>
		<%
	end if
	
	call cfCloseDatabase
	afKoushinChk = true

end function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
%>
<body>
	<center>
	<strong><font color="red">データベースエラー<br>(管理者に問い合わせてください)</font></strong>
	</center>
</body>
</html>
<%
end sub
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
'*  更新履歴　: 2008/11/20 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrMsg
Dim apstrTemp
dim aglngChkFlg		'チェックフラグ　１＝チェック
dim agstrKinoNm     '機能名
dim aglngKinouNo    '機能ナンバー
dim agIntCotKinou        '機能項目数
dim agstrkinoukoment   '機能ｺﾒﾝﾄ
dim aglngCnt
dim agIngCntsu
	select case apintMsgCd
	case 1
		apstrMsg = "企業コード「" & Request("txtKigyoCd") & "」は、他のユーザにより<br>	データが削除されています"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "会員様コード「" & Request("TxtlngUserId") & "」は登録済みです"
	Case 8
		apstrMsg = "マスタが登録されていません"
	Case 9
		apstrMsg = "マスタが登録されていません"
	Case 10
		apstrMsg = "選択されたユーザーは削除されています"
	
	case 11
		apstrMsg = "ユーザコード「" & Request("TxtlngUserId") & "」は登録済みです"	
		'M_ユーザで使用されているコードの場合
	case 50
		apstrMsg = "企業" & Request("txtKigyoCd") & "　は、削除されています"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%= GD_StyleSheet %>">
	</head>
	
	<body >
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" >
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
			<table border="0" cellspacing="0" cellpadding="0" align="center" height="200px" width="600px">
			<tr>　</tr>
			</table>
			<table border="0" cellspacing="0" cellpadding="0" align="center" height="80px" width="600px">
		    <tr align="center"><td >
				<font color="red"><strong><%=apstrMsg%></strong></font>
			</td></tr>
			
			<tr><td align="center">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" id="button2"  name="button2" onclick="if(2==<%= Request("hidPhase") %>){frmKoushin.hidPhase.value=1;}else{frmKoushin.hidPhase.value=5;}">
			</td></tr>
			</table>
				<input type="hidden" name="hidPhase" value="<%=apintPhase%>">
				<input type="hidden" name="txtKaiinCd" value="<%= Request("txtKaiinCd")%>">
				<input type="hidden" name="rdoKbn" value="<%= Request("hidrdoKbn") %>">

				<input type="hidden" name="hidcgintFirstidx"value="<%= Request("hidcgintFirstidx") %>">
				<input type="hidden" name="hidcgintSecondidx"value="<%= Request("hidcgintSecondidx") %>">
					
				<input type="hidden" name="TxtRiyouUserNm" value="<%= Request("TxtRiyouUserNm") %>">
				<input type="hidden" name="TxtstrKigyoNm" value="<%= Txtkigyoumei %>"></td>
				<input type="hidden" name="TxtlngUserId" value="<%= Request("TxtlngUserId") %>"></td>
				<input type="hidden" name="TxtstrUserNm" value="<%= Request("TxtstrUserNm") %>"></td>
				<input type="hidden" name="TxtstrPasswd" value="<%= Request("TxtstrPasswd") %>"></td>
				<input type="hidden" name="TxtstrMailAddress" value="<%= Request("TxtstrMailAddress") %>"></td>
				<input type="hidden" name="TxtstrIPadress" value="<%= Request("TxtstrIPadress") %>"></td>
				<input type="hidden" name="txtKigyoCd" value="<%= Request("txtKigyoCd") %>"></td>
				<%
				aglngChkFlg = split(Request("hidCheckFlg"),",")
				agstrKinoNm = split(Request("hidKinouName"),",")
				aglngKinouNo = split(Request("hidKinouNo"),",")
				agstrkinoukoment=split(request("hidKinoukoment"),",")
				agIntCotKinou = cint(Request("hidkensakuSu"))
				aglngCnt = 0
				agIngCntsu = 0
				Do until aglngCnt > agIntCotKinou
		
					if cint(aglngChkFlg(aglngCnt)) = 1 then	
						agIngCntsu = agIngCntsu + 1	
						%>
						<input type="hidden" name="TxtKinouNo" value="<%= aglngKinouNo(aglngCnt)%>"></td>
						<%
					end if
					%>
					<input type="hidden" name="hidCheckFlg" value = "<%= aglngChkFlg(aglngCnt) %>" ></font></td>
					<input type="hidden" name="hidKinouNo" value = "<%= aglngKinouNo(aglngCnt) %>" ></font></td>
					<input type="hidden" name="hidKinouName" value = "<%= agstrKinoNm(aglngCnt) %>" ></font></td>
					<%		
					aglngCnt = aglngCnt + 1

				Loop
				%>
				<input type="hidden" name="TxtKinouNoSu" value="<%= aglngCnt%>"></td>
				<input type="hidden" name="TxtKinouNoSuchkon" value="<%= agIngCntsu%>"></td>
			
			</form>
		</table>
	</body>
			
	</html>
	
	<% 

End sub
%>