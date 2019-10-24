<%@ Language=VBScript %>
<% Option Explicit %>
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
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>
<script Language="JavaScript">

function ajDel(pjIdx){
	parent.fraMeisai.frmOrder.btnSel[pjIdx].disabled=false;
	frmOrder.hidCheck[pjIdx].value="";
	frmOrder.submit();
}

function ajUpdate(){
	if (frmOrder.hidCheck[5].value=="" || frmOrder.hidCheck[5].value=="99"){
		alert("発注量は省略不可です。発注量を選択してください");
		return false;
	}
	frmOrder.hidPhase.value=1;
	frmOrder.submit();
}
//-->
</script>
<%
	
Dim apintAutoKbn
Dim agstrDispOrder(24)
Dim aglngKigyoCd
Dim agstrDispKomoku(24,2)
Dim agReqIdx

	'定数配列設定
	agstrDispOrder(0)="摘要"
	agstrDispOrder(1)="食材名称【規格】"
	agstrDispOrder(2)="ﾒﾆｭｰ分"
	agstrDispOrder(3)="自動計算分"
	agstrDispOrder(4)="単位"
	agstrDispOrder(5)="発注量"
	agstrDispOrder(6)="発注済量"
	agstrDispOrder(7)="発注単位"
	agstrDispOrder(8)="入数"
	agstrDispOrder(9)="納品日"
	agstrDispOrder(10)="発注方法"
	agstrDispOrder(11)="在庫数"
	agstrDispOrder(12)="発注点"
	agstrDispOrder(13)="定量数"
	agstrDispOrder(14)="適正在庫"
	agstrDispOrder(15)="安全在庫"
	agstrDispOrder(16)="反映期限"
	agstrDispOrder(17)="単価"
	agstrDispOrder(18)="金額"
	agstrDispOrder(19)="前週実績"
	agstrDispOrder(20)="前回発注日"
	agstrDispOrder(21)="前回実績"
	agstrDispOrder(22)="仕入先名"
	agstrDispOrder(23)="大分類名"
	agstrDispOrder(24)="食材ｺｰﾄﾞ"
	
	'メイン処理
	call Main		
	
Sub Main()
'************************************************************************
'*  関数名　　: Main() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/18 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2007/06/26 Revision 7.6.26          by 田村 　摘要項目追加
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xWkIdx
Dim xWkNo
Dim xTempAry(24,1)

	aglngKigyoCd=Session("Wk_ComCd") 
	agReqIdx=Split(request("hidCheck"),",")
	
	if Request("hidPhase")="1" then
	'更新処理
		for xIdx=0 to 24
			if trim(agReqIdx(xIdx))="" then
				agReqIdx(xIdx)=0
			else
				agReqIdx(xIdx)=trim(agReqIdx(xIdx))
			end if
		next
		'更新
		if Not(cfUpdate()) then exit sub
		'終了メッセージ表示
		call asEndHtml
	else
		if request("hidCheck")<>"" then
		'項目設定時
			for xIdx=0 to 24
				xTempAry(xIdx,1)=xIdx
				if trim(agReqIdx(xIdx))="" then
					xTempAry(xIdx,0)=99
				else
					xTempAry(xIdx,0)=trim(agReqIdx(xIdx))
				end if
			next
			for xIdx=0 to 24
				for xIdx2=24 to 1 step -1
				'小さい順に並び替え
					if cint(xTempAry(xIdx2,0))<cint(xTempAry(xIdx2-1,0)) then
						xWkNo=xTempAry(xIdx2,0)
						xTempAry(xIdx2,0)=xTempAry(xIdx2-1,0)
						xTempAry(xIdx2-1,0)=xWkNo
						xWkIdx=xTempAry(xIdx2,1)
						xTempAry(xIdx2,1)=xTempAry(xIdx2-1,1)
						xTempAry(xIdx2-1,1)=xWkIdx
					end if
				next
				agstrDispKomoku(xIdx,0)=agstrDispOrder(xTempAry(xIdx,1))
				agstrDispKomoku(xIdx,1)=xTempAry(xIdx,0)
				agstrDispKomoku(xIdx,2)=xTempAry(xIdx,1)
			next
		else
		'初期表示(項目未選択時)
			erase agstrDispKomoku
		end if
		
		call asEditHtml
		
	end if
		
	
end sub

Sub asEditHtml
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/18 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2007/06/26 Revision 7.6.26          by 田村 　摘要項目追加
'************************************************************************
Dim xIdx
Dim xBunrui

	if Request("radBunrui")<>"1" then
		xBunrui="有り"
	else
		xBunrui="無し"
	end if
%>
<body>

	<form action="update.asp" method="POST" name="frmOrder" target="_self">
	<table width="250px" align="center">
	<tr height="23px" valign="top"><td>
	発注分類：選択なし　<b><font color="red" id="idBunrui"><%=xBunrui%></font></b>
		<input type="hidden" value="<%=Request("radBunrui")%>" name="radBunrui"></td></tr>
	<tr valign="top"><td>
	<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" 
		 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
    <tr height="22px" bgcolor="<% = MASTER_TABLE_TITLE %>"> 
		<td width="120px" nowrap align="center">
			<font color="white">項目</font></td> 
		<td width="50px" nowrap align="center">
			<font color="white">表示順</font></td>
		<td width="45px" nowrap align="center">
			<font color="white">削除</font></td>
	</tr>
	

<%	for xIdx=0 to 24  
		if agstrDispKomoku(xIdx,1)<>"99" and agstrDispKomoku(xIdx,1)<>"" then	%>  
    <tr height="22px" bgcolor=<% = MASTER_TABLE_FIELD %>>
		<td nowrap align="left"><%=agstrDispKomoku(xIdx,0)%></td> 
 		<td nowrap align="right"><%=xIdx+1%>&nbsp;</td>
		<td nowrap align="center">
 			<input type="button" name="btnDel" value="削除" onclick="ajDel(<%=agstrDispKomoku(xIdx,2)%>);"></td></tr>
<%		end if
	next	%>
	</table>
<%	if request("hidCheck")<>"" then
		for xIdx=0 to 24  %>  
		<input type="hidden" name="hidCheck" value="<%=Trim(agReqIdx(xIdx))%>">
<%		next	
	else
		for xIdx=0 to 24  %>  
		<input type="hidden" name="hidCheck" value="">
<%		next	
	end if
%>
	<input type="hidden" name="hidPhase" value="">
	<input type="button" name="btnUpd" value="更新" onclick="ajUpdate();">
	</td></tr>
</table>
 	</form>
</BODY>
</HTML>
<%
end sub
%>

<%
function cfUpdate()
'************************************************************************
'*  関数名　　: cfUpdate() 
'*  版数　　　: 001
'*  機能概要　: 表示目の表示順取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/11 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2007/06/26 Revision 7.6.26          by 田村 　摘要項目,エラーログ,L_ログ追加
'************************************************************************
Dim xIdx
Dim xRcdCount		            'レコード数(OUT)
Dim xTemp					'temp変数
Dim xOrder()
Dim xWkIdx
Dim xWkNo
Dim xCnt
Dim xRcFlg  '検索データ有、無しの判断　１＝無し


on error resume next

	cfUpdate = false
	
	xRcFlg = 0
	
	if cfConnectDatabase = false then	'DB接続
	end if
	
	xStr = "SELECT * FROM M_発注入力項目設定 WHERE 企業CD=" & aglngKigyoCd

	select case cfMkArraySearchData(xStr,xTemp,xOrder,false)
	case SQL_NG
	'エラーログ
	    call csOutputLogTxt(err.number, "afGetDispOrder(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error", "gmfc20")
		call asDispHTML
		'call cfCloseDatabase	'DB接続解除
		exit function
	case SQL_DATA_NONE
	'検索データ無しエラー
		xRcFlg = 1
	case SQL_SUCCESS
		xRcFlg = 0
	end select
	'call cfCloseDatabase	'DB接続解除
	Call csInsLog(1,xStr,xRcdCount,Err.number,Err.description,False)


	if cfConnectDatabase = false then	'DB接続
	end if	
	
	if xRcFlg = 1 then
		xStr = "INSERT INTO M_発注入力項目設定 ("
		xStr = xStr & " 企業CD"
		xStr = xStr & ",摘要"
		xStr = xStr & ",食材名称"
		xStr = xStr & ",ﾒﾆｭｰ分"
		xStr = xStr & ",自動計算分"
		xStr = xStr & ",単位"
		xStr = xStr & ",発注量"
		xStr = xStr & ",発注済量"
		xStr = xStr & ",発注単位"
		xStr = xStr & ",入数"
		xStr = xStr & ",納品日"
		xStr = xStr & ",発注方法"
		xStr = xStr & ",在庫数"
		xStr = xStr & ",発注点"
		xStr = xStr & ",定量数"
		xStr = xStr & ",適正在庫"
		xStr = xStr & ",安全在庫"
		xStr = xStr & ",反映期限"
		xStr = xStr & ",単価"
		xStr = xStr & ",金額"
		xStr = xStr & ",前週実績"
		xStr = xStr & ",前回発注日"
		xStr = xStr & ",前回実績"
		xStr = xStr & ",仕入先名"
		xStr = xStr & ",大分類名"
		xStr = xStr & ",食材ｺｰﾄﾞ"
		xStr = xStr & ",OB選択表示区分"
		xStr = xStr & ",ﾕｰｻﾞID"
		xStr = xStr & ",更新日付)"
		xStr = xStr & " VALUES ("
		xStr = xStr & aglngKigyoCd
		for xIdx=0 to 24
			xStr = xStr & "," & agReqIdx(xIdx)
		next
		xStr = xStr & "," & Request("radBunrui")
		xStr = xStr & ",'" & Session("LogonID") & "'"
		xStr = xStr & ",'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "')"	
		
	else
		
		xStr = "UPDATE M_発注入力項目設定 SET"
		xStr = xStr & " 企業CD =" & aglngKigyoCd
		xStr = xStr & ",摘要 =" & agReqIdx(0)
		xStr = xStr & ",食材名称 =" & agReqIdx(1)
		xStr = xStr & ",ﾒﾆｭｰ分 =" & agReqIdx(2)
		xStr = xStr & ",自動計算分 =" & agReqIdx(3)
		xStr = xStr & ",単位 =" & agReqIdx(4)
		xStr = xStr & ",発注量 =" & agReqIdx(5)
		xStr = xStr & ",発注済量 =" & agReqIdx(6)
		xStr = xStr & ",発注単位 =" & agReqIdx(7)
		xStr = xStr & ",入数 =" & agReqIdx(8)
		xStr = xStr & ",納品日 =" & agReqIdx(9)
		xStr = xStr & ",発注方法 =" & agReqIdx(10)
		xStr = xStr & ",在庫数 =" & agReqIdx(11)
		xStr = xStr & ",発注点 =" & agReqIdx(12)
		xStr = xStr & ",定量数 =" & agReqIdx(13)
		xStr = xStr & ",適正在庫 =" & agReqIdx(14)
		xStr = xStr & ",安全在庫 =" & agReqIdx(15)
		xStr = xStr & ",反映期限 =" & agReqIdx(16)
		xStr = xStr & ",単価 =" & agReqIdx(17)
		xStr = xStr & ",金額 =" & agReqIdx(18)
		xStr = xStr & ",前週実績 =" & agReqIdx(19)
		xStr = xStr & ",前回発注日 =" & agReqIdx(20)
		xStr = xStr & ",前回実績 =" & agReqIdx(21)
		xStr = xStr & ",仕入先名 =" & agReqIdx(22)
		xStr = xStr & ",大分類名 =" & agReqIdx(23)
		xStr = xStr & ",食材ｺｰﾄﾞ =" & agReqIdx(24)
		xStr = xStr & ",OB選択表示区分 = " & Request("radBunrui")
		xStr = xStr & ",ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		xStr = xStr & ",更新日付 ='" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
		xStr = xStr & " where 企業CD = "
		xStr = xStr & aglngKigyoCd
	end if

	objConn.execute xStr,xRcdCount

	if err<>0 then
		Call csInsLog(1,xStr,0,Err.number,Err.description,False)
		call csOutputLogTxt(err.number, "cfUpdate(update.asp):" & err.Description & "【SQL】" & xStr , "Error", "gmfc20")
		call asDispHTML
		call cfCloseDatabase	'DB接続解除
		exit function
	Else
		Call csInsLog(1,xStr,xRcdCount,Err.number,Err.description,False)
	end if
	
	call cfCloseDatabase	'DB接続解除
		
	cfUpdate = true
	
End function
%>

<%
function afSetZeroNull(pSu,pKbn)
'************************************************************************
'*  関数名　　: afSetZeroNull() 
'*  版数　　　: 001
'*  機能概要　: 0→Null(空文字), Null(空文字)→0
'*  引数　　　: pSu：変換対象数, pKbn:0 0→Null 1 Null→0
'*  戻り値　　: 変換後数
'*  備考　　　:
'*  更新履歴　: 2005/08/11 Ver 001 版数を001とする  by 山村
'************************************************************************

	if cint(pKbn)=0 then
		if cstr(pSu)="0" then 
			afSetZeroNull=""
		else
			afSetZeroNull=pSu
		end if
	else
		if cstr(pSu)="" then 
			afSetZeroNull=0
		else
			afSetZeroNull=pSu
		end if
	end if
	
end function
%>


<%
Sub asEndHtml
%>
<body onload="alert('更新が完了いたしました');frmSubmit.submit();">

	<form action="meisai.asp" method="POST" name="frmSubmit" target="fraMeisai">
 	</form>
</BODY>
</HTML>
<%
end sub
%>


<%
Sub asDispHTML()
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: エラー時HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/08/18 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim xMsg

	xMsg="処理がタイムアウトになりました<br>時間をおいて再度実行してください"
%>
<body>
	
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
		<strong><font color="red"><%=xMsg%></font></strong>
	</TD></TR>
	</TABLE>
</body>
</html>
<%
end sub
%>


