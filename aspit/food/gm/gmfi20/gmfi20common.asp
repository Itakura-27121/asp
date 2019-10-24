<%
function asGetCenterNameList(rFlg)
'************************************************************************
'*  関数名　　: asGetKigyouName() 
'*  版数　　　: 001
'*  機能概要　: リストボックス用企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:  xflgas = 0 新規処理　　　= 1 更新処理
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim xResult
Dim xSql

	asGetCenterNameList = false
	if Session("Wk_BrcCd") <> "0" and cstr(rFlg)="0" then
		xSql = ""
	else
		xSql = "SELECT 0,'全物流センター',1 UNION"
	end if
	xSql = xSql & " SELECT "
	xSql = xSql & " 物流ｾﾝﾀｰCD"
	xSql = xSql & ",物流ｾﾝﾀｰ名称,0"
	xSql = xSql & " FROM M_物流ｾﾝﾀｰ "
	xSql = xSql & " WHERE 仕入先CD = " & aplngShiiresakiCd 
	
	if Session("Wk_BrcCd") <> "0" then
		xSql = xSql & " and 物流ｾﾝﾀｰCD IN (SELECT 物流ｾﾝﾀｰCD FROM M_物流ｾﾝﾀｰ営業所関連 WHERE 仕入先CD=" & aplngShiiresakiCd & " AND 営業所CD=" & clng(Session("Wk_BrcCd")) & ")"
	end if

	xSql = xSql & " ORDER BY 3,1"
	
	xResult = cfMkArraySearchData(xSql,apCenterCnt, apstrCenterTbl, false)
	Select Case xResult
	Case SQL_NG
		Call csOutputLogtxt(Err.Number, Err.Description & "：" , "Error", "gmfi20")
		Exit function
	End Select
	
	asGetCenterNameList = true

end function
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
'*  更新履歴　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim apstrMsg
Dim apstrKubun

	select case apintMsgCd
	case 1
		apstrMsg = "取扱商品ｸﾞﾙｰﾌﾟｺｰﾄﾞ「" & aplngGroupCd & "」は、他のユーザにより<br>データが削除されています"
	case 2
		apstrMsg = "登録が終了しました"
	case 3
		apstrMsg = "削除が終了しました"
	case 4
		apstrMsg = "更新が終了しました"
	case 6
		apstrMsg = "取扱商品ｸﾞﾙｰﾌﾟｺｰﾄﾞ「" & aplngGroupCd & "」は登録済みです"
	case 7
		apstrMsg = "取扱商品ｸﾞﾙｰﾌﾟｺｰﾄﾞ「" & agstrSyukeiKamoku & "」は、他のユーザにより<br>データが削除されています"
	case 92
		apstrMsg = "登録に失敗しました"
	case 93
		apstrMsg = "削除に失敗しました"
	case 94
		apstrMsg = "更新に失敗しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください" 		
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
	<% if apintMsgCd = 6 then %>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidGroupCd" value="<% = aplngGroupCd %>">
					<input type="hidden" name="hidGroupName" value="<% = apstrGroupName %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
	<% end if %>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
    	         



