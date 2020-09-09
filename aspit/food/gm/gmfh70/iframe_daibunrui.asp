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
<link rel="StyleSheet" type="text/css" href="<%= Master_StyleSheet %>">
</head>

<%
    '物流センター利用企業CD
    Const P_CON_BUTSURYU_KIGYO_CODE      = "92005000"
    Const P_CON_BUTSURYU_SHIIRESAKI_CODE = "11101692"
    '変数宣言
	Dim aglngKigyoCd			'企業CD/仕入先CD
	Dim aglngTenpoCd			'店舗CD/営業所CD
	Dim aglngButuCd				'物流ｾﾝﾀｰCD
	Dim aglngDaibunruiCd		'大分類CD
	Dim apstrDaibunruiTbl()		'支店配列
	Dim aplngGinkouShitenCnt
	Dim aplngDaibunruiResult

	Call asMain()

Sub asMain()

	aglngKigyoCd     = Session("wk_ComCD")

	aglngButuCd      = Request("hidButuCd")
	
	If aglngButuCd   = "" Then 
		aglngButuCd  = 0
	End If
	
	aglngDaibunruiCd    = Request("hidDaibunruiCd")
	If aglngDaibunruiCd = "" Then 
		aglngDaibunruiCd = 0
	End If

	if not(cfConnectDatabase) then
		Exit Sub
	End If

	'集計対象店舗/営業所抽出
	If afGetDaibunrui = False Then
		Call asDisplayMsg(99)
	End If

	Call asCreateHTML()
	call cfCloseDatabase
End Sub
%>

<%
Function afGetDaibunrui()
'************************************************************************
'*  関数名　　: function afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 大分類情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: 2011/04/01 Rev 11.4.1 新規作成 by 樋野
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
	Dim xSql
	
	afGetDaibunrui = False
	
	xSql = "SELECT "
	xSql = xSql & "企業CD, "
	xSql = xSql & "大分類CD,"
	xSql = xSql & "大分類名称 "
	xSql = xSql & " FROM M_大分類 "
	select case Session("wk_ComType")
	case   "3"	'企業本部ﾛｸﾞｲﾝ 	
		xSql = xSql & "WHERE M_大分類.企業CD = " & Session("wk_ComCD") 
	case   "2"	'仕入先ﾛｸﾞｲﾝ  	
		If Session("wk_ComCd") = P_CON_BUTSURYU_SHIIRESAKI_CODE Then
            'Ｅ＆仕入先の場合、物流センター利用企業以外の企業CDは見ない
		    xSql = xSql & " WHERE M_大分類.企業CD = " & P_CON_BUTSURYU_KIGYO_CODE
        Else
            xSql = xSql & " WHERE M_大分類.企業CD IN (SELECT DISTINCT 企業CD"
		    xSql = xSql & "                             FROM M_物流ｾﾝﾀｰ営業所店舗関連"
		    xSql = xSql & "                            WHERE 仕入先CD = " & Session("wk_ComCd")
            xSql = xSql & "                          )"
        End If		
	end select
	aplngDaibunruiResult = cfMkArraySearchData(xSql, aplngGinkouShitenCnt, apstrDaibunruiTbl, false)
	Select Case aplngDaibunruiResult
	Case SQL_SUCCESS
	Case SQL_DATA_NONE
		Redim apstrDaibunruiTbl(1, 0)
		apstrDaibunruiTbl(0, 0) = 0
		apstrDaibunruiTbl(1, 0) = 0
		apstrDaibunruiTbl(2, 0) = "選択なし"
	Case Else
		Call csOutputLogtxt(aplngDaibunruiResult, Err.Description & "：" & xSql, "Error", "gmfh70")
		Exit Function
	End Select

	afGetDaibunrui = True
	
	Exit Function
End Function
%>

<%
Sub asCreateHTML()

	Dim xIdx

%>
<script language="JavaScript">
<!--//
function asSetValue(apValue) {
	parent.document.frmKensaku.hidDaibunruiCd.value = apValue;
}
//-->
</script>
<html>
	<body onload="asSetValue(<%=aglngDaibunruiCd%>);" style="margin:0px; padding:0px;">
	<form name="frmDbr">
		<table border="0" cellspacing="0" cellpadding="0" align="left" bgcolor="<%=MASTER_TABLE_FIELD%>"
		 style="width:100%; height:100%; margin:0px; padding:0px;">
		<tr>
			<td>
				<select name="selDaibunrui" style="width:320px" onchange="asSetValue(this.value);" >
					<option value="NOSELECT" selected>選択なし</option>
				<%	For xIdx = 0 To UBound(apstrDaibunruiTbl, 2) %>	
				<%		If CStr(apstrDaibunruiTbl(0, xIdx)) = CStr(aglngDaibunruiCd) Then %>
					<option value="<%=apstrDaibunruiTbl(1, xIdx)%>" selected><%=apstrDaibunruiTbl(2, xIdx)%></option> 
				<%		Else %>
					<option value="<%=apstrDaibunruiTbl(1, xIdx)%>"><%=apstrDaibunruiTbl(2, xIdx)%></option>
				<%		End If %>
				<%	Next %>
				</select>
			</td>
		</tr>
		<input type="hidden" name="hidSDaibunruiCd" value="<%=Request("hidSDaibunruiCd")%>">
		</table>
	</form>
	</body>
</html>
<%
End Sub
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
'*  更新履歴　: 2011/04/01 Rev 11.4.1 新規作成 by 樋野
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<%= Master_StyleSheet %>">
	</head>
	
	<body>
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

