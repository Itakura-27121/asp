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
	Dim agintComType			'利用区分
	Dim aglngKigyoCd			'企業CD/仕入先CD
	Dim aglngTenpoCd			'店舗CD/営業所CD
	Dim aglngButuCd				'物流ｾﾝﾀｰCD
	Dim aglngShiiresakiCd		'仕入先CD
	Dim aglngDaibunruiCd		'大分類CD
	Dim apstrDaibunruiTbl()		'支店配列
	Dim aplngGinkouShitenCnt
	Dim aplngDaibunruiResult

	Call asMain()

Sub asMain()
	
	agintComType	= Session("wk_ComType")
	
	aglngKigyoCd    = Session("wk_ComCD")

	aglngButuCd     = Request("hidButuCd")
	
	If aglngButuCd  = "NOSELECT" Then 
		aglngButuCd = 0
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
		Exit sub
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
	
	xSql = Empty
	'大分類ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = xSql & " SELECT 企業CD,大分類CD,大分類名称 FROM M_大分類 WHERE "
 	if cint(agintComType)=cint(CON_SIIRE) then
		'仕入先ログイン時
		xSql = xSql & " 企業CD = " 
		xSql = xSql & " (SELECT DISTINCT "
        xSql = xSql & "         M_物流ｾﾝﾀｰ営業所店舗関連.企業CD "
		xSql = xSql & "  FROM   M_物流ｾﾝﾀｰ営業所店舗関連 "
		xSql = xSql & "  WHERE  M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & Session("wk_ComCD") 
        If Session("wk_ComCD") = P_CON_BUTSURYU_SHIIRESAKI_CODE Then
            'Ｅ＆仕入先の場合、物流センター利用企業以外の企業CDは見ない
		    xSql = xSql & " AND M_物流ｾﾝﾀｰ営業所店舗関連.企業CD   = " & P_CON_BUTSURYU_KIGYO_CODE
        End If
		xSql = xSql & " )"	
 	else
		'企業ログイン時
		xSql = xSql & " 企業CD = " & aglngKigyoCd
	end if
	xSql = xSql & " ORDER BY 大分類CD "
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aplngGinkouShitenCnt, apstrDaibunruiTbl, false)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			agintError = 4
			exit function
			Redim apstrDaibunruiTbl(2, 0)
			apstrDaibunruiTbl(0, 0) = 0
			apstrDaibunruiTbl(1, 0) = 0
			apstrDaibunruiTbl(2, 0) = "選択なし"
		Case Else
			Call csOutputLogTxt(Err.Number,"afGetDaibunrui(iframe_daibunrui.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggr380")
			Exit Function
	End Select
	
	'正常終了
	afGetDaibunrui = True
	
End Function
%>

<%
Sub asCreateHTML()

	Dim xIdx

%>
<script language="JavaScript">
<!--//
function asSetValue() {
	var selDai = document.getElementById("selDaibunrui");
	var jDai = 0;
	for (var xIdx=0; xIdx < selDai.options.length; xIdx++){
		if (selDai.options[xIdx].selected && selDai.options[xIdx].value!="NOSELECT") {
			jDai += "," + selDai.options[xIdx].value;
		}
	}
	parent.document.frmKensaku.hidDaibunruiCd.value = jDai
}
//-->
</script>
<html>
<body onload="asSetValue(<%=aglngDaibunruiCd%>);" style="margin:0px; padding:0px;">
<form name="frmDbr">
	<table border="0" cellspacing="0" cellpadding="0" align="left" height="100%" width="100%" bgcolor="<%=GG_TABLE_FIELD%>" style="margin:0px; padding:0px;">
	<tr>
		<td>
			<select id="selDaibunrui" name="selDaibunrui" style="width:450px" onchange="asSetValue();" size="5" multiple>
				<option value="NOSELECT" selected>選択なし</option>
				<%For xIdx = 0 To UBound(apstrDaibunruiTbl, 2)%>	
				<%If CStr(apstrDaibunruiTbl(0, xIdx)) = CStr(aglngDaibunruiCd) Then%>
				<option value="<%=apstrDaibunruiTbl(1, xIdx)%>" selected><%=apstrDaibunruiTbl(2, xIdx)%></option> 
				<%Else%>
				<option value="<%=apstrDaibunruiTbl(1, xIdx)%>"><%=apstrDaibunruiTbl(2, xIdx)%></option>
				<%End If%>
				<%Next%>
			</select>
		</td>
		<input type="hidden" name="hidDaibunruiCd" value="<%=Request("hidDaibunruiCd")%>">
	</tr>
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

	Select Case apintMsgCd
		Case 99
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%= Master_StyleSheet%>">
</head>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
		<font color="red"><strong><%=apstrMsg%></strong></font>
		</center>
	</td>
</tr>
</table>
</body>
</html>
<% 
End Sub
%>

