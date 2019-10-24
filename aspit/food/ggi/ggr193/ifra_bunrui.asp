<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : ifra_bunrui.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 大分類中分類を表示
'*  備考　　    　:
'*  更新履歴      : 2010/05/07 Ver 10.5.7 新規作成  by Iiduka
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</HEAD>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 
-->
</script>
<%
	Dim agstrDateF                  '決算日より求めた月度初日
	Dim aglngSvrKigyoCd				'SVR企業CD(ﾛｸﾞｵﾝ企業)
	Dim agstrSvrUserId				'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)	
	Dim aglngSelKigyoCd				'選択企業CD(選択した店舗の企業CD)
	Dim agintKensakuJyouken         '検索条件
	
    Dim agstrDaiBunruiDataTbl()     '大分類保存配列
    Dim agintDaiBunruiDataCnt       '大分類保存配列・件数
	Dim apstrDaiBunruiResult		'検索結果フラグ
    Dim agstrTyuuBunruiDataTbl()    '中分類保存配列
    Dim agintTyuuBunruiDataCnt      '中分類保存配列・件数
	Dim apstrTyuuBunruiResult		'検索結果フラグ

	call asMain
	'データベース接続解除
	call cfCloseDatabase

sub asMain
'************************************************************************
'*  関数名　  : sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  備考　　　:
'*  更新履歴  : 2010/05/07 Ver 10.5.7 新規作成  by Iiduka
'************************************************************************
Dim xIdx

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	agstrDateF = Request("strDateF")
	aglngSvrKigyoCd = Request("lngSvrKigyoCd")
	agstrSvrUserId = Request("strSvrUserId")
	aglngSelKigyoCd = Request("lngSelKigyoCd")
	agintKensakuJyouken = Request("intKensakuJyouken")
	
	'大分類マスタの情報取得
    if afGetDaiBunrui() = false then exit sub

	'中分類マスタの情報取得
    if afGetTyuuBunrui() = false then exit sub

	'iframe作成
	call asCreateHTML()

end sub
%>
<%
function afGetDaiBunrui()
'************************************************************************
'*  関数名　　: function afGetDaiBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : 2010/05/07 Ver 10.5.7 新規作成  by Iiduka
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetDaiBunrui = false
	
	'大分類マスタからデータ取得
	apstrSQL = " SELECT 企業CD,大分類CD,大分類名称 "
	apstrSQL = apstrSQL & "FROM M_大分類 "
	apstrSQL = apstrSQL & "WHERE 企業CD=" & aglngSelKigyoCd

	apstrDaiBunruiResult = cfMkArraySearchData(apstrSQL,agintDaiBunruiDataCnt,agstrDaiBunruiDataTbl,false)
	select case apstrDaiBunruiResult
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afGetDaiBunrui(ifra_bunrui.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr193")
		exit function
	end select
	
	afGetDaiBunrui = true
	
End function

function afGetTyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetTyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の中分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : 2010/05/07 Ver 10.5.7 新規作成  by Iiduka
'************************************************************************
    Dim apstrSQL				'SQL文
	
	afGetTyuuBunrui = false
	
	'中分類マスタからデータ取得
	if agintDaiBunruiDataCnt <> 0 then
		if Request("selDaiBunrui") <>"" and Request("selDaiBunrui") <>"NOSELECT" then
			apstrSQL = " SELECT 企業CD,中分類CD,中分類名称 "
			apstrSQL = apstrSQL & " FROM M_中分類 "
			apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngSelKigyoCd
			apstrSQL = apstrSQL & " AND 大分類CD=" & Request("selDaiBunrui")
			apstrSQL = apstrSQL & "ORDER BY 1,2 "
		
			apstrTyuuBunruiResult = cfMkArraySearchData(apstrSQL,agintTyuuBunruiDataCnt,agstrTyuuBunruiDataTbl,false)
			select case apstrTyuuBunruiResult
			case SQL_NG
			'エラー
				call asDisplayMsg(99)
				call csOutputLogTxt(err.number, "afGetTyuuBunrui(ifra_bunrui.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","ggr193")
				exit function
			end select
		end if

    end if
    
	afGetTyuuBunrui = true
	
End function
%>
<%
sub asCreateHTML()
'************************************************************************
'*  関数名　　: sub asCreateHTML() 
'*  版数　　　: 001
'*  機能概要　: 詳細HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2010/05/07 Ver 10.5.7 新規作成  by Iiduka
'************************************************************************
Dim xDisabled
Dim xDaiBunrui

if Request("intKensakuJyouken") = "1" then
	xDisabled = ""
else
	xDisabled = "disabled"
end if

if Request("intKensakuJyouken") = "" then
	xDaiBunrui = "NOSELECT"
else
	xDaiBunrui = Request("selDaiBunrui")
end if
%>
<body>
	<form action="ifra_bunrui.asp"  method="POST" name="frmBunrui" onsubmit="return false" target="ifra_Bunrui">
	<table border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GG_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<tr>
<!--食材大分類-->
    <td width='80px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>食材大分類</font></td>
    <td nowrap valign='top' bgcolor=<% = GG_TABLE_FIELD %> colspan="2">
        <select name='selDaiBunrui' style='WIDTH:270px' size='1' <%=xDisabled%> 
            onchange='parent.asSetDBunrui(this.value);frmBunrui.submit();'>
<% call csMakeList(agstrDaibunruiDataTbl,1,2,xDaiBunrui,true,agintDaibunruiDataCnt) %>
        </select></td>
<!--食材中分類-->
    <td width='80px' nowrap bgcolor=<% = GG_TABLE_TITLE %>><font color=white>食材中分類</font></td>
    <td nowrap valign='top' bgcolor=<% = GG_TABLE_FIELD %> colspan="2">
        <select name='selTyuuBunrui' style='WIDTH:270px' size='1' <%=xDisabled%>
			onchange='parent.asSetTBunrui(this.value);'>
<% if agintDaiBunruiDataCnt = 0 then %>
            <option value="NOSELECT">選択なし</option>
<% else %>
	<% call csMakeList(agstrTyuuBunruiDataTbl,1,2,"NOSELECT",true,agintTyuuBunruiDataCnt) %>
<% end if %>
        </select></td>
<%end sub%>
	</tr>
	<input type="hidden" name="strDateF" value="<%=agstrDateF%>">
	<input type="hidden" name="lngSvrKigyoCd" value="<%=aglngSvrKigyoCd%>">
	<input type="hidden" name="strSvrUserId" value="<%=agstrSvrUserId%>">
	<input type="hidden" name="lngSelKigyoCd" value="<%=aglngSelKigyoCd%>">
	<input type="hidden" name="intKensakuJyouken" value="<%=agintKensakuJyouken%>">
	
	</table>
	</form>
</body>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2010/05/08 Ver 10.5.8 新規作成  by Iiduka
'************************************************************************
	%>
	
	<script Language="JavaScript">
	<!--
		parent.location.href="list.asp?hidErrFlg=1&hidMsgNo=<%=apintMsgCd%>";
	-->
	</script>
	<% 

End sub
%>