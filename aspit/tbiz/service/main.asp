<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../food/common/putlog.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/const.asp"-->
<!--#INCLUDE FILE="../../TBiz/common/quaritycommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : service/main.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 申し込み画面を表示
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴      : 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内機能追加  by 大庭
'*  更新履歴　	  : 2009/10/23 Rev 9.10.23	コメント追加	by Seike
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../../TBiz/common/ss_tbiz.css">
<script Language="JavaScript">
<!--
history.forward();

//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm,vFlg)
{
	vImg.src="../image/" + vNm + vFlg + ".gif"
}

-->
</script>
</head>
<%
	Dim apstrKensa()
	Dim apintKensaCnt
	Dim apstrSonota()
	Dim apintSonotaCnt
	Dim apstrSysDate
	Dim apstrSessionId
	Dim apintShinkiFlg 
	
	Dim apstrComment
	Dim apstrTopics()
	Dim apintTopicsCnt

	Dim apintKensaRenban
	Dim apintSonotaRenban
	
	CONST CON_CHUCD = 0
	CONST CON_CHUNM = 1
	'CONST CON_CHUFILEPATH = 2
	CONST CON_CHUFILENM = 2
	CONST CON_SYOCD = 3
	CONST CON_SYONM = 4
	CONST CON_SYONISSU = 5
	CONST CON_SYORYOKIN = 6 
	CONST CON_SYORYOKINHOSOKU = 7 
	'CONST CON_SYOFILEPATH = 9
	CONST CON_SYOFILENM = 8
	CONST CON_DAICD = 9
	CONST CON_DAINM = 10	
	CONST CON_CHECKED = 11	
	CONST CON_HIDVALUE = 12	
	CONST CON_SYOHINNM = 13
	CONST CON_MAKER = 14
	CONST CON_BIKO = 15
	CONST CON_SIRYOJOTAI = 16
	CONST CON_SIRYOHENKYAKU = 17 
	CONST CON_YOBO = 13

	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase

	if request("hidSysDate") <> "" then
		apstrSysDate = request("hidSysDate")
		apintShinkiFlg=0		
	else	
		apstrSysDate = cfSetDateTime()
		apintShinkiFlg=1
	end if
	apstrSessionId = session.SessionID 
	
	if trim(request("hidLogoutFlg"))="1" then'ログアウト時
		SESSION("SesCustomerCd")=""
		SESSION("SesCustomerComNm")=""
		SESSION("SesCustomerNm")=""
	else
		if trim(request("hidLoginCustomerCd")) <> "" then
			SESSION("SesCustomerCd")=request("hidLoginCustomerCd")
			SESSION("SesCustomerComNm")=request("hidLoginCustomerComNm")	
			SESSION("SesCustomerNm")=request("hidLoginCustomerNm")	
		end if
	end if	
	
	'ワーク登録
	select case cstr(request("hidWorkFlg"))
	case GCON_MAIN
		'商品・明細情報登録
		if cfInsMainData() = false then
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit sub
		end if
	end select
	
	'連番取得
	if afGetRenban() = false then
		exit sub
	end if
	
	'品質管理大分類・中分類・小分類取得
	if afGetBunrui() = false then
		exit sub
	end if
	
	'トピックスHTML（初回のみ）
	if apintShinkiFlg = 1 then
		if afGetTopics() = false then
			exit sub
		end if
	end if		
	
	'HTML作成
	call asEditHtml

	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afGetBunrui()
'************************************************************************
'*  関数名　　: afGetBunrui() 
'*  機能概要　: 分類取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4	新規作成  by 大庭
'*  更新履歴　: 2009/10/23 Rev 9.10.23	コメント追加	by Seike
'************************************************************************
Dim xSql
Dim xResult 
Dim xIdx

	afGetBunrui = false
		
	'検査サービス抽出
	xSql = "select M_中.中分類CD,M_中.中分類名,isnull(M_中.ﾌｧｲﾙ名,''),"
	xSql = xSql & " M_小.小分類CD,M_小.小分類名,M_小.検査日数,"
	xSql = xSql & " M_小.料金,M_小.料金補足,isnull(M_小.ﾌｧｲﾙ名,''),"
	xSql = xSql & " M_大.大分類CD,M_大.大分類名"
	if trim(request("hidModFlg"))="1" and trim(request("hidKensaFlg")) = GCON_KENSAFLG_KENSA then
		xSql = xSql & ",case when WBZ_明細.小分類CD is null then '' else 'checked' end as 小分類選択ﾌﾗｸﾞ "
		xSql = xSql & ",case when WBZ_明細.小分類CD is null then 0 else WBZ_明細.小分類CD end as hidKensa "
		xSql = xSql & ",WBZ_商品.商品名"
		xSql = xSql & ",WBZ_商品.ﾒｰｶｰ"
		xSql = xSql & ",WBZ_商品.備考"
		xSql = xSql & ",WBZ_商品.試料状態"
		xSql = xSql & ",WBZ_商品.試料返却"
	else
		xSql = xSql & ",'' as 小分類選択ﾌﾗｸﾞ,0 as hidKensa,'' as 商品名,'' as ﾒｰｶｰ,'' as 備考,'' as 試料状態,'' as 試料返却 "
	end if
	xSql = xSql & " from  M_品質管理大分類 as M_大"
	xSql = xSql & " inner join M_品質管理中分類 as M_中"
	xSql = xSql & "   on  M_大.大分類CD=M_中.大分類CD"
	xSql = xSql & " inner join M_品質管理小分類 as M_小"
	xSql = xSql & "   on  M_中.大分類CD=M_小.大分類CD"
	xSql = xSql & "   and M_中.中分類CD=M_小.中分類CD "	

	if trim(request("hidModFlg"))="1" and trim(request("hidKensaFlg")) = GCON_KENSAFLG_KENSA then
		xSql = xSql & "left join "
		xSql = xSql & " (select * from WBZ_品質管理依頼明細"
		xSql = xSql & "   where SESSIONID='" & apstrSessionId & "' and 作成日時='" & apstrSysDate & "' "
		xSql = xSql & "     and 検査ﾌﾗｸﾞ=" & request("hidKensaFlg") 
		xSql = xSql & "     and 連番=" & request("hidKensaRenban") 	
		xSql = xSql & " ) WBZ_明細"
		xSql = xSql & "  on M_小.小分類CD=WBZ_明細.小分類CD "
		xSql = xSql & "left join "
		xSql = xSql & " (select * from WBZ_品質管理依頼商品"
		xSql = xSql & "   where SESSIONID='" & apstrSessionId & "' "
		xSql = xSql & "     and 作成日時='" & apstrSysDate & "' "
		xSql = xSql & "     and 検査ﾌﾗｸﾞ=" & request("hidKensaFlg") 
		xSql = xSql & "     and 連番=" & request("hidKensaRenban") 	
		xSql = xSql & " ) WBZ_商品"
		xSql = xSql & "  on  WBZ_商品.SESSIONID='" & apstrSessionId & "' "
		xSql = xSql & "  and WBZ_商品.作成日時='" & apstrSysDate & "' "
		xSql = xSql & "  and WBZ_商品.検査ﾌﾗｸﾞ=" & request("hidKensaFlg") 
		xSql = xSql & "  and WBZ_商品.連番=" & request("hidKensaRenban") 
	end if
	xSql = xSql & " where M_大.削除ﾌﾗｸﾞ=0"
	xSql = xSql & "   and M_中.削除ﾌﾗｸﾞ=0"
	xSql = xSql & "   and M_小.削除ﾌﾗｸﾞ=0"		
	xSql = xSql & "   and M_大.大分類CD=" & GCON_KENSA
	xSql = xSql & " order by M_大.大分類CD,M_中.中分類CD, M_小.小分類CD"	
	Select Case cfMkArraySearchData(xSql,apintKensaCnt,apstrKensa,false)
	case SQL_NG
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		call csOutputLogTxt(err.number, "afGetBunrui(main.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function
	case SQL_DATA_NONE
		call asEditErrorHtml("マスタが登録されていません（管理者にお問い合わせください）")
		exit function
	case SQL_SUCCESS

	end select

	'その他サービス抽出		
	xSql = "select M_中.中分類CD,M_中.中分類名,isnull(M_中.ﾌｧｲﾙ名,''),"
	xSql = xSql & " M_小.小分類CD,M_小.小分類名,M_小.検査日数,"
	xSql = xSql & " M_小.料金,M_小.料金補足,isnull(M_小.ﾌｧｲﾙ名,''),"
	xSql = xSql & " M_大.大分類CD,M_大.大分類名"
	if trim(request("hidModFlg"))="1" and trim(request("hidKensaFlg")) = GCON_KENSAFLG_SONOTA then
		xSql = xSql & ",case when WBZ_明細.小分類CD is null then '' else 'checked' end as 小分類選択ﾌﾗｸﾞ "
		xSql = xSql & ",case when WBZ_明細.小分類CD is null then 0 else WBZ_明細.小分類CD end as hidSonota "
		xSql = xSql & ",WBZ_商品.要望内容 "
	else
		xSql = xSql & ",'' as 小分類選択ﾌﾗｸﾞ,0 as hidSonota,'' as 要望内容 "
	end if
	'■Rev9.10.23	add-sta■
	xSql = xSql & " ,M_大.コメント "
	'■by Seike		add-end■
	xSql = xSql & " from  M_品質管理大分類 as M_大"
	xSql = xSql & " inner join M_品質管理中分類 as M_中"
	xSql = xSql & "   on  M_大.大分類CD=M_中.大分類CD"
	xSql = xSql & " inner join M_品質管理小分類 as M_小"
	xSql = xSql & "   on  M_中.大分類CD=M_小.大分類CD"
	xSql = xSql & "   and M_中.中分類CD=M_小.中分類CD "	
	if trim(request("hidModFlg"))="1" and trim(request("hidKensaFlg")) = GCON_KENSAFLG_SONOTA then
		xSql = xSql & "left join "
		xSql = xSql & " (select * from WBZ_品質管理依頼明細"
		xSql = xSql & "   where SESSIONID='" & apstrSessionId & "' and 作成日時='" & apstrSysDate & "' "
		xSql = xSql & "     and 検査ﾌﾗｸﾞ=" & request("hidKensaFlg") 
		xSql = xSql & "     and 連番=" & request("hidSonotaRenban") 	
		xSql = xSql & " ) WBZ_明細"
		xSql = xSql & "  on M_小.小分類CD=WBZ_明細.小分類CD "
		xSql = xSql & "left join "
		xSql = xSql & " (select * from WBZ_品質管理依頼商品"
		xSql = xSql & "   where SESSIONID='" & apstrSessionId & "' "
		xSql = xSql & "     and 作成日時='" & apstrSysDate & "' "
		xSql = xSql & "     and 検査ﾌﾗｸﾞ=" & request("hidKensaFlg") 
		xSql = xSql & "     and 連番=" & request("hidSonotaRenban") 	
		xSql = xSql & " ) WBZ_商品"
		xSql = xSql & "  on  WBZ_商品.SESSIONID='" & apstrSessionId & "' "
		xSql = xSql & "  and WBZ_商品.作成日時='" & apstrSysDate & "' "
		xSql = xSql & "  and WBZ_商品.検査ﾌﾗｸﾞ=" & request("hidKensaFlg") 
		xSql = xSql & "  and WBZ_商品.連番=" & request("hidSonotaRenban") 	
	end if
	xSql = xSql & " where M_大.削除ﾌﾗｸﾞ=0"
	xSql = xSql & "   and M_中.削除ﾌﾗｸﾞ=0"
	xSql = xSql & "   and M_小.削除ﾌﾗｸﾞ=0"		
	xSql = xSql & "   and M_大.大分類CD<>" & GCON_KENSA
	xSql = xSql & " order by M_大.大分類CD,M_中.中分類CD, M_小.小分類CD"	
			
	Select Case cfMkArraySearchData(xSql,apintSonotaCnt,apstrSonota,false)
	case SQL_NG
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		call csOutputLogTxt(err.number, "afGetBunrui(main.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function
	case SQL_DATA_NONE
		call asEditErrorHtml("マスタが登録されていません（管理者にお問い合わせください）")
		exit function
	case SQL_SUCCESS

	end select


	afGetBunrui = true

end function
%>
<%
function afGetRenban()
'************************************************************************
'*  関数名　　: afGetRenban() 
'*  機能概要　: 連番取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xTemp() 
Dim xCnt

	afGetRenban = false

	'検査サービス
	if trim(request("hidModFlg"))="1" and trim(request("hidKensaFlg")) = GCON_KENSAFLG_KENSA then 		
		'更新モード時
		apintKensaRenban  = request("hidKensaRenban")	
	else
		'新規・追加時
		xSql = "select isnull(max(連番),0) + 1 from WBZ_品質管理依頼商品 "
		xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
		xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
		xSql = xSql & "  and 検査ﾌﾗｸﾞ=" & GCON_KENSAFLG_KENSA
			
		Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
		case SQL_NG
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			call csOutputLogTxt(err.number, "afGetRenban(main.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
			exit function
		case SQL_SUCCESS
			apintKensaRenban = xTemp(0,0)
		end select
	end if
	
	'その他サービス
	if trim(request("hidModFlg"))="1" and trim(request("hidKensaFlg")) = GCON_KENSAFLG_SONOTA then 
		'更新モード時		
		apintSonotaRenban = request("hidSonotaRenban")
	else
		'新規・追加時	
		xSql = "select isnull(max(連番),0) + 1 from WBZ_品質管理依頼商品 "
		xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
		xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
		xSql = xSql & "  and 検査ﾌﾗｸﾞ=" & GCON_KENSAFLG_SONOTA 
			
		Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
		case SQL_NG
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			call csOutputLogTxt(err.number, "afGetRenban(main.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
			exit function
		case SQL_SUCCESS
			apintSonotaRenban = xTemp(0,0)
		end select
	end if
	
	
	afGetRenban = true

end function
%>

<%
function afGetTopics()
'************************************************************************
'*  関数名　　: afGetTopics() 
'*  機能概要　: TOPICS取得、ｾﾐﾅｰ取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'*  更新履歴  : 2009/05/11 Rev 9.5.11 ｾﾐﾅｰ案内追加  by 大庭
'************************************************************************
Dim xSql
Dim xTemp() 
Dim xCnt

	afGetTopics = false

	'ｺﾒﾝﾄ取得
	xSql = "select ｺﾒﾝﾄ from BZ_品質管理ｺﾒﾝﾄ"
	xSql = xSql & " where 表示開始日<='" & left(apstrSysDate,10) & "'"
	xSql = xSql & " and (表示終了日 >= '" & left(apstrSysDate,10) & "' or  isnull(表示終了日,'')='') "
	xSql = xSql & " and 表示ﾌﾗｸﾞ=1"
			
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		call csOutputLogTxt(err.number, "afGetTopics(main.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function
	case SQL_DATA_NONE
		apstrComment = ""		
	case SQL_SUCCESS
		apstrComment = xTemp(0,0)
	end select

	'Topics取得
	xSql = "select 日付 + '&nbsp;&nbsp;' + ﾄﾋﾟｯｸｽ from BZ_品質管理ﾄﾋﾟｯｸｽ"
	xSql = xSql & " where 表示開始日<='" & left(apstrSysDate,10) & "'"
	xSql = xSql & "   and (表示終了日 >= '" & left(apstrSysDate,10) & "' or isnull(表示終了日,'')='') "
	xSql = xSql & "   and 表示ﾌﾗｸﾞ=1"
	xSql = xSql & " order by 日付 desc"
			
	Select Case cfMkArraySearchData(xSql,apintTopicsCnt,apstrTopics,false)
	case SQL_NG
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		call csOutputLogTxt(err.number, "afGetTopics(main.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function
	case SQL_DATA_NONE	
	case SQL_SUCCESS
	end select
		
	afGetTopics = true

end function
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
%>
<body>
<form action="" method="POST" name="frmService" target="fraContent" onsubmit="return false">
<%if SESSION("SesCustomerCd")<>"" then%>
<div id="Layer_Content" style="position:relative; width:100%; height:30px; z-index:1; left: 0px; top: 0px;bottom:100px;overflow:auto;">
	<table width="100%" bgcolor="#D7FFF5"><tr><td align="right" class="fontSuccess">
	<%=SESSION("SesCustomerComNm")%>&nbsp;<%=SESSION("SesCustomerNm")%>様&nbsp;入力中　
	<input type="button" name="btnLogout" value="ログアウト" onclick="frmLogout.submit();">&nbsp;&nbsp;</td></tr></table>
</div>
<div id="Layer_Content" style="position:relative; width:100%; height:84%; z-index:1; left: 0px; top: 0px;bottom:100px;overflow:auto;">
<%else%>
<div id="Layer_Content" style="position:relative; width:100%; height:90%; z-index:1; left: 0px; top: 0px;bottom:100px;overflow:auto;">
<%end if%>
<%	
	
	'トピックスHTML（初回のみ）
	if apintShinkiFlg = 1 then
		call asEditTopicsHtml
	end if			
	'検査サービスHTML
	call asEditKensaHtml
	'その他サービスHTML
	call asEditSonotaHtml
		
%>
</div>
<div id="Layer_Content" style="position:absolute; width:100%; z-index:2; left: 10px;bottom:0px">
<table width="100%">
	<tr valign="bottom">
		<td width="30px"></td>
		<td>
			<img id="imgReset" src="../image/btnReset.gif" width="100px" height="25px" style="cursor: pointer"
		    onMouseOver="asjMouseEvent(imgReset,'btnReset','On')" onMouseOut="asjMouseEvent(imgReset,'btnReset','')"
			onclick="reset()"></td>
		<td align="right" width="100px">
			<a onclick="afjClkAdd()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgAdd,'btnAdd','On')" onMouseOut="asjMouseEvent(imgAdd,'btnAdd','')">
				<img id="imgAdd" src="../image/btnAdd.gif" width="120px" height="35px">
			</a>
		</td>
		<td align="right" width="100px">
<%if trim(request("hidModFlg"))="" then%>		
			<a onclick="afjClkNext('customer.asp')" style="cursor: pointer" 
			onMouseOver="asjMouseEvent(imgToCustomer,'btnToCustomer','On')" onMouseOut="asjMouseEvent(imgToCustomer,'btnToCustomer','')">
				<img id="imgToCustomer" src="../image/btnToCustomer.gif" width="120px" height="35px">
			</a>
<%else%>				
			<a onclick="afjClkNext('check.asp')" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgUpdate,'btnUpdate','On')" onMouseOut="asjMouseEvent(imgUpdate,'btnUpdate','')">
				<img id="imgUpdate" src="../image/btnUpdate.gif" width="120px" height="35px">
			</a>
			<input type="hidden" name="hidModFlg" value="2">
<%end if%>
		</td>
	</tr>
</table>
</div>

	<input type="hidden" name="hidWorkFlg" value="<%=GCON_MAIN%>">
	<input type="hidden" name="hidSysDate" value="<%=apstrSysDate%>">
	<input type="hidden" name="hidKensaRenban" value="<%=apintKensaRenban%>">
	<input type="hidden" name="hidSonotaRenban" value="<%=apintSonotaRenban%>">
	<input type="hidden" name="hidZenkai" value="0">
</form>
<form action="main.asp" method="POST" name="frmLogout" target="fraContent" onsubmit="return false">
	<input type="hidden" name="hidLogoutFlg" value="1">
</form>
<%'詳細ポップアップ用FORM%>
<form action="detail.asp" method="POST" name="frmDetail" target="subWin" onsubmit="return false">
	<input type="hidden" name="hidDaiCd" value="">
	<input type="hidden" name="hidChuCd" value="">
	<input type="hidden" name="hidSyoCd" value="">
	<input type="hidden" name="hidNm" value="">	
	<input type="hidden" name="hidType" value="">
</form>
<script Language="JavaScript">
<!--
//お客様情報へボタン押下時処理
function afjClkNext(vAction){
	
	if (afjCheck()==false){return false;}

	frmService.action=vAction
	frmService.submit()
}
//追加ボタン押下時処理
function afjClkAdd(){
	
	if (afjCheck()==false){return false;}

	frmService.action="main.asp"
	frmService.submit()
}
//前回情報ボタン押下時処理
function afjClkZenkai(){
	frmService.hidZenkai.value="1"
	frmService.action="customer.asp"
	frmService.submit()
}
//入力チェック
function afjCheck(){
	var xKensaFlg
	var xSonotaFlg
	
	//検査にチェックがあるか
	xKensaFlg =0
	for (xIdx = 0; xIdx<frmService.chkKensa.length; xIdx++){
		if (frmService.chkKensa[xIdx].checked==true){
			xKensaFlg=1
		}	
	}
	if (xKensaFlg==1){
		//検査チェックあり→商品入力チェック
		if (csFuncIsBlank(frmService.txtSyohinNm,"商品名")==false){return false};
		if (csFuncChkLength(frmService.txtSyohinNm,100)==false){return false};
		if (csFuncIsBlank(frmService.txtMaker,"メーカー名")==false){return false};
		if (csFuncChkLength(frmService.txtMaker,100)==false){return false};	
		if (csFuncChkLength(frmService.txtBiko,100)==false){return false};	
	}else{
		//検査チェックなし→商品が入力されている場合はエラー
		if (frmService.txtSyohinNm.value.replace("　", "").replace(" ","")!=""){
			alert("検査サービス項目にチェック入れてください。");return false;
		}
	}	
	//その他にチェックがあるか
	xSonotaFlg =0	
	for (xIdx = 0; xIdx<frmService.chkSonota.length; xIdx++){
		if (frmService.chkSonota[xIdx].checked==true){
			xSonotaFlg=1
		}	
	}
	if (csFuncChkLength(frmService.txtYobo,200)==false){return false};

	//if (xKensaFlg==0 && xSonotaFlg==0){
	//	alert("お申し込み内容を入力してください。");return false;
	//}

	return true;
}


var subWin;
//詳細画面ﾎﾟｯﾌﾟｱｯﾌﾟ
function afjDetailPopUp(vNm,vType,vDaiCd,vChuCd,vSyoCd){
	
	frmDetail.hidNm.value=vNm;
	frmDetail.hidType.value=vType;
	frmDetail.hidDaiCd.value=vDaiCd;
	frmDetail.hidChuCd.value=vChuCd;
	frmDetail.hidSyoCd.value=vSyoCd;		

	if (vType=='PDF' || vType=='JPG' || vType=='GIF'){
		//画像系ﾎﾟｯﾌﾟｱｯﾌﾟ
		asjCloseWindow();	
		var option
		option = 'width=850,status=0,resizable=1';
		option = option + ',toolbar=0,scrollbars=1';
		option = option + ',location=0,menubar=0,directories=0';

		subWin = window.open('','subWin',option);
		frmDetail.target="subWin"
	}else{
		//画像以外ダウンロード
		frmDetail.target="_self"
	}
	frmDetail.submit();
}

//サブウィンドウクローズ
function asjCloseWindow(){
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}	
}

<% 
call csFuncIsBlank 
call csFuncChkLength
call csFuncToHankaku
call csFuncIsNumeric2

%>

//-->
</script>
<%'JAVA SCRIPT
call cfChgStrToNum
call cfFormatNumber
%>
</body>
</html>
<%
end sub
%>
<%
sub asEditTopicsHtml()
'************************************************************************
'*  関数名　　: asEditTopicsHtml() 
'*  機能概要　: トピックス・セミナー案内表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
%>
<!--TOPICS-->
<table height="10px">
	<tr>
		<td><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">Topics</td>
	</tr>
</table>
<table height="100px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="95%" bgcolor="#FFFF8E" CELLPADDING="10" style="border:1px solid orange;border-spacing:5px; cellspacing:0; cellpadding:10;">
	<tr><td>		
		<table width="100%" height="20px" bgcolor="white" style="border:1px solid darkgray;">
			<tr><td><%=apstrComment%></td></tr>
		</table>
		<table height="10px"><tr><td></td></tr></table>
		<select name="selTopics" size="3" style="width:100%">
			<%call csMakeList(apstrTopics,0,0,"",false,apintTopicsCnt)%>
		</select>		
	</td></tr>
</table>
<table height="20px"><tr><td></td></tr></table><%'横ブランク%>
<%
end sub
%>
<%
sub asEditKensaHtml()
'************************************************************************
'*  関数名　　: asEditKensaHtml() 
'*  機能概要　: 検査サービス表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xOldChuCd
Dim xOldDaiCd

%>
<!--検査サービス-->
<a name="kensa"></a>
<table width="100%">
	<tr>
		<td><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">検査サービスお申し込みフォーム</td>
	</tr>
	<tr height="40px" valign="bottom" align="left">
		<td></td>
		<td class="fontComment">検査サービスを依頼する商品名を入力し、実施する検査項目にチェックをいれてください。<br>
		<hr width="100%" color="darkgray" style="border-style : dotted;">
		</td>
	</tr>	
</table>

<table height="100px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="95%" 　>
	<tr height="20px" valign="bottom">
		<td class="fontSubTitle">◆ご依頼内容・検査内容</td>
		<%if trim(request("hidModFlg"))="" then%>
		<!--前回入力情報-->
		<td align="right">
			<a onMouseOver="asjMouseEvent(imgZenkai,'btnZenkai','On')" onMouseOut="asjMouseEvent(imgZenkai,'btnZenkai','')" style="cursor: pointer">
				<img id="imgZenkai" src="../image/btnZenkai.gif" width="120px" height="35px" onClick="afjClkZenkai()">
			</a>
		</td>
		<%end if%>
	</tr>	
</table>
<table width="95%" class="tblBase">
	<tr class="tblBase">
		<td class="tdHeadBlue" width="180px">商品名</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=95%" name="txtSyohinNm" value="<%=apstrKensa(CON_SYOHINNM,0)%>" maxlength="100">
		</td>
	</tr>	
	<tr class="tblBase">
		<td class="tdHeadBlue" width="180px">メーカー</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=95%" name="txtMaker" value="<%=apstrKensa(CON_MAKER,0)%>" maxlength="100">
		</td>
	</tr>
	<tr class="tblBase">
		<td class="tdHeadBlue" width="180px">備考<br><a style="FONT-SIZE=8pt">（消費賞味期限・LOT・製造日 等）</a></td>
		<td class="tdFieldBlue">
			<textarea name="txtBiko" style="width=95%;height=50px" maxlength="100"><%=apstrKensa(CON_BIKO,0)%></textarea>
		</td>
	</tr>
	<tr class="tblBase">
		<td class="tdHeadBlue" width="180px">試料状態</td>
		<td class="tdFieldBlue">
			<%select case apstrKensa(CON_SIRYOJOTAI,0)%>
			<%case "冷蔵"%>
			<input type="radio" value="常温" name="rdoSiryoJyotai">常温
			<input type="radio" value="冷蔵" name="rdoSiryoJyotai" checked>冷蔵
			<input type="radio" value="冷凍" name="rdoSiryoJyotai">冷凍
			<%case "冷凍"%>
			<input type="radio" value="常温" name="rdoSiryoJyotai">常温
			<input type="radio" value="冷蔵" name="rdoSiryoJyotai">冷蔵
			<input type="radio" value="冷凍" name="rdoSiryoJyotai" checked>冷凍
			<%case else%>
			<input type="radio" value="常温" name="rdoSiryoJyotai" checked>常温
			<input type="radio" value="冷蔵" name="rdoSiryoJyotai">冷蔵
			<input type="radio" value="冷凍" name="rdoSiryoJyotai">冷凍			
			<%end select%>
		</td>
	</tr>
	<tr class="tblBase">
		<td class="tdHeadBlue" width="180px">試料返却</td>
		<td class="tdFieldBlue">
			<%select case apstrKensa(CON_SIRYOHENKYAKU,0)%>
			<%case"要"%>
			<input type="radio" value="要"   name="rdoSiryoHenkyaku" checked>要
			<input type="radio" value="不要" name="rdoSiryoHenkyaku">不要			
			<%case else %>
			<input type="radio" value="要"   name="rdoSiryoHenkyaku">要
			<input type="radio" value="不要" name="rdoSiryoHenkyaku" checked>不要			
			<%end select%>
		</td>
	</tr>	
</table>
<table height="20px"><tr><td></td></tr></table><%'横ブランク%>
<table height="10px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="95%" class="tblBase">
<%xOldChuCd=0%>
<%for xIdx = 0 to apintKensaCnt -1%>
	<%if ccur(xOldChuCd)<>ccur(apstrKensa(CON_CHUCD,xIdx)) then '中分類ブレイク%>
	<tr>
		<td class="tdHeadBlue" colspan="5">
		<%if trim(apstrKensa(CON_CHUFILENM,xIdx))="" then '詳細説明ファイル無し%>
			<%=apstrKensa(CON_CHUNM,xIdx)%>
		<%else%>
			<a href="javascript:afjDetailPopUp('<%=apstrKensa(CON_CHUNM,xIdx)%>','<%=UCase(right(apstrKensa(CON_CHUFILENM,xIdx),3))%>',<%=apstrKensa(CON_DAICD,xIdx)%>,<%=apstrKensa(CON_CHUCD,xIdx)%>,0);"
			 class="linkWhite">
				<%=apstrKensa(CON_CHUNM,xIdx)%>
			</a>
		<%end if%>
		</td>
	</tr>	
	<tr align="center">
		<td class="tdHeadPaleGreen" width="5%" NOWRAP></td>
		<td class="tdHeadPaleGreen" width="10%" NOWRAP>番号</td>
		<td class="tdHeadPaleGreen" width="45%">検査項目</td>
		<td class="tdHeadPaleGreen" width="20%" NOWRAP>検査日数（営業日）</td>
		<td class="tdHeadPaleGreen" width="20%" NOWRAP>標準料金（円）</td>		
	</tr>
	<%xOldChuCd=apstrKensa(CON_CHUCD,xIdx)%>
	<%end if%>
	<tr>
		<td class="tdFieldWhite" align="center" NOWRAP>
			<input type="checkbox" name="chkKensa" <%=apstrKensa(CON_CHECKED,xIdx)%>
			 onclick="if(this.checked==true){hidKensa[<%=xIdx%>].value=<%=apstrKensa(CON_SYOCD,xIdx)%>}else{hidKensa[<%=xIdx%>].value=0}">
			<input type="hidden" name="hidKensa" value="<%=apstrKensa(CON_HIDVALUE,xIdx)%>">
		</td>
		<td class="tdFieldWhite" align="center" NOWRAP><%=apstrKensa(CON_SYOCD,xIdx)%></td>
		<td class="tdFieldWhite">
		<%if trim(apstrKensa(CON_SYOFILENM,xIdx))="" then '詳細説明ファイル無し%>
			<%=apstrKensa(CON_SYONM,xIdx)%>
		<%else%>
			<a href="javascript:afjDetailPopUp('<%=apstrKensa(CON_SYONM,xIdx)%>','<%=UCase(right(apstrKensa(CON_SYOFILENM,xIdx),3))%>',0,0,<%=apstrKensa(CON_SYOCD,xIdx)%>);">
				<%=apstrKensa(CON_SYONM,xIdx)%>
			</a>
		<%end if%>
		</td>
		<td class="tdFieldWhite" align="center" NOWRAP><%=apstrKensa(CON_SYONISSU,xIdx)%></td>
		<td class="tdFieldWhite" align="center" NOWRAP><%=formatnumber(ccur(apstrKensa(CON_SYORYOKIN,xIdx)),0,-1,0,-1) & apstrKensa(CON_SYORYOKINHOSOKU,xIdx)%></td>		
	</tr>
<%next%>		
</table>
<table height="25px"><tr><td></td></tr></table><%'横ブランク%>
<%
end sub
%>
<%
sub asEditSonotaHtml()
'************************************************************************
'*  関数名　　: asEditSonotaHtml() 
'*  機能概要　: その他サービス表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4	新規作成  by 大庭
'*		    　: 2009/10/23 Rev 9.10.23	コメント追加	by Seike
'************************************************************************
Dim xIdx
Dim xOldChuCd
Dim xOldDaiCd
%>
<!--監査サービス-->
<a name="kansa"></a>
<table width="100%">
	<tr>
		<td><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">監査サービスのお問い合わせ</td>
	</tr>
	<tr height="40px" valign="bottom" align="left">
		<td></td>
		<td class="fontComment">お問い合わせしたい各サービスにチェックを入れ、最後にご要望内容をご記入ください。<br>
		<hr width="100%" color="darkgray" style="border-style : dotted;">
		</td>
	</tr>	
</table>
<%xOldDaiCd=0%>
<%xOldChuCd=0%>
<%for xIdx = 0 to apintSonotaCnt -1%>
	<%if ccur(xOldDaiCd)<>ccur(apstrSonota(CON_DAICD,xIdx)) then '大分類ブレイク%>
	</table>	
		<%if ccur(xOldDaiCd)=GCON_KANSA then 'その他見出し%>
<!--その他サービス-->
<table height="25px"><tr><td></td></tr></table><%'横ブランク%>
<a name="sonota"></a>
<table width="100%">
	<tr>
		<td><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">その他サービスのお問い合わせ</td>
	</tr>
	<tr height="40px" valign="bottom" align="left">
		<td></td>
		<td class="fontComment">お問い合わせしたい各サービスにチェックを入れ、最後にご要望内容をご記入ください。<br>
		<hr width="100%" color="darkgray" style="border-style : dotted;">
		</td>
	</tr>	
</table>		
		<%end if%>

	<table height="10px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
	<table height="5px"><tr><td></td></tr></table><%'横ブランク%>
	<table width="95%">
		<tr>
			<td class="fontSubTitle">◆<%=apstrSonota(CON_DAINM,xIdx)%>内容</td>
			<%'■Rev9.10.23	add-sta■%>
			<td align="right"><%=apstrSonota(14,xIdx)%></td>
			<%'■by Seike	add-end■%>
		</tr>	
	</table>
	<%end if%>	
	<%if ccur(xOldDaiCd)<>ccur(apstrSonota(CON_DAICD,xIdx)) or ccur(xOldChuCd)<>ccur(apstrSonota(CON_CHUCD,xIdx)) then '大・中分類ブレイク%>
	<table height="10px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
	<table width="95%" class="tblBase">
	<%if ccur(apstrSonota(CON_CHUCD,xIdx))<>GCON_DAMMYCHUBUNRUI then 'ﾀﾞﾐｰ中分類の場合ヘッダー出力無し%>
	<tr>
		<td class="tdHeadBlue" colspan="5">
		<%if trim(apstrSonota(CON_CHUFILENM,xIdx))="" then '詳細説明ファイル無し%>
			<%=apstrSonota(CON_CHUNM,xIdx)%>
		<%else%>
			<a href="javascript:afjDetailPopUp('<%=apstrSonota(CON_CHUNM,xIdx)%>','<%=UCase(right(apstrSonota(CON_CHUFILENM,xIdx),3))%>',<%=apstrSonota(CON_DAICD,xIdx)%>,<%=apstrSonota(CON_CHUCD,xIdx)%>,0);"
			 class="linkWhite">
				<%=apstrSonota(CON_CHUNM,xIdx)%>
			</a>
		<%end if%>
		</td>
	</tr>
	<%end if%>	
	<tr align="center">
		<td class="tdHeadPaleGreen" width="5%"  NOWRAP></td>
		<td class="tdHeadPaleGreen" width="10%" NOWRAP>番号</td>
		<td class="tdHeadPaleGreen" width="45%">項目</td>
		<td class="tdHeadPaleGreen" width="20%" NOWRAP>
		<%select case ccur(apstrSonota(CON_DAICD,xIdx))%>
		<%case 1%>
			検査日数（営業日)
		<%case 2,3%>
			標準日数（営業日)
		<%case 4%>
			時間
		<%case else%>
			日数／時間
		<%end select%>
		</td>
		<td class="tdHeadPaleGreen" width="20%" NOWRAP>標準料金（円）</td>		
	</tr>
	<%xOldDaiCd=apstrSonota(CON_DAICD,xIdx)%>	
	<%xOldChuCd=apstrSonota(CON_CHUCD,xIdx)%>
	<%end if%>
	<tr>
		<td class="tdFieldWhite" align="center" NOWRAP>
			<input type="checkbox" name="chkSonota"  <%=apstrSonota(CON_CHECKED,xIdx)%>
			 onclick="if(this.checked==true){hidSonota[<%=xIdx%>].value=<%=apstrSonota(CON_SYOCD,xIdx)%>}else{hidSonota[<%=xIdx%>].value=0}">
			<input type="hidden" name="hidSonota" value="<%=apstrSonota(CON_HIDVALUE,xIdx)%>">
		</td>
		<td class="tdFieldWhite" align="center" NOWRAP><%=apstrSonota(CON_SYOCD,xIdx)%></td>
		<td class="tdFieldWhite">
		<%if trim(apstrSonota(CON_SYOFILENM,xIdx))="" then '詳細説明ファイル無し%>
			<%=apstrSonota(CON_SYONM,xIdx)%>
		<%else%>
			<a href="javascript:afjDetailPopUp('<%=apstrSonota(CON_SYONM,xIdx)%>','<%=UCase(right(apstrSonota(CON_SYOFILENM,xIdx),3))%>',0,0,<%=apstrSonota(CON_SYOCD,xIdx)%>);">
				<%=apstrSonota(CON_SYONM,xIdx)%>
			</a>
		<%end if%>
		</td>
		<td class="tdFieldWhite" align="center" NOWRAP><%=apstrSonota(CON_SYONISSU,xIdx)%></td>
		<%if ccur(apstrSonota(CON_SYORYOKIN,xIdx))<>0 then%>
		<td class="tdFieldWhite" align="center" NOWRAP><%=formatnumber(ccur(apstrSonota(CON_SYORYOKIN,xIdx)),0,-1,0,-1) & apstrSonota(CON_SYORYOKINHOSOKU,xIdx)%></td>		
		<%else%>	
		<td class="tdFieldWhite" align="center" NOWRAP><%=apstrSonota(CON_SYORYOKINHOSOKU,xIdx)%></td>		
		<%end if%>	
	</tr>
<%next%>
</table>
<table height="100px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table height="5px"><tr><td></td></tr></table><%'横ブランク%>
<table width="95%">
	<tr>
		<td class="fontSubTitle">◆ご要望内容をご記入ください</td>
	</tr>	
</table>
<table width="95%" class="tblBase">
	<tr class="tblBase">
		<td class="tdHeadBlue" width="180px">ご要望内容</a></td>
		<td class="tdFieldBlue">
			<textarea name="txtYobo" style="width=95%;height=70px"><%=apstrSonota(CON_YOBO,0)%></textarea>
		</td>
	</tr>
</table>
<table height="500px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<%
end sub
%>
<%
sub asEditErrorHtml(ByVal vMsg)
'************************************************************************
'*  関数名　　: asEditErrorHtml() 
'*  機能概要　: エラー画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center"><td NOWRAP align="center">
<center>
<font color="red"><strong><%=vMsg%><br></strong></font>
</center>
</td></tr></table>
</body>
</html>
<%
end sub
%>