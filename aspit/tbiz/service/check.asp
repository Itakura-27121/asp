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
'*  ファイル名　  : service/check.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 申し込み内容確認画面
'*  備考　　　　　:
'*  更新履歴	  : 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache"> 
<meta http-equiv="Cache-Control" content="no-cache"> 
<meta http-equiv="Expires" content="0"> 
<link rel="StyleSheet" type="text/css" href="../common/ss_tbiz.css">
<script Language="JavaScript">
<!--
history.forward();


//コマンドボタン動作処理
function asjMouseEvent(vImg,vNm){
	vImg.src="../image/" + vNm + ".gif"
}
-->
</script>
</head>
<%
	
	Dim apstrSysDate
	Dim apstrSessionId

	Dim apstrCustomer()
	Dim apintCustomerCnt
	Dim apstrDelivery()
	Dim apintDeliveryCnt
	Dim apstrService()
	Dim apintServiceCnt
				
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	apstrSysDate = request("hidSysDate")
	apstrSessionId = Session.SessionID 
		
	'遷移元によりワーク登録・更新
	select case cstr(request("hidWorkFlg"))
	case GCON_MAIN
		'商品・明細情報登録
		if cfInsMainData() = false then
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit sub
		end if	
	case GCON_CUSTOMER
		'顧客情報ワーク登録
		if cfInsCustomerData() = false then
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit sub
		end if	
	case GCON_DELIVERY
		'納品情報ワーク登録
		if cfInsDeliveryData() = false then
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit sub
		end if
	end select	
	
	'削除処理
	if trim(request("hidDelFlg")) ="1" then
		if afDeleteService() = false then
			exit sub
		end if
	end if
	
	'表示データ取得
	if afGetData() = false then
		exit sub
	end if	
	
	'HTML作成
	call asEditHtml
	
	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  機能概要　: 表示データ取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql
	afGetData = false
		
	'顧客情報
	xSql = "select 顧客CD,会社名,会社名ｶﾅ,郵便番号,都道府県,"
	xSql = xSql & "住所1,住所2,ﾒｰﾙｱﾄﾞﾚｽ,TEL,FAX,担当者名,所属,役職,"
	xSql = xSql & "case when 請求先ﾌﾗｸﾞ=1 then '同上' else '' end ,請求先 "
	xSql = xSql & "from WM_品質管理顧客 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
	
	Select Case cfMkArraySearchData(xSql,apintCustomerCnt,apstrCustomer,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetData(check.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		redim apstrCustomer(14,0)
	case SQL_SUCCESS
	end select

	'納品情報
	xSql = "select 依頼目的,依頼目的備考,希望納期日,希望納期時間,結果速報,検査証発送,"
	xSql = xSql & "検査証発送備考,検査証発送着日,検査証発行単位,検査証発行単位備考,発行部数,備考 "
	xSql = xSql & "from WBZ_品質管理依頼 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
	
	Select Case cfMkArraySearchData(xSql,apintDeliveryCnt,apstrDelivery,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetData(check.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		redim apstrDelivery(11,0)
	case SQL_SUCCESS
	end select

	'検査サービス情報
	xSql = "select WBZ_品質管理依頼商品.検査ﾌﾗｸﾞ,WBZ_品質管理依頼商品.連番,商品名,ﾒｰｶｰ,"
	xSql = xSql & "WBZ_品質管理依頼商品.備考,試料状態,試料返却,要望内容,概算見積,"
	xSql = xSql & "WBZ_品質管理依頼明細.小分類CD,M_品質管理小分類.小分類名 "
	xSql = xSql & "from WBZ_品質管理依頼商品 "
	xSql = xSql & "left join WBZ_品質管理依頼明細"
	xSql = xSql & "  on WBZ_品質管理依頼商品.SESSIONID=WBZ_品質管理依頼明細.SESSIONID"
	xSql = xSql & "  and WBZ_品質管理依頼商品.作成日時=WBZ_品質管理依頼明細.作成日時"
	xSql = xSql & "  and WBZ_品質管理依頼商品.検査ﾌﾗｸﾞ=WBZ_品質管理依頼明細.検査ﾌﾗｸﾞ"
	xSql = xSql & "  and WBZ_品質管理依頼商品.連番=WBZ_品質管理依頼明細.連番 "
	xSql = xSql & "left join M_品質管理小分類 "
	xSql = xSql & "  on WBZ_品質管理依頼明細.小分類CD=M_品質管理小分類.小分類CD "
	xSql = xSql & "where WBZ_品質管理依頼商品.SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and WBZ_品質管理依頼商品.作成日時='" & apstrSysDate & "' "
	xSql = xSql & "order by WBZ_品質管理依頼商品.検査ﾌﾗｸﾞ,"
	xSql = xSql & "         WBZ_品質管理依頼商品.連番,"
	xSql = xSql & "         M_品質管理小分類.小分類CD"
	
	Select Case cfMkArraySearchData(xSql,apintServiceCnt,apstrService,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetData(check.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
	case SQL_SUCCESS
	end select
	
	afGetData = true

end function
%>
<%
function afDeleteService()
'************************************************************************
'*  関数名　　: afDeleteService() 
'*  機能概要　: サービスデータ削除
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xSql 	
	afDeleteService = false 
	
	xSql = "Delete from WBZ_品質管理依頼商品 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
	xSql = xSql & "  and 検査ﾌﾗｸﾞ=" & request("hidKensaFlg")
	xSql = xSql & "  and 連番=" &  request("hidKensaRenban") & request("hidSonotaRenban")
				
	objConn.EXECUTE xSql
	if err <> 0 then
		call csOutputLogTxt(err.number, "afDeleteService(check.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function
	end if		

	xSql = "Delete from WBZ_品質管理依頼明細 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
	xSql = xSql & "  and 検査ﾌﾗｸﾞ=" & request("hidKensaFlg")
	xSql = xSql & "  and 連番=" & request("hidKensaRenban") & request("hidSonotaRenban")
				
	objConn.EXECUTE xSql
	if err <> 0 then
		call csOutputLogTxt(err.number, "afDeleteService(check.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function
	end if	
	
	afDeleteService = true

end function
%>
<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xOldKey
Dim xMeisaiHtml
%>
<body>
<form action="" method="POST" name="frmCheck" target="fraContent" onsubmit="return false">
<div id="Layer_Content" style="position:relative; width:100%; height:90%; z-index:1; left: 0px; top: 0px;bottom:100px;overflow:auto;">
<table height="10px">
	<tr>
		<td><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">お申し込み／お問い合わせ内容確認</td>
	</tr>	
</table>
<table height="100px" width="3%" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<!--お客様情報-->
<table width="91%">
	<tr height="30px" valign="bottom">
		<td class="fontSubTitle">◆お客様情報</td>
		<td align="right">
			<a href="customer.asp?hidSysDate=<%=apstrSysDate%>&hidModFlg=1&txtCustomerCd=<%=apstrCustomer(0,0)%>">
				修正
			</a>
		</td>
	</tr>	
</table>
<table height="10px" width="3%" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="88%" class="tblBase">
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>お客様番号</td>
		<%if trim(apstrCustomer(0,0)) = "" then %>
		<td class="tdFieldWhite">初めてのお申し込みの場合はメールでお知らせいたします</td>
		<%else%>
		<td class="tdFieldWhite"><%=apstrCustomer(0,0)%></td>
		<%end if%>
		<input type="hidden" name="hidCustomerCd" value="<%=apstrCustomer(0,0)%>">
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>会社名</td>
		<td class="tdFieldWhite"><%=apstrCustomer(1,0)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>会社名カナ</td>
		<td class="tdFieldWhite"><%=apstrCustomer(2,0)%></td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>郵便番号</td>
		<td class="tdFieldWhite"><%=apstrCustomer(3,0)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>所在地</td>
		<td class="tdFieldWhite"><%=apstrCustomer(4,0)%><br><%=apstrCustomer(5,0)%><br><%=apstrCustomer(6,0)%></td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>メールアドレス</td>
		<td class="tdFieldWhite"><%=apstrCustomer(7,0)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>TEL</td>
		<td class="tdFieldWhite"><%=apstrCustomer(8,0)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>FAX</td>
		<td class="tdFieldWhite"><%=apstrCustomer(9,0)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>ご担当者名</td>
		<td class="tdFieldWhite"><%=apstrCustomer(10,0)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>ご担当者所属</td>
		<td class="tdFieldWhite"><%=apstrCustomer(11,0)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>ご担当者役職</td>
		<td class="tdFieldWhite"><%=apstrCustomer(12,0)%></td>
	</tr>				
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>ご請求先</td>
		<td class="tdFieldWhite"><%=apstrCustomer(13,0)%><%=apstrCustomer(14,0)%></td>
	</tr>
</table>
<!--納品情報-->
<table height="100px" width="3%" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="91%">
	<tr height="30px" valign="bottom">
		<td class="fontSubTitle">◆ご依頼情報</td>
		<td align="right">
			<a href="delivery.asp?hidSysDate=<%=apstrSysDate%>&hidModFlg=1">修正</a>
		</td>
	</tr>	
</table>
<table height="10px" width="3%" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="88%" class="tblBase">
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>ご依頼目的</td>
		<td class="tdFieldWhite"><%=apstrDelivery(0,0)%>&nbsp;&nbsp;<%=apstrDelivery(1,0)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>希望納期</td>
		<%if trim(apstrDelivery(2,0))<>"" then%>
		<td class="tdFieldWhite"><%=format(apstrDelivery(2,0),"yyyy年mm月dd日")%>&nbsp;<%=apstrDelivery(3,0)%>時</td>
		<%else%>
		<td class="tdFieldWhite"></td>
		<%end if%>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>結果速報</td>
		<td class="tdFieldWhite"><%=apstrDelivery(4,0)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>検査証発送</td>
		<td class="tdFieldWhite"><%=apstrDelivery(5,0)%>&nbsp;&nbsp;<%=apstrDelivery(6,0)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>検査証発送着日</td>
		<%if trim(apstrDelivery(7,0))<>"" then%>
		<td class="tdFieldWhite"><%=format(apstrDelivery(7,0),"yyyy年mm月dd日")%></td>
		<%else%>
		<td class="tdFieldWhite"></td>
		<%end if%>		
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="25%">検査証発行単位</td>
		<td class="tdFieldWhite"><%=apstrDelivery(8,0)%>&nbsp;&nbsp;<%=apstrDelivery(9,0)%></td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" width="25%">検査証発行部数</td>
		<%if trim(apstrDelivery(2,0))<>"" then%>
		<td class="tdFieldWhite"><%=apstrDelivery(10,0)%>部</td>
		<%else%>
		<td class="tdFieldWhite"></td>
		<%end if%>
	</tr>				
</table>	

<!--ご依頼商品・サービス内容-->
<table height="10px" width="3%" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="91%">
	<tr height="40px" valign="bottom">
		<td class="fontSubTitle">◆ご依頼商品・サービス内容</td>		
	</tr>	
</table>
<%
if apintServiceCnt <> 0 then
	xOldKey=cstr(apstrService(0,0)) & cstr(apstrService(1,0))

	for xIdx = 0 to apintServiceCnt-1
		'keyブレイク時
		if cstr(apstrService(0,xIdx)) & cstr(apstrService(1,xIdx))<>xOldKey then
			'HTML書き出し
			call asEditServiceHtml(xMeisaiHtml,xIdx-1)
			xOldKey=cstr(apstrService(0,xIdx)) & cstr(apstrService(1,xIdx))
			xMeisaiHtml=""
		end if

		'サービス名格納
		if xMeisaiHtml="" then
			xMeisaiHtml= apstrService(9,xIdx) & "&nbsp;&nbsp;" & apstrService(10,xIdx)
		else
			xMeisaiHtml= xMeisaiHtml & "<br>" & apstrService(9,xIdx) & "&nbsp;&nbsp;" & apstrService(10,xIdx)
		end if
	next
	'HTML書き出し
	call asEditServiceHtml(xMeisaiHtml,apintServiceCnt-1)
else
	'商品登録なしHTML
	call asEditNoDataHtml()
end if	
%>
<!--その他情報-->
<table height="100px" width="3%" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="91%">
	<tr height="30px" valign="bottom">
		<td class="fontSubTitle">◆その他情報</td>
		<td align="right">
			<a href="delivery.asp?hidSysDate=<%=apstrSysDate%>&hidModFlg=1">修正</a>
		</td>
	</tr>	
</table>
<table height="10px" width="3%" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="88%" class="tblBase">
	<tr>
		<td class="tdHeadBlue" width="25%" height="50px">備考</td>
		<td class="tdFieldWhite" valign="top"><%=replace(apstrDelivery(11,0),chr(13),"<br>")%></td>
	</tr>
</table>	
</div>
<!--ボタン部レイヤー-->
<div id="Layer_Button" style="position:absolute; width:100%; z-index:2; left: 10px;bottom:0px">
<table height="5px" width="4%" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="91%">
	<tr>
		<td align="right">
			<a onclick="afjClkNext()" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgToApply,'btnToApplyOn')" onMouseOut="asjMouseEvent(imgToApply,'btnToApply')">
				<img id="imgToApply" src="../image/btnToApply.gif" width="120px" height="35px">
			</a>
		</td>
	</tr>
</table>
</div>
<input type="hidden" name="hidSysDate" value="<%=apstrSysDate%>">
<input type="hidden" name="hidModFlg" value="1">
<input type="hidden" name="hidRef" value="">
</form>
<script Language="JavaScript">
<!--
//次へ（申し込み）ボタン押下時
function afjClkNext(){
	<%if apintCustomerCnt=0 then%>
		alert("お客様情報が登録されていません");return false;
	<%end if%>
	<%if apintDeliveryCnt=0 then%>
		alert("ご依頼情報が登録されていません");return false;
	<%end if%>
	<%if apintServiceCnt=0 then%>
		alert("ご依頼商品・サービスが登録されていません");return false;
	<%end if%>
	frmCheck.hidRef.value=parent.fraTop.hidRef.value;
	frmCheck.action ="apply.asp";
	frmCheck.submit();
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
sub asEditServiceHtml(byval vMeisaiHtml,vIdx)
'************************************************************************
'*  関数名　　: asEditServiceHtml() 
'*  機能概要　: 確認画面（サービス）表示
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>

<table height="50px" width="6%" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="88%">
	<tr height="30px" valign="bottom">
	<%select case  cstr(apstrService(0,vIdx))%>
	<%case GCON_KENSAFLG_KENSA%>
		<td class="fontSubTitle">○検査依頼商品<%=apstrService(1,vIdx)%></td>
		<td align="right" width="50px">
			<a href="main.asp?hidSysDate=<%=apstrSysDate%>&hidModFlg=1&hidKensaFlg=<%=apstrService(0,vIdx)%>&hidKensaRenban=<%=apstrService(1,vIdx)%>#kensa">
				修正
			</a>
		</td>
		<td align="right" width="50px">
			<a href="JavaScript:if(confirm('削除しますか?')){location.href='check.asp?hidSysDate=<%=apstrSysDate%>&hidDelFlg=1&hidKensaFlg=<%=apstrService(0,vIdx)%>&hidKensaRenban=<%=apstrService(1,vIdx)%>'}">
				削除
			</a>
		</td>		
	<%case GCON_KENSAFLG_SONOTA%>
		<td class="fontSubTitle">○依頼サービス<%=apstrService(1,vIdx)%></td>
		<td align="right" width="50px">
			<a href="main.asp?hidSysDate=<%=apstrSysDate%>&hidModFlg=1&hidKensaFlg=<%=apstrService(0,vIdx)%>&hidSonotaRenban=<%=apstrService(1,vIdx)%>#sonota">
				修正
			</a>
		</td>
		<td align="right" width="50px">
			<a href="JavaScript:if(confirm('削除しますか?')){location.href='check.asp?hidSysDate=<%=apstrSysDate%>&hidDelFlg=1&hidKensaFlg=<%=apstrService(0,vIdx)%>&hidSonotaRenban=<%=apstrService(1,vIdx)%>'}">
				削除
			</a>
		</td>		
	<%end select%>		
	</tr>	
</table>

<table width="88%" class="tblBase">
<%if cstr(apstrService(0,vIdx))= GCON_KENSAFLG_KENSA then%>
	<tr>
		<td class="tdHeadBlue" width="25%">商品名</td>
		<td class="tdFieldWhite"><%=apstrService(2,vIdx)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>メーカー</td>
		<td class="tdFieldWhite"><%=apstrService(3,vIdx)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>備考<br><a style="FONT-SIZE=8pt">（消費賞味期限・LOT・製造日 等）</a></td>
		<td class="tdFieldWhite"><%=replace(apstrService(4,vIdx),chr(13),"<br>")%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>試料状態</td>
		<td class="tdFieldWhite"><%=apstrService(5,vIdx)%></td>
	</tr>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>試料返却</td>
		<td class="tdFieldWhite"><%=apstrService(6,vIdx)%></td>
	</tr>
<%end if%>	
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>依頼サービス</td>
		<td class="tdFieldWhite"><%=vMeisaiHtml%></td>
	</tr>	
<%if cstr(apstrService(0,vIdx))= GCON_KENSAFLG_SONOTA then%>
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>ご要望内容</td>
		<td class="tdFieldWhite"><%=replace(apstrService(7,vIdx),chr(13),"<br>")%></td>
	</tr>
<%end if%>	
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>概算見積金額</td>
		<td class="tdFieldWhite"><%=formatnumber(ccur(apstrService(8,vIdx)),0,-1,0,-1) %>円</td>
	</tr>

</table>
<%
end sub
%>
<%
sub asEditNoDataHtml()
'************************************************************************
'*  関数名　　: asEditNoDataHtml() 
'*  機能概要　: 商品データがない時のHTML
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>

<table height="10px" width="6%" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="88%">
	<tr height="20px" valign="bottom">
		<td class="fontSubTitleRed">○検査依頼商品の登録がありません</td>
		<td align="right" width="50px">
			<a href="main.asp?hidSysDate=<%=apstrSysDate%>&hidModFlg=1&hidKensaFlg=<%=GCON_KENSAFLG_KENSA%>&hidKensaRenban=1#kensa">
				追加
			</a>
		</td>		
	</tr>	
	<tr height="20px" valign="bottom">
		<td class="fontSubTitleRed">○依頼サービスの登録がありません</td>
		<td align="right" width="50px">
			<a href="main.asp?hidSysDate=<%=apstrSysDate%>&hidModFlg=1&hidKensaFlg=<%=GCON_KENSAFLG_SONOTA%>&hidSonotaRenban=1#sonota">
				追加
			</a>
		</td>			
	</tr>	
</table>

<%
end sub
%>
<%
sub asEditErrorHtml(byval vMsg)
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