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
'*  ファイル名　  : service/customer.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 顧客情報入力画面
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
	Dim apstrKen()
	Dim apintKenCnt
	Dim apstrSyoBunrui()
	Dim apintSyoBunruiCnt
	
	Dim apintDaiBunrui
	Dim apintChuBunrui
	Dim apintPhase
	Dim apintUpdateFlg
		
	Dim apintErrorFlg 
	Dim apstrSysDate
	Dim apstrSessionId
	Dim apintHyojiFlg

	Dim apstrCustomer()
	Dim apintCustomerCnt
	Dim apintPWNG
	
	call Main

sub Main()

	'データベース接続
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
	call cfConnectDatabase
	
	apstrSysDate = request("hidSysDate")	
	apstrSessionId = session.SessionID 
	
	select case cstr(request("hidWorkFlg"))
	case GCON_MAIN
		'商品・明細情報登録
		if cfInsMainData() = false then
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit sub
		end if
	end select	
	
	'都道府県データ取得
	if cfGetKen() = false then
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit sub
	end if
	
	'既存お客様番号検索時（ボタン押下時）
	if trim(request("hidPWCheck")) ="1" then
		'パスワード照合
		if  cfCheckPassword(request("txtCustomerCd"),request("txtPassword")) = false then
			'失敗
			apintPWNG = "1"				
			if trim(SESSION("SesCustomerCd"))="" then
				redim apstrCustomer(14,0)
				apintCustomerCnt = 0
			else
				'ログイン時→マスタからデータ取得
				if afGetMasterData(SESSION("SesCustomerCd")) = false then
					exit sub
				end if				
			end if

			'HTML作成
			call asEditHtml
					
		else
			'成功
			apintPWNG = "0"	
			'ログイン情報クリア
			SESSION("SesCustomerCd")=""
			SESSION("SesCustomerComNm")=""
			SESSION("SesCustomerNm")=""			
			if trim(request("hidZenkai")) ="1" then
				'前回情報表示より遷移時
				if afMakeZenkaiData(request("txtCustomerCD"))=false then
					exit sub
				end if

				'HTML作成
				call asEditNextHtml						
			else
				'マスタからデータ取得
				if afGetMasterData(request("txtCustomerCD")) = false then
					exit sub
				end if		
					
				'HTML作成
				call asEditHtml			
			end if
		end if
	else
	
		'ワークからデータ取得
		if trim(request("hidModFlg"))="1" then
			if afGetWorkData() = false then
				exit sub
			end if

			'HTML作成
			call asEditHtml
				
		else 
			if trim(SESSION("SesCustomerCd"))="" then
				'完全な初期表示
				redim apstrCustomer(14,0)
				apintCustomerCnt = 0

				'HTML作成
				call asEditHtml					
			else
				if trim(request("hidZenkai")) ="1" then
					'前回情報表示より遷移時
					if afMakeZenkaiData(SESSION("SesCustomerCd"))=false then
						exit sub
					end if

					'HTML作成(ジャンプ）
					call asEditNextHtml						
				else
					'ログイン時→マスタからデータ取得
					if afGetMasterData(SESSION("SesCustomerCd")) = false then
						exit sub
					end if
					
					'HTML作成
					call asEditHtml			
				end if	
			end if
		end if
	
	end if

	'データベース接続解除
	call cfCloseDatabase	

end sub
%>
<%
function afGetMasterData(byval vCd)
'************************************************************************
'*  関数名　　: afGetMasterData() 
'*  機能概要　: マスタからデータ取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xSql

	afGetMasterData=false
	
	'顧客情報
	xSql = "select 顧客CD,会社名,会社名ｶﾅ,郵便番号,都道府県,"
	xSql = xSql & "住所1,住所2,ﾒｰﾙｱﾄﾞﾚｽ,TEL,FAX,担当者名,所属,役職,"
	xSql = xSql & "請求先ﾌﾗｸﾞ,請求先 "
	xSql = xSql & "from M_品質管理顧客 "
	xSql = xSql & "where 顧客CD='" & trim(vCd) & "'"
	
	Select Case cfMkArraySearchData(xSql,apintCustomerCnt,apstrCustomer,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetMasterData(customer.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		redim apstrCustomer(14,0)
	case SQL_SUCCESS
	end select	
	
	afGetMasterData=true
	
end function
%>
<%
function afGetWorkData()
'************************************************************************
'*  関数名　　: afGetWorkData() 
'*  機能概要　: ワークからデータ取得
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xSql

	afGetWorkData=false
	
	'顧客情報
	xSql = "select 顧客CD,会社名,会社名ｶﾅ,郵便番号,都道府県,"
	xSql = xSql & "住所1,住所2,ﾒｰﾙｱﾄﾞﾚｽ,TEL,FAX,担当者名,所属,役職,"
	xSql = xSql & "請求先ﾌﾗｸﾞ,請求先 "
	xSql = xSql & "from WM_品質管理顧客 "
	xSql = xSql & "where SESSIONID='" & apstrSessionId & "'"
	xSql = xSql & "  and 作成日時='" & apstrSysDate & "'"
	
	Select Case cfMkArraySearchData(xSql,apintCustomerCnt,apstrCustomer,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetWorkData(customer.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		redim apstrCustomer(14,0)
	case SQL_SUCCESS
	end select	
	
	afGetWorkData=true
	
end function
%>
<%
function afMakeZenkaiData(byval vCd)
'************************************************************************
'*  関数名　　: afMakeZenkaiData() 
'*  機能概要　: 前回情報よりワークデータを作成
'*  引数　　　: なし
'*  戻り値　　: true 成功； false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
Dim xIdx
Dim xSql
Dim xTemp()
Dim xCnt
Dim xSlipNo

	afMakeZenkaiData = false
	
	on error resume next 
	
	'顧客ワーク作成
	xSql = "INSERT INTO WM_品質管理顧客"
	xSql = xSql & " (SESSIONID,作成日時,顧客CD,ﾊﾟｽﾜｰﾄﾞ,会社名,会社名ｶﾅ,郵便番号,都道府県, "
	xSql = xSql & "  住所1,住所2,ﾒｰﾙｱﾄﾞﾚｽ,TEL,FAX,担当者名,所属,役職,請求先ﾌﾗｸﾞ,請求先)"
	xSql = xSql & " select '" & apstrSessionId & "','" & apstrSysDate & "',"
	xSql = xSql & " 顧客CD,ﾊﾟｽﾜｰﾄﾞ,会社名,会社名ｶﾅ,郵便番号,都道府県,"
	xSql = xSql & " 住所1,住所2,ﾒｰﾙｱﾄﾞﾚｽ,TEL,FAX,担当者名,所属,役職,請求先ﾌﾗｸﾞ,請求先"
	xSql = xSql & " from M_品質管理顧客"
	xSql = xSql & " where 顧客CD='" & vCd & "'"

	objConn.EXECUTE xSql
	if err <> 0 then
		call csOutputLogTxt(err.number, "afMakeZenkaiData(customer.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		exit function
	end if

	'前回伝票番号取得
	xSql = "select top 1 依頼伝票番号"
	xSql = xSql & " from BZ_品質管理依頼 "
	xSql = xSql & " where 顧客CD='" & vCd & "'"
	xSql = xSql & " order by 受付日 desc,更新日付 desc "
	
	Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afMakeZenkaiData(customer.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
		call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
		exit function
		
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
	
	case SQL_SUCCESS
	'伝票あり
		xSlipNo=xTemp(0,0)
		
		'各ワーク作成
		xSql = "INSERT INTO WBZ_品質管理依頼"
		xSql = xSql & " (SESSIONID,作成日時,顧客CD,受付日,依頼目的,依頼目的備考,希望納期日,希望納期時間,結果速報,"
		xSql = xSql & " 検査証発送,検査証発送備考,検査証発送着日,検査証発行単位,検査証発行単位備考,発行部数,備考)"
		xSql = xSql & " select '" & apstrSessionId & "','" & apstrSysDate & "',"
		xSql = xSql & " 顧客CD,受付日,依頼目的,依頼目的備考,'" & left(apstrSysDate,10) & "',"
		xSql = xSql & " 希望納期時間,結果速報,検査証発送,検査証発送備考,'" & left(apstrSysDate,10) & "',"
		xSql = xSql & " 検査証発行単位,検査証発行単位備考,発行部数,備考"
		xSql = xSql & " from BZ_品質管理依頼"
		xSql = xSql & " where 依頼伝票番号 = " & xSlipNo

		objConn.EXECUTE xSql
		if err <> 0 then
			call csOutputLogTxt(err.number, "afMakeZenkaiData(customer.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit function
		end if
		
		xSql = "INSERT INTO  WBZ_品質管理依頼商品"
		xSql = xSql & " (SESSIONID,作成日時,検査ﾌﾗｸﾞ,連番,商品名,ﾒｰｶｰ,"
		xSql = xSql & " 備考,試料状態,試料返却,要望内容,概算見積)"
		xSql = xSql & " select '" & apstrSessionId & "','" & apstrSysDate & "',"
		xSql = xSql & " 検査ﾌﾗｸﾞ,連番,商品名,ﾒｰｶｰ,"
		xSql = xSql & " 備考,試料状態,試料返却,要望内容,概算見積"
		xSql = xSql & " from BZ_品質管理依頼商品"
		xSql = xSql & " where 依頼伝票番号 = " & xSlipNo

		objConn.EXECUTE xSql
		if err <> 0 then
			call csOutputLogTxt(err.number, "afMakeZenkaiData(customer.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit function
		end if
		
		xSql = "INSERT INTO WBZ_品質管理依頼明細"
		xSql = xSql & " (SESSIONID,作成日時,検査ﾌﾗｸﾞ,連番,小分類CD)"
		xSql = xSql & " select '" & apstrSessionId & "','" & apstrSysDate & "',検査ﾌﾗｸﾞ,連番,小分類CD"
		xSql = xSql & " from BZ_品質管理依頼明細"
		xSql = xSql & " where 依頼伝票番号 = " & xSlipNo
		
		objConn.EXECUTE xSql
		if err <> 0 then
			call csOutputLogTxt(err.number, "afMakeZenkaiData(customer.asp):" & err.Description & "【SQL】" & xSql, "Error","TBiz_service")	
			call asEditErrorHtml("システムエラー（管理者にお問い合わせください）")
			exit function
		end if
					
	end select
	
	afMakeZenkaiData = true
	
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
%>
<%if cstr(request("hidZenkai"))="1" and cstr(apintPWNG) = "0" then  '前回情報表示でﾊﾟｽﾜｰﾄﾞ照合OK時%>
<body onunload="asjCloseWindow();" onload="afjClkNext('delivery.asp')">
<%else%>
<body onunload="asjCloseWindow()">
<%end if%>
<form action method="POST" name="frmCustomer" target="fraContent" onsubmit="return false">
<div id="Layer_Content" style="position:relative; width:100%; height:90%; z-index:1; left: 0px; top: 0px;bottom:100px;overflow:auto;">
<table height="10px">
	<tr>
		<td><img src="../image/indexRed.gif" width="10px" height="20px"></td>
		<td class="fontTitle">お客様情報入力</td>
	</tr>
	</tr>	
</table>
<table height="50px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="95%">
	<tr height="40px" valign="bottom">
		<td class="fontSubTitle">◆お客様番号をお持ちの方は「お客様番号」とパスワードを入力し、OKボタンを押してください</td>
	</tr>	
</table>
<table width="95%" class="tblBase">
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>お客様番号</td>
		<td class="tdFieldBlue" width="75%">
			<input type="text" style="width=120px" name="txtCustomerCd" maxlength="8" value="<%=request("txtCustomerCd")%>">
		</td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" NOWRAP>パスワード</td>
		<td class="tdFieldBlue">
			<input type="password" style="width=120px" name="txtPassword" maxlength="20">
			<input type="button" style="width=50px" name="btnOK" value="OK" onclick="afjClkOk()">&nbsp;&nbsp;
			<a href="JavaScript:afjPopPassword('pw_forget.asp')">
				パスワードを忘れた方はこちら
			</a>&nbsp;&nbsp;
			<a href="JavaScript:afjPopPassword('pw_change.asp')">
				パスワード変更
			</a>			
		</td>
	</tr>
</table>
<%if cstr(apintPWNG) = "1" then  'ﾊﾟｽﾜｰﾄﾞ照合NG時%>
<table height="5px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="95%">
	<tr height="30px" valign="bottom">
		<td class="fontSubTitleRed">お客様番号、またはパスワードが間違っています。再度入力してください。</td>
	</tr>	
</table>
<%end if%>
<%if cstr(request("hidZenkai"))="1" then  '前回情報表示時のみ表示↓ここから%>
<table height="15px"><tr><td></td></tr></table><%'横ブランク%>
<table height="5px" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="95%">
	<tr>
		<td align="right">	
			<a  onclick="location.href='main.asp'" style="cursor: pointer"
			   onMouseOver="asjMouseEvent(imgCancel,'btnCancelOn')" onMouseOut="asjMouseEvent(imgCancel,'btnCancel')">
				<img id="imgCancel" src="../image/btnCancel.gif" WIDTH="100" HEIGHT="25">	
			</a>
		</td>
	</tr>		
</table>
<%end if  '前回情報表示時のみ表示↑ここまで%>
<%if cstr(request("hidZenkai"))<>"1"  or cstr(apintPWNG) = "0" then  '前回情報表示時は表示しない↓ここから%>
<table width="95%">
	<tr height="30px" valign="bottom">
		<td><hr width="100%" color="darkgray" style="border-style : dotted;"></td>
	</tr>	
</table>

<table height="100%" width="20px" align="left"><tr><td></td></tr></table><%'縦ブランク%>
<table width="95%">
	<tr valign="bottom">
		<td class="fontSubTitle">◆初めての方は、こちらから入力してください</td>
	</tr>	
</table>
<table width="95%" class="tblBase">
	<tr>
		<td class="tdHeadBlue" width="25%" NOWRAP>会社名</td>
		<td class="tdFieldBlue" width="75%">
			<input type="text" style="width=95%" name="txtCompanyNm" maxlength="100" value="<%=apstrCustomer(1,0)%>">
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" NOWRAP>会社名ｶﾅ</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=95%" name="txtCompanyNmKana" maxlength="50" value="<%=apstrCustomer(2,0)%>">
		</td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" NOWRAP>郵便番号</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=50px" name="txtZipCd1" maxlength="3" value="<%=left(apstrCustomer(3,0),3)%>">－
			<input type="text" style="width=60px" name="txtZipCd2" maxlength="4" value="<%=right(apstrCustomer(3,0),4)%>">
			<input type="button" style="width=50px" name="btnZipSearch" value="検索" onclick="afjSearchAddress()">
		</td>
	</tr>	
	<tr>
		<td class="tdHeadBlue" NOWRAP>所在地</td>
		<td class="tdFieldBlue">
			<select style="width=100px" name="selKen">
				<%if trim(apstrCustomer(4,0))="" then
					  call csMakeList(apstrKen,1,1,0,false,apintKenCnt)
				  else
					  call csMakeList(apstrKen,1,1,apstrCustomer(4,0),false,apintKenCnt)
				  end if%>
			</select>
			<br>
			<input type="text" style="width=95%" name="txtAddress1" maxlength="100" value="<%=apstrCustomer(5,0)%>"><br>
			<input type="text" style="width=95%" name="txtAddress2" maxlength="100" value="<%=apstrCustomer(6,0)%>">
		</td>
	</tr>		
	<tr>
		<td class="tdHeadBlue" NOWRAP>メールアドレス</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=95%" name="txtMail" maxlength="50" value="<%=apstrCustomer(7,0)%>">
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" NOWRAP>メールアドレス（確認）</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=95%" name="txtMail2" maxlength="50" value="<%=apstrCustomer(7,0)%>">
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" NOWRAP>TEL</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=60%" name="txtTel" maxlength="13" value="<%=apstrCustomer(8,0)%>">
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" NOWRAP>FAX</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=60%" name="txtFax" maxlength="13" value="<%=apstrCustomer(9,0)%>">
		</td>
	</tr>		
	<tr>
		<td class="tdHeadBlue" NOWRAP>ご担当者名</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=95%" name="txtTantoNm" maxlength="50" value="<%=apstrCustomer(10,0)%>">
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" NOWRAP>ご担当者所属</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=95%" name="txtTantoSyozoku" maxlength="100" value="<%=apstrCustomer(11,0)%>">
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" NOWRAP>ご担当者役職</td>
		<td class="tdFieldBlue">
			<input type="text" style="width=95%" name="txtTantoYakusyoku" maxlength="50" value="<%=apstrCustomer(12,0)%>">
		</td>
	</tr>
	<tr>
		<td class="tdHeadBlue" NOWRAP>ご請求先</td>
		<td class="tdFieldBlue">
			<%
			Dim xChecked 
			Dim xDisabled
			
			if trim(apstrCustomer(13,0))="1" then
				xChecked  = "checked"
				xDisabled = "disabled"
			end if
			
			%>
			<input type="checkbox" name="chkSeikyu" value="1" onclick="if (this.checked==true){txtSeikyu.disabled=true}else{txtSeikyu.disabled=false}" <%=xChecked%>>
			同上
			<input type="text" style="width=95%" name="txtSeikyu" maxlength="200" <%=xDisabled%> value="<%=left(apstrCustomer(14,0),3)%>">
		</td>
	</tr>	
</table>
</div>
<div id="Layer_Button" style="position:absolute; width:100%; z-index:2; left: 10px;bottom:0px">
<table width="95%">
	<tr valign="bottom">
		<td width="30px"></td>
		<td>
			<img id="imgReset" src="../image/btnReset.gif" width="100px" height="25px" style="cursor: pointer"
			onclick="reset();if (chkSeikyu.checked==true){txtSeikyu.disabled=true}else{txtSeikyu.disabled=false}"
			onMouseOver="asjMouseEvent(imgReset,'btnResetOn')" onMouseOut="asjMouseEvent(imgReset,'btnReset')">
		</td>
		<td align="right" width="100px">
<%if trim(request("hidModFlg"))<>"1" then%>		
			<a onclick="afjClkNext('delivery.asp')" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgToDelivery,'btnToDeliveryOn')" onMouseOut="asjMouseEvent(imgToDelivery,'btnToDelivery')">
				<img id="imgToDelivery" src="../image/btnToDelivery.gif" width="120px" height="35px">
			</a>
<%else%>				
			<a onclick="afjClkNext('check.asp')" style="cursor: pointer"
			onMouseOver="asjMouseEvent(imgUpdate,'btnUpdateOn')" onMouseOut="asjMouseEvent(imgUpdate,'btnUpdate')">
				<img id="imgUpdate" src="../image/btnUpdate.gif" width="120px" height="35px">
			</a>
<%end if%>	
		</td>
	</tr>	
</table>
</div>
<%end if	'前回情報表示時は表示しない↑ここまで%>	

<input type="hidden" name="hidSysDate" value="<%=apstrSysDate%>">
<input type="hidden" name="hidWorkFlg" value="<%=GCON_CUSTOMER%>">
<input type="hidden" name="hidZenkai" value="<%=request("hidZenkai")%>">
<input type="hidden" name="hidPWCheck" value="0">

<%if cstr(apintPWNG) = "0" or trim(request("hidModFlg"))="1"then  'ﾊﾟｽﾜｰﾄﾞ照合OK,更新モード時%>
		<input type="hidden" name="hidCustomerCd" value="<%=request("txtCustomerCd")%>">
<%else%>	
	<%if trim(SESSION("SesCustomerCd"))<>"" then'ログイン中%>
		<input type="hidden" name="hidCustomerCd" value="<%=SESSION("SesCustomerCd")%>">
	<%else%>
		<input type="hidden" name="hidCustomerCd" value>
	<%end if%>
<%end if%>

</form>
<script Language="JavaScript">
<!--

//住所検索サブウィンドウ表示
var subWin
function afjSearchAddress(){
	
	if (frmCustomer.txtZipCd1.value!=""){
		if (afChkNumber(frmCustomer.txtZipCd1)==false){return false}
	}
	if (frmCustomer.txtZipCd2.value!=""){
		if (afChkNumber(frmCustomer.txtZipCd2)==false){return false}
	}	

	if (frmCustomer.txtZipCd1.value=="" && frmCustomer.txtZipCd1.value==""){
		alert("郵便番号を入力してください");
		frmCustomer.txtZipCd1.focus();return false;
	}
	asjCloseWindow();	
	var url
	var option
	url = '../common/searchAddr.asp?hidZipCd1=' + frmCustomer.txtZipCd1.value + '&hidZipCd2=' + frmCustomer.txtZipCd2.value + '&hidform=fraContent.frmCustomer';

	option = 'width=580,height=250,'
	option = option + 'toolbar=no,menubar=no,scrollbars=yes,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
	subWin.focus();

}
//ﾊﾟｽﾜｰﾄﾞﾎﾟｯﾌﾟｱｯﾌﾟ
function afjPopPassword(vUrl){
	
	asjCloseWindow();	
	var option

	option = 'width=580,height=280,'
	option = option + 'toolbar=no,menubar=no,scrollbars=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(vUrl,'subWindow',option)
	subWin.focus();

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
//OKボタン押下時
function afjClkOk(){
	if (csFuncIsBlank(frmCustomer.txtCustomerCd,"お客様番号")==false){return false};
	if (csFuncIsBlank(frmCustomer.txtPassword,"パスワード")==false){return false};
	
	frmCustomer.hidPWCheck.value="1";
	frmCustomer.action="customer.asp"
	frmCustomer.submit();
}
//納品情報 or 確認画面へ
function afjClkNext(vAction){
	
	if (csFuncIsBlank(frmCustomer.txtCompanyNm,"会社名")==false){return false};
	if (csFuncChkLength(frmCustomer.txtCompanyNm,100)==false){return false};
		
	if (csFuncIsBlank(frmCustomer.txtCompanyNmKana,"会社名カナ")==false){return false};
	if (csFuncToHankakuKana(frmCustomer.txtCompanyNmKana)==false){return false;}
	if (csFuncChkZenkaku(frmCustomer.txtCompanyNmKana)==false){return false;}
	if (csFuncChkLength(frmCustomer.txtCompanyNmKana,50)==false){return false};	
	
	if (csFuncIsBlank(frmCustomer.txtZipCd1,"郵便番号")==false){return false};
	if (afChkNumber(frmCustomer.txtZipCd1,3)==false){return false}
	if (frmCustomer.txtZipCd1.value.length!=3){alert("郵便番号が不正です");return false}

	if (csFuncIsBlank(frmCustomer.txtZipCd2,"郵便番号")==false){return false};
	if (afChkNumber(frmCustomer.txtZipCd2,4)==false){return false}
	if (frmCustomer.txtZipCd2.value.length!=4){alert("郵便番号が不正です");return false}

	if (csFuncIsBlank(frmCustomer.txtAddress1,"住所1")==false){return false};
	if (csFuncChkLength(frmCustomer.txtAddress1,100)==false){return false};	

	//if (csFuncIsBlank(frmCustomer.txtAddress2,"住所2")==false){return false};
	if (csFuncChkLength(frmCustomer.txtAddress2,100)==false){return false};	

	if (csFuncIsBlank(frmCustomer.txtMail,"メールアドレス")==false){return false};
	if (csMailAddChk(frmCustomer.txtMail,"メールアドレス")==false){frmCustomer.txtMail.focus();return false};
	if (csFuncChkLength(frmCustomer.txtMail,50)==false){return false};

	if (csFuncIsBlank(frmCustomer.txtMail2,"メールアドレス")==false){return false};
	if (csMailAddChk(frmCustomer.txtMail2,"メールアドレス")==false){frmCustomer.txtMail.focus();return false};
	if (csFuncChkLength(frmCustomer.txtMail2,50)==false){return false};	
	
	if(frmCustomer.txtMail.value != frmCustomer.txtMail2.value ){
		alert("メールアドレスが一致しません。再度確認してください。");
		frmCustomer.txtMail2.focus();
		return false;
	}
	
	if (csFuncToHankaku(frmCustomer.txtTel)==false){return false;}
	if (csFuncChkTelNo(frmCustomer.txtTel)==false){return false;}

	if (csFuncToHankaku(frmCustomer.txtFax)==false){return false;}
	if (csFuncChkTelNo(frmCustomer.txtFax)==false){return false;}	

	if (csFuncChkLength(frmCustomer.txtTantoNm,50)==false){return false};
	if (csFuncChkLength(frmCustomer.txtTantoSyozoku,100)==false){return false};
	if (csFuncChkLength(frmCustomer.txtTantoYakusyoku,50)==false){return false};
	if (frmCustomer.txtSeikyu.disabled==false){
		if (csFuncChkLength(frmCustomer.txtSeikyu,200)==false){return false};
	}					
	frmCustomer.action= vAction
	frmCustomer.submit()
}


//数値チェック
function afChkNumber(vTextBox,vKeta){

	if (csFuncToHankaku(vTextBox)==false){return false;}
	var xTempNum = vTextBox.value; 
	vTextBox.value = cfChgStrToNum(vTextBox.value);
	if (vTextBox.value == 'null'){
		vTextBox.value = xTempNum;
		alert("正しい値を入力して下さい");
		vTextBox.focus();
		return false;
	}
	if (csFuncIsNumeric2(vTextBox,vKeta,0)==false){return false};
	vTextBox.value=xTempNum.replace(",","").replace(".","")
	return true;
}


<% 
call csFuncIsBlank 
call csFuncChkLength
call csFuncToHankaku
call csFuncIsNumeric2
call csFuncToHankakuKana
call csFuncChkZenkaku
call csMailAddChk
call csFuncChkTelNo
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
sub asEditNextHtml()
'************************************************************************
'*  関数名　　: asEditNextHtml() 
'*  機能概要　: 納品情報へ強制遷移
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2008/12/04 Rev 8.12.4 新規作成  by 大庭
'************************************************************************
%>
<body onload="frmCustomer.submit()">
<form action="delivery.asp" method="POST" name="frmCustomer" target="fraContent" onsubmit="return false">
<input type="hidden" name="hidSysDate" value="<%=apstrSysDate%>">
<input type="hidden" name="hidZenkai" value="<%=request("hidZenkai")%>">
</form>
</body>
</html>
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
