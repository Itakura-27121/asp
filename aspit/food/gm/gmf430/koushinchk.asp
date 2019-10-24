<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: afKoushinChk
'*  機能概要　: データ更新時のチェック
'*  引数　　　: apintFlg(IN):登録・更新
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2002/03/25 Ver 001 版数を001とする  by 山村
'*            : 2005/08/17 Rev5.8.4 既存バグ対応 by 安倍
'*　　　　　　: 2011/01/11 Rev 11.1.11 食材関連対応(hidden項目追加) by 神田
'*　    　　　: 2013/02/05 Rev 13.2.5  項目『自社管理項目』追加 by 渡邉
'*　        　: 2013/05/29 Rev 13.5.29  項目『ロス管理対象区分』追加 by 佐藤
'************************************************************************
Dim apstrMsg
Dim agstrNewHurikaeDt
Dim agstrNewHurikaeDtY
Dim agstrNewHurikaeDtM
Dim	agstrNewHurikaeDtD
Dim aglngHurikaeKbn
Dim aglngNewHurikaeKbn
Dim txtNewHurikae

	afKoushinChk = false
	
	agstrNewHurikaeDt   = Request("hidNewHurikaeDt")
	agstrNewHurikaeDtY  = Request("hidNewHurikaeDtY")
	agstrNewHurikaeDtM  = Request("hidNewHurikaeDtM")
	agstrNewHurikaeDtD  = Request("hidNewHurikaeDtD")
	aglngHurikaeKbn		= Request("hidHurikaeKbn")
	aglngNewHurikaeKbn	= Request("hidNewHurikaeKbn")
	txtNewHurikae		= Request("txtNewHurikae")

	call cfConnectDatabase
	
	apstrMsg=""
	
	'データ削除チェック
	agstrSql =" SELECT" & _
		      " 企業食材CD" & _
		      " FROM M_企業食材" & _
		      " WHERE ((企業CD=" & Session("wk_ComCD") & ") AND" & _
		      " (企業食材CD='" & Request("hidSyokuzaiCd") & "'))" 

	objRS.Open agstrSql,objConn
	if (objRS.EOF) then
		if cint(agintFlg)<>DATA_INS_INS and cint(agintFlg)<>DATA_INS_INS_ICHIRAN then
			apstrMsg = "企業食材CD「" & Request("hidSyokuzaiCd") & "」は、他のユーザによりデータが削除されてます"
		end if
	else
		if Request("hidMotoSyokuzaiCdNone")<>"1" then
			if cint(agintFlg)=DATA_INS_INS or cint(agintFlg)=DATA_INS_INS_ICHIRAN then
				apstrMsg = "企業食材CD「" & Request("hidSyokuzaiCd") & "」は、他のユーザにより承認済みです"
			end if
		else
			agintFlg=DATA_INS_UPD
		end if
	end if
	objRS.close

	if cint(agintFlg)<=DATA_UPD_NEW then
		if apstrMsg="" then
'			if Request("selGSoubahin")="2" and Request("hidGSyokuti")="0" then
				'承認済みチェック
				agstrSql =" SELECT" & _
					      " CASE WHEN 修正日付 IS NULL THEN 登録日付 ELSE 修正日付 END AS 業者日付" & _
					      ",CASE WHEN 企業反映日付 IS NULL THEN '' ELSE 企業反映日付 END AS 企業日付" & _
					      " FROM M_業者企業食材 " & _
					      " WHERE 食材ID = " & Request("hidID")
				
				objRS.Open agstrSql,objConn
				if (objRS.EOF) then
					apstrMsg = "業者食材マスタが、他のユーザにより削除されてます"
				else
					if objRS("業者日付")<=objRS("企業日付") then
						apstrMsg = "企業食材CD「" & Request("hidSyokuzaiCd") & "」は、他のユーザにより承認済みです"
					end if
				end if
				objRS.close
'			end if	
		end if
	end if
	
	if apstrMsg="" then
		if Request("selGSoubahin")="2" and Request("hidGSyokuti")="0" then
			'相場品チェック
			agstrSql =" SELECT" & _
				      " 相場品使用区分" & _
				      " FROM M_企業仕入先 " & _
				      " WHERE 企業CD=" & Session("wk_ComCD") & " AND 仕入先CD = " & Request("hidGyosyaCd") 
			
			objRS.Open agstrSql,objConn
			if (objRS.EOF) then
				apstrMsg = "企業仕入先マスタが、他のユーザにより削除されてます"
			else
				if cint(objRS("相場品使用区分"))=0 then
					apstrMsg = "｢" & Request("hidGGyosyaNM") & "」は相場品は使用できません"
				end if
			end if
			objRS.close
		end if	
	end if
	
	if apstrMsg="" then
		if cint(Request("hidHaccyuKbn")) > 2 then
			agstrSql =" SELECT" & _
				      " 企業CD" & _
				      " FROM M_業者企業食材" & _
				      " WHERE 企業CD=" & Session("wk_ComCD") & " AND" & _
				      " 業者食材CD='" & Request("hidGsyokuzaiCD") & "' AND" & _
				      " 食材ID<>" & Request("hidID") & " AND" & _
				      " 業者CD=" & Request("hidGyosyaCd") 

			objRS.Open agstrSql,objConn
			if (objRS.EOF) then
			else
				apstrMsg = "業者食材CD「" & Request("hidGsyokuzaiCD") & "」は、登録済みです"
			end if
		end if
	end if
	
	if apstrMsg<>"" then
%>
	<body onload="CommandRedrawNone();">
	<form action="syonin.asp" method="post" target="fraMeisai" name="frmError">
	<table border="0" cellspacing="0" cellpadding="0" align="center"  height="100%" >
	<tr align="center">
		<td align="center">
			<!--共通情報-->
			<input type="hidden" name="hidPhase" value="<%=agintFlg%>">
			<input type="hidden" name="hidUpdate" value="1">
			  
			<!--企業情報-->
			<input type="hidden" name="hidSyokuzaiCd"		value="<%=Request("hidSyokuzaiCd")%>">
			<input type="hidden" name="txtSyokuzaiNM"		value="<%=Request("txtSyokuzaiNM")%>">
			<input type="hidden" name="txtSyokuzaiKanaNM"	value="<%=Request("txtSyokuzaiKanaNM")%>">
			<input type="hidden" name="hidSyokuzaiNM"		value="<%=Request("hidSyokuzaiNM")%>">
			<input type="hidden" name="hidSyokuzaiKanaNm"	value="<%=Request("hidSyokuzaiKanaNm")%>">
			<input type="hidden" name="hidKikaku"			value="<%=Request("hidKikaku")%>">
			<input type="hidden" name="hidKikakuKana"		value="<%=Request("hidKikakuKana")%>">
			<input type="hidden" name="hidKaishiYMD"		value="<%=Request("hidKaishiYMD")%>">
			<input type="hidden" name="hidSyuryoYMD"		value="<%=Request("hidSyuryoYMD")%>">
			<input type="hidden" name="hidSinSiireYMD"		value="<%=Request("hidSinSiireYMD")%>">
			<input type="hidden" name="selHaisoBumon"		value="<%=Request("selHaisoBumon")%>">
			<input type="hidden" name="selTani"				value="<%=Request("selTani")%>">
			<input type="hidden" name="txtBairitu"			value="<%=FormatNumber(Request("txtBairitu"),3,-1,0,0)%>">
			<input type="hidden" name="txtHaiki"			value="<%=FormatNumber(Request("txtHaiki"),1,-1,0,0)%>">
			<input type="hidden" name="selSiireKBN"			value="<%=Request("selSiireKBN")%>">
			<input type="hidden" name="selKeihiKBN"			value="<%=Request("selKeihiKBN")%>">
			<input type="hidden" name="selTanaban"			value="<%=Request("selTanaban")%>">
			<%'add sta Rev 11.1.11%>
			<input type="hidden" name="selGyotaiSyokuzai"	value="<%=Request("selGyotaiSyokuzai")%>">
			<input type="hidden" name="selTenpoSyokuzai"	value="<%=Request("selTenpoSyokuzai")%>">
			<input type="hidden" name="hidPbNbKBN"			value="<%=Request("selPbNb")%>">
			<input type="hidden" name="hidKShokuCdFlg"		value="<%=Request("hidKShokuCdFlg")%>">
			<input type="hidden" name="hidMstSelGyoutai"	value="<%=Request("hidMstSelGyoutai")%>">
			<input type="hidden" name="hidMstSelTenpo"		value="<%=Request("hidMstSelTenpo")%>">
			<%'add end Rev 11.1.11%>
			
			<!--配送部門-->
			<input type="hidden" name="selZaiko"	value="<%=Request("selZaiko")%>">
			<input type="hidden" name="selHattyu"	value="<%=Request("selHattyu")%>">
			<input type="hidden" name="txtIrisu"	value="<%=FormatNumber(cfSetZero(Request("txtIrisu")),3,-1,0,0)%>">
			<input type="hidden" name="txtHurikae"	value="<%=FormatNumber(cfSetZero(Request("txtHurikae")),2,-1,0,0)%>">

			<!--業者情報-->
			<input type="hidden" name="hidID"				value="<%=Request("hidID")%>">
			<input type="hidden" name="hidGyosyaCd"			value="<%=Request("hidGyosyaCd")%>">
			<input type="hidden" name="hidGGyosyaNM"		value="<%=Request("hidGGyosyaNM")%>">
			<input type="hidden" name="hidKGyosyaNM"		value="<%=Request("hidKGyosyaNM")%>">
			<input type="hidden" name="hidGGyosyaSyokuzaiNM"value="<%=Request("hidGGyosyaSyokuzaiNM")%>">
			<input type="hidden" name="hidKGyosyaSyokuzaiNM"value="<%=Request("hidKGyosyaSyokuzaiNM")%>">
			<input type="hidden" name="hidKKSyokuzaiNM"		value="<%=Request("hidKKSyokuzaiNM")%>">
			<input type="hidden" name="hidKKSyokuzaiKanaNM" value="<%=Request("hidKKSyokuzaiKanaNM")%>">
			<input type="hidden" name="selDaibunrui"		value="<%=Request("selDaibunrui")%>">
			<input type="hidden" name="selChubunrui"		value="<%=Request("selChubunrui")%>">
			<input type="hidden" name="hidKDaibunruiCd"		value="<%=Request("hidKDaibunruiCd")%>">
			<input type="hidden" name="hidKChubunruiCd"		value="<%=Request("hidKChubunruiCd")%>">
			<input type="hidden" name="hidGSinTanka"		value="<%=Request("hidGSinTanka")%>">
			<input type="hidden" name="hidKSinTanka"		value="<%=Request("hidKSinTanka")%>">
			<input type="hidden" name="txtGHTanka"			value="<%=FormatNumber(Request("txtGHTanka"),2,-1,0,0)%>">
			<input type="hidden" name="hidKHBaika"			value="<%=Request("hidKHBaika")%>">
			<input type="hidden" name="txtGNewHTanka"		value="<%=FormatNumber(Request("txtGNewHTanka"),2,-1,0,0)%>">
			<input type="hidden" name="hidKNewHBaika"		value="<%=Request("hidKNewHBaika")%>">
			<input type="hidden" name="txtGTTanka"			value="<%=FormatNumber(Request("txtGTTanka"),2,-1,0,0)%>">
			<input type="hidden" name="hidKTBaika"			value="<%=Request("hidKTBaika")%>">
			<input type="hidden" name="txtGNewTTanka"		value="<%=FormatNumber(Request("txtGNewTTanka"),2,-1,0,0)%>">
			<input type="hidden" name="hidKNewTBaika"		value="<%=Request("hidKNewTBaika")%>">
			<input type="hidden" name="hidGZSinTanka"		value="<%=Request("hidGZSinTanka")%>">
			<input type="hidden" name="hidKZSinTanka"		value="<%=Request("hidKZSinTanka")%>">
			<input type="hidden" name="hidGZHBaika"			value="<%=Request("hidGZHBaika")%>">
			<input type="hidden" name="hidKZHBaika"			value="<%=Request("hidKZHBaika")%>">
			<input type="hidden" name="hidGZNewHBaika"		value="<%=Request("hidGZNewHBaika")%>">
			<input type="hidden" name="hidKZNewHBaika"		value="<%=Request("hidKZNewHBaika")%>">
			<input type="hidden" name="hidGZTBaika"			value="<%=Request("hidGZTBaika")%>">
			<input type="hidden" name="hidKZTBaika"			value="<%=Request("hidKZTBaika")%>">
			<input type="hidden" name="hidGZNewTBaika"		value="<%=Request("hidGZNewTBaika")%>">
			<input type="hidden" name="hidKZNewTBaika"		value="<%=Request("hidKZNewTBaika")%>">
			<input type="hidden" name="selGHTanka"			value="<%=Request("selGHTanka")%>">
			<input type="hidden" name="selGTTanka"			value="<%=Request("selGTTanka")%>">
			<input type="hidden" name="hidKHTani"			value="<%=Request("hidKHTani")%>">
			<input type="hidden" name="hidKTTani"			value="<%=Request("hidKTTani")%>">
			<input type="hidden" name="hidKHIrisu"			value="<%=Request("hidKHIrisu")%>">
			<input type="hidden" name="txtGHIrisu"			value="<%=FormatNumber(Request("txtGHIrisu"),3,-1,0,0)%>">
			<input type="hidden" name="selGSyohizei"		value="<%=Request("selGSyohizei")%>">
			<input type="hidden" name="hidKSyohizei"		value="<%=Request("hidKSyohizei")%>">
			<input type="hidden" name="hidGSyokuti"			value="<%=Request("hidGSyokuti")%>">
			<input type="hidden" name="hidKSyokuti"			value="<%=Request("hidKSyokuti")%>">
			<input type="hidden" name="selGSoubahin"		value="<%=Request("selGSoubahin")%>">
			<input type="hidden" name="hidKSoubahin"		value="<%=Request("hidKSoubahin")%>">
			<input type="hidden" name="hidGsyokuzaiCD"		value="<%=Request("hidGsyokuzaiCD")%>">
			<input type="hidden" name="hidGsyokuzaiKNM"		value="<%=Request("hidGsyokuzaiKNM")%>">
			<input type="hidden" name="hidKButuryuNM"		value="<%=Request("hidKButuryuNM")%>">
			<input type="hidden" name="hidGButuryuNM"		value="<%=Request("hidGButuryuNM")%>">
			<input type="hidden" name="hidKButuryu"			value="<%=Request("hidKButuryu")%>">
			<input type="hidden" name="hidGButuryu"			value="<%=Request("hidGButuryu")%>">
			<input type="hidden" name="hidHaccyuKbn"		value="<%=Request("hidHaccyuKbn")%>">
			<input type="hidden" name="hidKidouFlg"			value="<%=request("hidKidouFlg")%>">
			<input type="hidden" name="hidIninFlg"			value="<%=request("hidIninFlg")%>">	
			<input type="hidden" name="hidKhaccyukbn"		value="<%=request("hidKhaccyukbn")%>">
			<input type="hidden" name="hidGhaccyukbn"		value="<%=request("hidGhaccyukbn")%>">
<%'∞∞∞ 項目追加 05/02/17 S ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
			<input type="hidden" name="hidNewHurikaeDt"		value="<%=agstrNewHurikaeDt%>">
				<input type="hidden" name="hidNewHurikaeDtY"value="<%=agstrNewHurikaeDtY%>">
				<input type="hidden" name="hidNewHurikaeDtM"value="<%=agstrNewHurikaeDtM%>">
				<input type="hidden" name="hidNewHurikaeDtD"value="<%=agstrNewHurikaeDtD%>">
			<input type="hidden" name="hidHurikaeKbn"		value="<%=aglngHurikaeKbn%>">
			<input type="hidden" name="hidNewHurikaeKbn"	value="<%=aglngNewHurikaeKbn%>">
			<input type="hidden" name="txtNewHurikae"		value="<%=txtNewHurikae%>">
<%'∞∞∞ 項目追加 05/02/17 E ∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞∞%>
			<input type="hidden" name="hidKTankaTekiyouKbn" value="<%=Request("hidKTankaTekiyouKbn")%>">
			<input type="hidden" name="hidGTankaTekiyouKbn" value="<%=Request("hidGTankaTekiyouKbn")%>">
			<input type="hidden" name="hidKShinTankaTekiyouKbn" value="<%=Request("hidKShinTankaTekiyouKbn")%>">
			<input type="hidden" name="hidGShinTankaTekiyouKbn" value="<%=Request("hidGShinTankaTekiyouKbn")%>">
			<input type="hidden" name="selHaisoPattern"		value="<%=Request("selHaisoPattern")%>">
			<%'add sta Rev 11.1.11	業者取扱開始日/業者取扱終了日を追加%>
			<input type="hidden" name="hidGKaishiYMD"		value="<%=Request("hidGKaishiYMD")%>">
			<input type="hidden" name="hidGSyuryoYMD"		value="<%=Request("hidGSyuryoYMD")%>">
			<%'add end Rev 11.1.11%>
			<input type="hidden" name="hidJisyakanri"		value="<%=Request("hidJisyakanri")%>">

			<%'add 2013/05/27%>
			<input type="hidden" name="rdoLossKbn"		value="<%=Request("rdoLossKbn")%>">
						
			<font color="red"><strong><% = apstrMsg %></strong></font>
			<br><input type="button" value="戻る" style="HEIGHT: 25px; WIDTH: 100px" 
				   onclick= "frmError.hidUpdate.value=0;frmError.submit();" id=button1 name=button1>
		</td>
	</tr>
	</table>
	</form>
	</body>
	</html>
<%
	else
		afKoushinChk = true
	end if

call cfCloseDatabase

end function
%>
