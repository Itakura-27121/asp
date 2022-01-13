<% 
'************************************************************************
'*  ファイル名  : htmlcommon.asp
'*  機能概要    : HTML出力関数の定義
'*  備考        :
'*  更新履歴    : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*              : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*              : 2010/08/23 Rev 10.8.23 食の安心改善対応（食材マスタ遷移機能追加他） by M.Iiduka
'*              : 2010/12/07 Rev 10.12.7 ﾒｰｶｰなりすまし仕入先ﾛｸﾞｲﾝ時閲覧バグ修正 by M.Iiduka
'*              : 2014/05/08 Rev 14.5.8  食の安心１次対応 (DB項目追加他) by 鶴田
'*              : 2014/09/11 Rev 14.9.11 食の安心３次対応 (常時表示項目を非公開にしたときﾚｲｱｳﾄが崩れるﾊﾞｸﾞ修正) by 西野
'*              : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

sub asEditHTML()
'************************************************************************
'*  関数名      : asEditHTML() 
'*  機能概要    : 登録画面表示
'*  引数        : なし
'*  備考        :
'*  更新履歴    : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*              : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*              : 2010/08/23 Rev 10.8.23 食の安心改善対応（食材マスタ遷移機能追加他） by M.Iiduka
'*              : 2010/12/07 Rev 10.12.7 ﾒｰｶｰなりすまし仕入先ﾛｸﾞｲﾝ時閲覧バグ修正 by M.Iiduka
'*              : 2014/05/08 Rev 14.5.8  食の安心１次対応 (DB項目追加他) by 鶴田
'*              : 2014/09/11 Rev 14.9.11 食の安心３次対応 (常時表示項目を非公開にしたときﾚｲｱｳﾄが崩れるﾊﾞｸﾞ修正) by 西野
'*              : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xIdx2
Dim xTblName
Dim xName		'要素名
Dim xRecCnt		'表示項目数
Dim xIdx3
Dim xColumId
Dim xFontId
Dim xHiddenId
Dim xData
Dim xDivTop
Dim agFdbFlg	'FDBﾌﾗｸﾞ　1：FDBからの商品

	'FDBﾌﾗｸﾞ特定
	agFdbFlg = 0
	if CStr(Request("hidFdbFlg"))="" then
		select case CStr(Request("GyosyaCd"))
		case "" '新規登録からの遷移
			if (cstr(SESSION("wk_ComType")) = cstr(CON_MAKERKBN)) or _
				(cstr(SESSION("wk_ComType")) = cstr(CON_SIIRE) and cstr(agKanrenUserID)<>"") then
				agFdbFlg = 1
			else
				agFdbFlg = 0
			end if
		case "0" '一覧詳細ボタンからの遷移でFDB商品
			agFdbFlg = 1
		case else '一覧詳細ボタンからの遷移で業者登録商品
			agFdbFlg = 0
		end select
	else
		agFdbFlg = Request("hidFdbFlg")
	end if
%>
<body onload="afModoruRecimgDisp(<%=Request("hyojiFlg")%>);afShinkiimg2(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');
<%if CStr(Request("hidHyojiFlg"))="read" then%>afDeleteimg3('1');<%end if%>parent.fraTitle.asjSubWinOpenError('<%=agstrWkTime%>',<%=agstrErrPopup%>);" onunload="asUnload();">
<form name="frmMeisai" action="meisai.asp" method="post" target="fraMeisai">
<br>
<!--ﾒｯｾｰｼﾞ表示-->
<% if Request("hyojiFlg") <> "2" then %>
	<div style="position:absolute;left:10px;top:5px;">
		<% if agstrMessage<>"" then %>
		<font class="font03"><%=agstrMessage%></font>
		<br><br>
		<% end if %>
	<table width="775px" align="left" border="0" cellspacing="0" cellpadding="0">
		<% if agJishaKubun = 1 then %>
		<tr>
			<td width="25%" height="30px" align="left" valign="top">
				<img src="images/btnMyInput.gif" alt="自社登録商品" WIDTH="156" HEIGHT="36">
			</td>
			<td width="25%" height="30px" align="left" valign="top">
				<input type="button" value="登録実行" id="btnJikko" name="btnJikko" style="width:150px;height:23px;background-color:darkorange;color:white;" 
				onclick="if (afInputChk()){asSentakuSet();asSetKey(<%=Request("hyojiFlg")%>,<%=agMastCtgryId%>);asExecute(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');}">
			</td>
			<td width="25%" height="30px" align="right" valign="top">
				<input type="reset" value="入力リセット" id="btnClear" name="btnClear" style="width:150px;height:23px;background-color:darkorange;color:white;">
			</td>
			<td width="25%" height="30px" align="right" valign="top">
				<input type="button" value="一時保存" id="btnHozon" name="btnHozon" style="width:150px;height:23px;background-color:darkorange;color:white;" 
				onclick="if (afInputChkHozon()){parent.fraTitle.asUnload();asSentakuSet();asSetKey(<%=Request("hyojiFlg")%>,<%=agMastCtgryId%>);asExecuteHozon(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');}">
			</td>
		</tr>
		<% else %>
		<tr>
			<td width="40%" height="30px" align="right" valign="top">
				<input type="button" value="登録実行" id="btnJikko" name="btnJikko" style="width:150px;height:23px;background-color:darkorange;color:white;" 
				onclick="if (afInputChk()){asSentakuSet();asSetKey(<%=Request("hyojiFlg")%>,<%=agMastCtgryId%>);asExecute(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');}">
			</td>
			<td width="30%" height="30px" align="right" valign="top">
				<input type="reset" value="入力リセット" id="btnClear" name="btnClear" style="width:150px;height:23px;background-color:darkorange;color:white;">
			</td>
			<td width="30%" height="30px" align="right" valign="top">
				<input type="button" value="一時保存" id="btnHozon" name="btnHozon" style="width:150px;height:23px;background-color:darkorange;color:white;" 
				onclick="if (afInputChkHozon()){parent.fraTitle.asUnload();asSentakuSet();asSetKey(<%=Request("hyojiFlg")%>,<%=agMastCtgryId%>);asExecuteHozon(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');}">
			</td>
		</tr>
		<% end if %>
	</table>
	</div>
	<%
	if agstrMessage="" then
		xDivTop = 0
	else
		xDivTop = 30
	end if
	%>
	<div style="position:absolute;left:10px;top:<%=xDivTop+40%>px;">
	<table width="775px" align="left" border="0" cellspacing="0" cellpadding="0">
		<tr>
			<td class="tdHeadHissu" align="left" valign="top">&nbsp;&nbsp;</td>
			<td align="left" valign="top">
				<font class="fontHissuSetsumei">&nbsp;：入力必須項目</font>
			</td>
		</tr>
	</table>
	</div>
	<div style="position:absolute;left:10px;top:<%=xDivTop+40+12%>px;">
	<table width="775px" align="left" border="0" cellspacing="0" cellpadding="0">
		<hr style="width:705px;" align="left">
	</table>
	</div>
<% else %>
	<div style="position:absolute;left:10px;top:10px;">
	<table width="775px" align="left" border="0" cellspacing="0" cellpadding="0">
		<% if agJishaKubun = 1 then %>
		<tr>
			<td width="156px" height="30px" align="left" valign="top" rowspan=3>
				<img src="images/btnMyInput.gif" alt="自社登録商品" WIDTH="156px" HEIGHT="36">
			</td>
			<td height="10px" colspan=3></td>
		</tr>
		<tr>
			<td width="20px"></td>
			<td width="60px" class="tdHeadHissu" align="left" valign="top">&nbsp;&nbsp;</td>
			<td align="left" valign="top">
				<font class="fontHissuSetsumei">&nbsp;：入力必須項目</font>
			</td>
		</tr>
		<tr>
			<td height="10px" colspan=3></td>
		</tr>
		<% else %>
		<tr>
			<td class="tdHeadHissu" align="left" valign="top">&nbsp;&nbsp;</td>
			<td align="left" valign="top">
				<font class="fontHissuSetsumei">&nbsp;：入力必須項目</font>
			</td>
			<td></td>
		</tr>
		<% end if %>
	</table>
	</div>
<% end if %>

<!--分類別必須項目表示-->
<%
if agstrMessage="" then
    xDivTop = 0
else
    xDivTop = 30
end if
if Request("hyojiFlg") = "2" then
    if agJishaKubun = 1 then
       xDivTop = xDivTop + 45
    else 
   	xDivTop = xDivTop + 20
    end if 
else 
   xDivTop = xDivTop + 65
end if %>
<div style="position:absolute;left:10px;top:<%=xDivTop%>px;">
<table width="775px" align="left" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<%
		'次へ･前へ用のｶﾃｺﾞﾘｰﾎﾞﾀﾝを作成
		if (afGetCatgoryTitle()=0) then
			Dim xPre
			Dim xNext
			for xIdx2=0 to ubound(agstrTitle,2)
				if cint(agstrTitle(1,xIdx2)) = agstrCtgryID then
					exit for
				end if
			next
			if agstrCtgryID = 0 then
				xPre = ""
				agstrCategoryName=""
				xNext = 0
			else
				if xIdx2 = 0 then
					xPre = ""
					agstrCategoryName=agstrTitle(2,xIdx2)
				else
					xPre = xIdx2-1
					agstrCategoryName=agstrTitle(2,xIdx2)
				end if
				if xIdx2 = ubound(agstrTitle,2) then
					xNext = ""
				else
					xNext = xIdx2 + 1
				end if
			end if
		end if
		%>
		<td width="35%" align="left" height="35px">
			<%
			if xPre<>"" then
				Call asMakeCtgry(agstrTitle(2,xPre), agstrTitle(1,xPre)) 
			end if
			%>
		</td>
		<td width="30%" align="center" height="35px">
		<font style="font-size:11pt;font-weight:bold;color:red"><u><%=agstrCategoryName%></u></font>
		</td>
		<td width="35%" align="right" height="35px">
			<%
			if xNext<>"" then
				Call asMakeCtgry(agstrTitle(2,xNext), agstrTitle(1,xNext)) 
			end if
			%>
		</td>
	</tr>
</table>
</div>
<!-- 常時表示項目 -->
<%
if agstrMessage="" then
    xDivTop = 0
else
    xDivTop = 30
end if
if Request("hyojiFlg") = "2" then
    if agJishaKubun = 1 then
       xDivTop = xDivTop + 79
    else 
   	xDivTop = xDivTop + 54
    end if 
else 
   xDivTop = xDivTop + 101
end if %>
<div style="position:absolute;left:10px;top:<%=xDivTop%>px;width:780px;">
<table width="775px" align="left" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
<%
	'取得ﾃﾞｰﾀ分の項目表示
	xTblName = ""
	for xIdx=0 to agstrCtgry0Cnt
%>
	<tr>
		<td class="tdHeadSonota" width="289px">
		<% if agstrCtgryData(15,xIdx)<>"" then	'注釈ﾎﾟｯﾌﾟｱｯﾌﾟ<>""の場合リンクをはる %>
			&nbsp;&nbsp;<a class="font01" href="javascript:asjSubWinOpenC(<%=agstrCtgryData(0,xIdx)%>,<%=agMastCtgryId%>);">
			<%=agstrCtgryData(1,xIdx)%></a></td>
		<% else		'注釈ﾎﾟｯﾌﾟｱｯﾌﾟ無しの場合 %>
			&nbsp;&nbsp;<font class="font01"><%=agstrCtgryData(1,xIdx)%></font></td>
		<% end if %>
		<input type="hidden" name="hidCtgryName" value="<%=agstrCtgryData(1,xIdx)%>">
		<!-- 要素別に作成(ﾃｷｽﾄ･ｾﾚｸﾄﾎﾞｯｸｽ･ﾏﾙﾁﾗｲﾝ) -->
		<% if Request("hyojiFlg")<>"2" then %>
			<td class="tdData" width="474px">&nbsp;&nbsp;
			<% if Request("hidLinkNo")<>"" then %>
				<%=afGetInputType(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, cint(Request("hidLinkNo")), xName)%>
			<% else %>
				<%=afGetInputType(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, 0, xName)%>
			<% end if %>
		<% else %>
			<% if Request("hidLinkNo")<>"" then %>
				<td class="tdData" width="474px">&nbsp;&nbsp;
				<%=afGetInspectData(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, cint(Request("hidLinkNo")))%>
			<% else %>
				<%'ﾒｰｶｰ%>
				<% if cstr(SESSION("wk_ComType")) = cstr(CON_MAKERKBN) then %>
					<td class="tdData" width="474px">&nbsp;&nbsp;
					<%=afGetInspectData(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, 0)%>
				<%'ﾒｰｶｰ以外%>
				<% else %>
					<% if asSetHikoukai(cint(agstrCtgryData(0,xIdx))) = 1 then %>
							<td bgcolor="gray" width="474px">&nbsp;&nbsp;
							<font color="white">非公開</font>
					<% elseif asSetHikoukai(cint(agstrCtgryData(0,xIdx))) = 2 then %>
							<td class="tdData" width="474px">&nbsp;&nbsp;
					<% else %>
						<td class="tdData" width="474px">&nbsp;&nbsp;
						<%=afGetInspectData(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, 0)%>
					<% end if %>
				<% end if %>

			<% end if %>
		<% end if %>
		</td>
		<!-- 隠し項目(項目名･入力ﾃﾞｰﾀ･ﾁｪｯｸ用桁数･ﾁｪｯｸ_必須･ﾁｪｯｸ_数値･ﾁｪｯｸ_日付･ﾁｪｯｸ_半角･ﾁｪｯｸ_全角･ﾁｪｯｸ_小文字･ﾁｪｯｸ_指定文字･ﾁｪｯｸ_改行ｺｰﾄﾞ･JavaScript関数名･型区分) -->
		<input type="hidden" name="hidCtgryInputName" value="<%=xName%>">
		<% if Request("hidLinkNo")<>"" then %>
			<% if agstrCtgryData(2, xIdx)="1" and agstrCtgryData(19, xIdx)="1" and (agstrInputData(xIdx, Request("hidLinkNo"))=""  or isnull(agstrInputData(xIdx, Request("hidLinkNo")))) then %>
				<!-- 要素＝ｾﾚｸﾄﾎﾞｯｸｽ and 必須 and 入力ﾃﾞｰﾀNullの場合 -->
				<input type="hidden" name="hidCtgryData" value="<%=afGetSelectCode(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)))%>">
			<% else %>
				<input type="hidden" name="hidCtgryData" value="<%=agstrInputData(xIdx, Request("hidLinkNo"))%>">
			<% end if %>
		<% else %>
			<% if agstrCtgryData(2, xIdx)="1" and agstrCtgryData(19, xIdx)="1" and (agstrInputData(xIdx, 0)="" or isnull(agstrInputData(xIdx, 0))) then %>
				<!-- 新規登録 and 要素＝ｾﾚｸﾄﾎﾞｯｸｽ and 必須 and 入力ﾃﾞｰﾀNullの場合 -->
				<input type="hidden" name="hidCtgryData" value="<%=afGetSelectCode(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)))%>">
			<% else %>
				<input type="hidden" name="hidCtgryData" value="<%=agstrInputData(xIdx, 0)%>">
			<% end if %>
		<% end if %>
		<input type="hidden" name="hidKetasu" value="<%=agstrCtgryData(4,xIdx)%>">
		<input type="hidden" name="hidHissu" value="<%=agstrCtgryData(5,xIdx)%>">
		<input type="hidden" name="hidSuuti" value="<%=agstrCtgryData(6,xIdx)%>">
		<input type="hidden" name="hidHiduke" value="<%=agstrCtgryData(7,xIdx)%>">
		<input type="hidden" name="hidHankaku" value="<%=agstrCtgryData(8,xIdx)%>">
		<input type="hidden" name="hidZenkaku" value="<%=agstrCtgryData(9,xIdx)%>">
		<input type="hidden" name="hidKomoji" value="<%=agstrCtgryData(10,xIdx)%>">
		<input type="hidden" name="hidSiteimoji" value="<%=agstrCtgryData(11,xIdx)%>">
		<input type="hidden" name="hidKaigyo" value="<%=agstrCtgryData(12,xIdx)%>">
		<input type="hidden" name="hidJavascript" value="<%=agstrCtgryData(13,xIdx)%>">
		<input type="hidden" name="hidKataKubun" value="<%=agstrCtgryData(17,xIdx)%>">
	</tr>
<%
		xTblName = agstrCtgryData(16,xIdx)
	next
%>
</table>
</div>

<%
if (agstrCtgry0Cnt) >= ubound(agstrCtgryData,2) then

else
	dim xTop
	dim xHeight
	dim xGyo
	
	xTop = 0
	xHeight = 0
	
	if agstrMessage<>"" then
		xTop = 30
	end if

	if Request("hyojiFlg")<>"2" then
		select case agMastCtgryId
		case 0,2
			xTop = xTop + 305
			xHeight = 40			
		case 1
			xTop = xTop + 355
			'ITFの数によってTopを操作
			if ubound(agstrInputData,2) > 0 then
				xGyo = Fix((ubound(agstrInputData,2)-1)/9) + 1 'CDリンクが9個で改行
				xTop = xTop + (xGyo * 12) '12pxずつ増やす
			end if
			xHeight = 30					
		end select
		if agstrMessage="" then
			xTop = xTop - 28
			xHeight = xHeight
		end if
	else
		select case agMastCtgryId
		case 0,2
			xTop = xTop + 170
			xHeight = 65			
		case 1
			xTop = xTop + 208
			'ITFの数によってTopを操作
			if ubound(agstrInputData,2) > 0 then
				xGyo = Fix((ubound(agstrInputData,2)-1)/9) + 1 'CDリンクが9個で改行
				xTop = xTop + (xGyo * 12) '12pxずつ増やす
			end if
			xHeight = 53			
		end select
	end if
	
	if agJishaKubun = 1 and Request("hyojiFlg") = 2 then
		xTop = xTop + 25
	end if
	
%>
<div style="overflow-y:auto;position:absolute;top:<%=xTop%>px;left:10px;height:<%=xHeight%>%;width:792px;">
<table width="775px" align="left" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
<%
	'取得ﾃﾞｰﾀ分の項目表示
	xTblName = ""
	for xIdx=agstrCtgry0Cnt+1 to ubound(agstrCtgryData,2)
		xColumId = "tdColumn" & xIdx
		xFontId = "fontName" & xIdx
%>
	<tr>
		<td id="<%=xColumId%>" class="tdHeadNormal" width="289px">
		<% if agstrCtgryData(15,xIdx)<>"" then	'注釈ﾎﾟｯﾌﾟｱｯﾌﾟ<>""の場合リンクをはる %>
			&nbsp;&nbsp;<a id="<%=xFontId%>" class="fontNormal" href="javascript:asjSubWinOpenC(<%=agstrCtgryData(0,xIdx)%>,<%=agMastCtgryId%>);">
			<%=agstrCtgryData(1,xIdx)%></a>
		<% else		'注釈ﾎﾟｯﾌﾟｱｯﾌﾟ無しの場合 %>
			&nbsp;&nbsp;<font id="<%=xFontId%>" class="fontNormal"><%=agstrCtgryData(1,xIdx)%></font>
		<% end if %>
		
		<!-- ﾘﾝｸをやめて、ボタンに変更 -->
		<% if agMastCtgryId=0 and (agstrCtgryData(0,xIdx)="351" or agstrCtgryData(0,xIdx)="352") then %>
			<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="button" value="表入力" onclick="asjSubWinOpenTbl(<%=Request("hyojiFlg")%>,<%=xIdx%>,<%=agstrCtgryData(0,xIdx)%>,<%=Request("gyosyaCd")%>,'<%=Request("wkMakerCd")%>','<%=Request("wkMakerPrvCd")%>','<%=Request("wkCmGoodsCd")%>','<%=agKanrenUserID%>');" id=button1 name=button1>
		<% elseif agMastCtgryId=0 and (agstrCtgryData(0,xIdx)="336" or agstrCtgryData(0,xIdx)="337" or agstrCtgryData(0,xIdx)="338") then %>
			<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="button" value="表入力" onclick="asjSubWinOpenTbl2(<%=Request("hyojiFlg")%>,<%=xIdx%>,<%=agstrCtgryData(0,xIdx)%>,<%=Request("gyosyaCd")%>,'<%=Request("wkMakerCd")%>','<%=Request("wkMakerPrvCd")%>','<%=Request("wkCmGoodsCd")%>','<%=agKanrenUserID%>');" id=button2 name=button2>
		<% elseif agMastCtgryId=0 and (agstrCtgryData(0,xIdx)="309" or agstrCtgryData(0,xIdx)="310") then %>
			<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="button" value="表入力" onclick="asjSubWinOpenTbl3(<%=Request("hyojiFlg")%>,<%=xIdx%>,<%=agstrCtgryData(0,xIdx)%>,<%=Request("gyosyaCd")%>,'<%=Request("wkMakerCd")%>','<%=Request("wkMakerPrvCd")%>','<%=Request("wkCmGoodsCd")%>','<%=agKanrenUserID%>');" id=button3 name=button3>
		<% elseif agMastCtgryId=0 and (agstrCtgryData(0,xIdx)="366" or agstrCtgryData(0,xIdx)="367" or agstrCtgryData(0,xIdx)="368") then %>
			<br>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
			<input type="button" value="表入力" onclick="asjSubWinOpenTbl4(<%=Request("hyojiFlg")%>,<%=xIdx%>,<%=agstrCtgryData(0,xIdx)%>,<%=Request("gyosyaCd")%>,'<%=Request("wkMakerCd")%>','<%=Request("wkMakerPrvCd")%>','<%=Request("wkCmGoodsCd")%>','<%=agKanrenUserID%>');" id=button4 name=button4>		
		<% end if %>
		</td>
		<input type="hidden" name="hidCtgryName" value="<%=agstrCtgryData(1,xIdx)%>">
		<!-- 要素別に作成(ﾃｷｽﾄ･ｾﾚｸﾄﾎﾞｯｸｽ･ﾏﾙﾁﾗｲﾝ) -->
		<% if Request("hyojiFlg")<>"2" then %>
			<td class="tdData" width="474px">&nbsp;&nbsp;
			<% if Request("hidLinkNo")<>"" then %>
				<%=afGetInputType(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, cint(Request("hidLinkNo")), xName)%>
			<% else %>
				<%=afGetInputType(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, 0, xName)%>			
			<% end if %>
		<% else %>
			<% if Request("hidLinkNo")<>"" then %>
				<td class="tdData" width="474px">&nbsp;&nbsp;
				<%=afGetInspectData(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, cint(Request("hidLinkNo")))%>
			<% else %>
				<%'ﾒｰｶｰ%>
				<% if cstr(SESSION("wk_ComType")) = cstr(CON_MAKERKBN) then %>
						<td class="tdData" width="474px">&nbsp;&nbsp;
					<%=afGetInspectData(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, 0)%>
				<%'ﾒｰｶｰ以外%>
				<% else %>
					<% if asSetHikoukai(cint(agstrCtgryData(0,xIdx))) = 1 then %>
							<td bgcolor="gray" width="416px">&nbsp;&nbsp;
							<font color="white">非公開</font>
					<% elseif asSetHikoukai(cint(agstrCtgryData(0,xIdx))) = 2 then %>
							<td class="tdData" width="474px">&nbsp;&nbsp;
					<% else %>
					<%
						xHiddenId = "input" & agstrCtgryData(0,xIdx)
						xData = afGetInspectData(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, 0)
					%>
						<td class="tdData" width="474px">
						&nbsp;&nbsp;<%=xData%>
						<input type="hidden" name="<%=xHiddenId%>" value="<%=xData%>">
					<% end if %>
				<% end if %>	
			<% end if %>
		<% end if %>
		</td>
		<!-- 隠し項目(項目名･入力ﾃﾞｰﾀ･ﾁｪｯｸ用桁数･ﾁｪｯｸ_必須･ﾁｪｯｸ_数値･ﾁｪｯｸ_日付･ﾁｪｯｸ_半角･ﾁｪｯｸ_全角･ﾁｪｯｸ_小文字･ﾁｪｯｸ_指定文字･ﾁｪｯｸ_改行ｺｰﾄﾞ･JavaScript関数名･型区分) -->
		<input type="hidden" name="hidCtgryInputName" value="<%=xName%>">
		<% if Request("hidLinkNo")<>"" then %>
			<% if agstrCtgryData(2, xIdx)="1" and agstrCtgryData(19, xIdx)="1" and (agstrInputData(xIdx, Request("hidLinkNo"))=""  or isnull(agstrInputData(xIdx, Request("hidLinkNo")))) then %>
				<!-- 要素＝ｾﾚｸﾄﾎﾞｯｸｽ and 必須 and 入力ﾃﾞｰﾀNullの場合 -->
				<input type="hidden" name="hidCtgryData" value="<%=afGetSelectCode(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)))%>">
			<% else %>
				<input type="hidden" name="hidCtgryData" value="<%=agstrInputData(xIdx, Request("hidLinkNo"))%>">
			<% end if %>
		<% else %>
			<% if agstrCtgryData(2, xIdx)="1" and agstrCtgryData(19, xIdx)="1" and (agstrInputData(xIdx, 0)="" or isnull(agstrInputData(xIdx, 0))) then %>
				<!-- 新規登録 and 要素＝ｾﾚｸﾄﾎﾞｯｸｽ and 必須 and 入力ﾃﾞｰﾀNullの場合 -->
				<input type="hidden" name="hidCtgryData" value="<%=afGetSelectCode(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)))%>">
			<% else %>
				<input type="hidden" name="hidCtgryData" value="<%=agstrInputData(xIdx, 0)%>">
			<% end if %>
		<% end if %>
		<input type="hidden" name="hidKetasu" value="<%=agstrCtgryData(4,xIdx)%>">
		<% if ubound(agHissuKoumoku)<>-1 then
			for xIdx3=0 to ubound(agHissuKoumoku)
				if cint(agHissuKoumoku(xIdx3))=cint(agstrCtgryData(0,xIdx)) then %>
					<input type="hidden" name="hidHissu" value="1">
				<%
					exit for 
				end if
			next
			if xIdx3>=ubound(agHissuKoumoku) then%>
				<input type="hidden" name="hidHissu" value="0">
			<%end if
		else %>
			<input type="hidden" name="hidHissu" value="<%=agstrCtgryData(5,xIdx)%>">
		<% end if %>
		<input type="hidden" name="hidSuuti" value="<%=agstrCtgryData(6,xIdx)%>">
		<input type="hidden" name="hidHiduke" value="<%=agstrCtgryData(7,xIdx)%>">
		<input type="hidden" name="hidHankaku" value="<%=agstrCtgryData(8,xIdx)%>">
		<input type="hidden" name="hidZenkaku" value="<%=agstrCtgryData(9,xIdx)%>">
		<input type="hidden" name="hidKomoji" value="<%=agstrCtgryData(10,xIdx)%>">
		<input type="hidden" name="hidSiteimoji" value="<%=agstrCtgryData(11,xIdx)%>">
		<input type="hidden" name="hidKaigyo" value="<%=agstrCtgryData(12,xIdx)%>">
		<input type="hidden" name="hidJavascript" value="<%=agstrCtgryData(13,xIdx)%>">
		<input type="hidden" name="hidKataKubun" value="<%=agstrCtgryData(17,xIdx)%>">
	</tr>
	<%'必須項目は背景色を変える%>
	<%if CStr(agstrCtgryData(5,xIdx)) = "1" then '共通の必須項目%>
		<script language="JavaScript">
		<!--
		document.getElementById("<%=xColumId%>").className = "tdHeadHissu";
		document.getElementById("<%=xFontId%>").className = "fontHissu";
		-->
		</script>
	<%end if%>
	<%for xIdx2=0 to agHissDataCnt - 1 '企業／仕入先／メーカーごとに設定された必須項目
		if CStr(agstrHissData(0,xIdx2)) = CStr(agstrCtgryData(0,xIdx)) then%>
			<script language="JavaScript">
			<!--
			document.getElementById("<%=xColumId%>").className = "tdHeadHissu";
			document.getElementById("<%=xFontId%>").className = "fontHissu";
			-->
			</script>
	<%  end if
	  next
		xTblName = agstrCtgryData(16,xIdx)
	next
%>
</table>
</div>
<br>
<%
end if
%>
	<input type="hidden" name="hidWkTbl" value="<%=xTblName%>">
	<input type="hidden" name="hidRecCnt" value="<%=xIdx%>">
	<input type="hidden" name="hidLinkNo" value="<%=Request("hidLinkNo")%>">
	<input type="hidden" name="hidCtgryId">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidHyojiFlg">
	<input type="hidden" name="hidWkTime" value="<%=agstrWkTime%>">
	<input type="hidden" name="hidSelectID" value="<%=Request("selectID")%>">
	<input type="hidden" name="hidBtnClick">
	<input type="hidden" name="hidAddIUCode">
	<% for xIdx = 0 to 6 %>
		<input type="hidden" name="hidSentaku">
	<% next %>
	<input type="hidden" name="hidWork" value>
	<input type="hidden" name="hidMastCtgryId" value="<%=agMastCtgryId%>">
	<input type="hidden" name="gyosyaCd" value="<%=agstrGyosyaCD%>">
	<input type="hidden" name="makerCd" value="<%=Request("makerCd")%>">
	<input type="hidden" name="makerPrvCd" value="<%=agstrMakerPrvCD%>">
	<input type="hidden" name="cmGoodsCd" value="<%=agstrCmGoodsCD%>">
	<input type="hidden" name="wkMakerCdKbn" value="<%=agstrMakerCDKbn%>">
	<input type="hidden" name="wkMakerCd" value="<%=agstrMakerCD%>">
	<input type="hidden" name="wkMakerPrvCd" value="<%=agstrMakerPrvCD%>">
	<input type="hidden" name="wkCmGoodsCd" value="<%=agstrCmGoodsCD%>">
	<input type="hidden" name="hyojiFlg" value="<%=Request("hyojiFlg")%>">
	<input type="hidden" name="Kosin" value="<%=agKosin%>">
	<input type="hidden" name="SinkiFlg" value="<%=agSinkiFlg%>">
	<input type="hidden" name="GCd" value="<%=Request("GCd")%>">
	<input type="hidden" name="GSyokuzaiCd" value="<%=Request("GSyokuzaiCd")%>">
	<input type="hidden" name="JisyaSyohin" value="<%=agJishaKubun%>">

	<input type="hidden" name="hidflgSecretHin" value="<%=Request("hidflgSecretHin")%>">
	<input type="hidden" name="hidflgSecretKak" value="<%=Request("hidflgSecretKak")%>">
	<input type="hidden" name="hidTmpReadFlg" value=1> <%'1:添付読込ﾃﾞｰﾀ%>
	<input type="hidden" name="hidTransferFlg" value=<%=Request("hidTransferFlg")%>>
	<input type="hidden" name="hidKanrenUserID" value=<%=agKanrenUserID%>>
	<input type="hidden" name="hidTblFlg" value=<%=agblTblFlg%>>
	<input type="hidden" name="hidFdbFlg" value=<%=agFdbFlg%>>
	<input type="hidden" name="hidHyoujyunzeiritsu" value="<%=Request("hidHyoujyunzeiritsu")%>">
	<input type="hidden" name="hidKeigenzeiritsu" value="<%=Request("hidKeigenzeiritsu")%>">
	<%if agstrWkTble = "M_FDB商品情報_商品基本他" or agstrWkTble = "WM_FDB商品情報_商品基本他" then%>
	<input type="hidden" name="hidTransferMakerName" value="<%=agstrTransferMakerName%>">
	<input type="hidden" name="hidTransferItemName" value="<%=agstrTransferItemName%>">
	<input type="hidden" name="hidTransferMakerItemKana" value="<%=agstrTransferMakerItemKana%>">
	<%else%>
	<input type="hidden" name="hidTransferMakerName" value="<%=Request("hidTransferMakerName")%>">
	<input type="hidden" name="hidTransferItemName" value="<%=Request("hidTransferItemName")%>">
	<input type="hidden" name="hidTransferMakerItemKana" value="<%=Request("hidTransferMakerItemKana")%>">
	<%end if%>
	<%'複写時、複写元ﾜｰｸｷｰ情報%>
	<input type="hidden" name="hidOldWkTime" value="<%=agstrWkTime%>">
	<%'一時保存後ﾒﾆｭｰへ戻るか%>
	<input type="hidden" name="hidMenuMoveFlg" value=0>
	<% '2014/05/08 Add Start %>
	<input type="hidden" name="hidNoDataFlg" value="<%=Request("hidNoDataFlg")%>">
	<% '2014/05/08 Add End   %>
	
</form>
</body>
</html>
<%
end sub
%>

<% 
sub asGazoEditHTML()
'************************************************************************
'*  関数名      : asGazoEditHTML() 
'*  機能概要    : 登録画像画面表示
'*  引数        : なし
'*  備考        :
'*  更新履歴    : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*              : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xIdx2
Dim xTblName
Dim xName		'要素名
Dim xRecCnt		'表示項目数

%>
<body onload="afModoruRecimgDisp(<%=Request("hyojiFlg")%>);afShinkiimg2(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');parent.fraTitle.asjSubWinOpenError('<%=agstrWkTime%>',<%=agstrErrPopup%>);" onunload="asUnload();">
<form name="frmMeisai" action="meisai.asp" method="post" target="fraMeisai">
<div style="position:absolute; left:20px;top:10px;">
<br>
<!--ﾒｯｾｰｼﾞ表示-->
<% if Request("hyojiFlg") <> "2" then %>
<font class="font03"><%=agstrMessage%></font>
<br><br>
<table width="740px" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<td width="400px">&nbsp</td>
		<td width="150px" height="30px" align="right" valign="top">
			<input type="button" value="登録実行" id="btnJikko" name="btnJikko" style="width:150px;height:23px;background-color:tomato;color:white;" onclick="asExecute(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>');">
		</td>
		<td width="150px" height="30px" align="right" valign="top">
			<input type="button" value="一時保存" id="btnHozon" name="btnHozon" style="width:150px;height:23px;background-color:darkorange;color:white;" 
			onclick="parent.fraTitle.asUnload();document.frmMeisai.hidNoDataFlg.value = 0;asSentakuSet();asExecuteHozon(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');">
		</td>
	</tr>
</table>
<% end if %>
<table width="740px" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr>
		<td class="tdHead" width="20%" align="center"><font class="font01">G01 外観情報</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G02 棚割画像(正面)</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G03 棚割画像(上面)</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G04 棚割画像(右側面)</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G05 棚割画像(左側面)</font></td>
	</tr>
	<tr>
	<% for xIdx=1 to 5 %>
		<td class="tdData" width="20%" align="center" valign="bottom" height="100px">
		<%=afGetGazoData(xIdx)%>
		</td>
	<% next %>
	</tr>
	<tr>
		<td class="tdHead" width="20%" align="center"><font class="font01">G06 棚割画像(裏面)</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G07 棚割画像(底面)</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G08 高精細画像</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G09 製造工程図</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G10 品質規格と管理基準</font></td>
	</tr>
	<tr>
	<% for xIdx=6 to 10 %>
		<td class="tdData" width="20%" align="center" valign="bottom" height="100px">
		<%=afGetGazoData(xIdx)%>
		</td>
	<% next %>

	</tr>
	<tr><font class="font01">
		<td class="tdHead" width="20%" align="center"><font class="font01">G11 ケース外観画像</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G12 調理済み外観画像</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G13 原型バラ画像</font></td>
		<td class="tdHead" width="20%" align="center"><font class="font01">G99 その他添付</font></td>
	</tr>
	<tr>
	<% for xIdx=11 to 13 %>
		<td class="tdData" width="20%" align="center" valign="bottom" height="100px">
		<%=afGetGazoData(xIdx)%>
		</td>
	<% next %>
	<td class="tdData" width="20%" align="center" valign="bottom" height="100px">
		<%=afGetGazoData(99)%>
	</td>
</table>
	<% for xIdx=0 to ubound(agstrCtgryData,2) %>
		<input type="hidden" name="hidCtgryName" value>
		<input type="hidden" name="hidCtgryData" value="<%=agstrInputData(xIdx, 0)%>">
		<% xTblName = agstrCtgryData(16,xIdx) %>
	<% next %>
	<input type="hidden" name="hidRecCnt" value="-1">
	<input type="hidden" name="hidKubun">
	<input type="hidden" name="hidBtnClick">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidHyojiFlg">
	<input type="hidden" name="hidWkTime" value="<%=agstrWkTime%>">
	<input type="hidden" name="hidSelectID" value="<%=Request("selectID")%>">
	<input type="hidden" name="hidWkTbl" value="<%=xTblName%>">
	<input type="hidden" name="hidLinkNo" value="<%=Request("hidLinkNo")%>">
	<% for xIdx = 0 to 6 %>
	<input type="hidden" name="hidSentaku">
	<% next %>
	<input type="hidden" name="hidWork" value>
	<input type="hidden" name="hidMastCtgryId" value="<%=Request("hidMastCtgryId")%>">
	<input type="hidden" name="hidCtgryId" value="<%=Request("hidCtgryId")%>">
	<input type="hidden" name="gyosyaCd" value="<%=Request("gyosyaCd")%>">
	<input type="hidden" name="makerCd" value="<%=Request("makerCd")%>">
	<input type="hidden" name="makerPrvCd" value="<%=Request("makerPrvCd")%>">
	<input type="hidden" name="cmGoodsCd" value="<%=Request("cmGoodsCd")%>">
	<input type="hidden" name="wkMakerCdKbn" value="<%=agstrMakerCDKbn%>">
	<input type="hidden" name="wkMakerCd" value="<%=Request("wkMakerCd")%>">
	<input type="hidden" name="wkMakerPrvCd" value="<%=Request("wkMakerPrvCd")%>">
	<input type="hidden" name="wkCmGoodsCd" value="<%=Request("wkCmGoodsCd")%>">
	<input type="hidden" name="hyojiFlg" value="<%=Request("hyojiFlg")%>">
	<input type="hidden" name="Kosin" value="<%=agKosin%>">
	<input type="hidden" name="SinkiFlg" value="<%=agSinkiFlg%>">
	<input type="hidden" name="hidITFCode" value="<%=Request("hidITFCode")%>">
	<input type="hidden" name="GCd" value="<%=Request("GCd")%>">
	<input type="hidden" name="GSyokuzaiCd" value="<%=Request("GSyokuzaiCd")%>">
	<input type="hidden" name="JisyaSyohin" value="<%=agJishaKubun%>">
	<input type="hidden" name="hidflgSecretHin" value="<%=Request("hidflgSecretHin")%>">
	<input type="hidden" name="hidflgSecretKak" value="<%=Request("hidflgSecretKak")%>">
	<input type="hidden" name="hidTmpReadFlg" value=1> <%'1:添付読込ﾃﾞｰﾀ%>
	<input type="hidden" name="hidTransferFlg" value=<%=Request("hidTransferFlg")%>>
	<input type="hidden" name="hidKanrenUserID" value=<%=agKanrenUserID%>>
	<input type="hidden" name="hidTblFlg" value=<%=agblTblFlg%>>
	<input type="hidden" name="hidHyoujyunzeiritsu" value="<%=Request("hidHyoujyunzeiritsu")%>">
	<input type="hidden" name="hidKeigenzeiritsu" value="<%=Request("hidKeigenzeiritsu")%>">
	<input type="hidden" name="hidFdbFlg" value=<%=Request("hidFdbFlg")%>>
	<input type="hidden" name="hidTransferMakerName" value="<%=Request("hidTransferMakerName")%>">
	<input type="hidden" name="hidTransferItemName" value="<%=Request("hidTransferItemName")%>">
	<input type="hidden" name="hidTransferMakerItemKana" value="<%=Request("hidTransferMakerItemKana")%>">
	
	<%'複写時、複写元ﾜｰｸｷｰ情報%>
	<input type="hidden" name="hidOldWkTime" value="<%=agstrWkTime%>">
	<%'一時保存後ﾒﾆｭｰへ戻るか%>
	<input type="hidden" name="hidMenuMoveFlg" value=<%=Request("hidMenuMoveFlg")%>>
	<% '2014/05/08 Add Start %>
	<input type="hidden" name="hidNoDataFlg" value="<%=Request("hidNoDataFlg")%>">
	<% '2014/05/08 Add End   %>
</div>
</form>
</body>
</html>

<%
end sub
%>

<% 
'2014/05/08 Upd Start
'sub asHozonEditHTML()
sub asHozonEditHTML(ByVal apstrNoData)
'2014/05/08 Upd End
'************************************************************************
'*  関数名　　: asHozonEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 一時保存成功時、遷移選択画面
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/07/07 Rev 10.6.29 新規作成  by M.Iiduka
'*            : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'************************************************************************
Dim xIdx
%>
<body onload="afModoruRecimgDisabled();afShinkiimg2(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');afDeleteimg3(1);afFukusyaimg3(<%=Request("hyojiFlg")%>);afSyokuzaiimg3(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');" onunload="asUnload();">
<form name="frmMeisai" action="meisai.asp" method="post" target="fraMeisai">
<% '2014/05/08 Upd Start %>
<% '<table width="100%" height="100px"><tr align="center"><td><font class="font03">一時保存しました。</font></td></tr></table> %>
<% if apstrNoData then %>
<table width="100%" height="100px"><tr align="center"><td><font class="font03">全ての項目が未入力の為、一時保存は行われません。</font></td></tr></table>
<% else %>
<table width="100%" height="100px"><tr align="center"><td><font class="font03">一時保存しました。</font></td></tr></table>
<% end if %>
<% '2014/05/08 Upd End   %>
<table width="100%" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<td width="40%" height="30px" align="right" valign="top">
			<input type="button" value="戻る" id="btnBack" name="btnBack" style="width:150px;height:23px;background-color:tomato;color:white;" 
			onclick="afDeleteimg2(1);asHozonNext(0);">
		</td>
		<td width="10%"></td>
		<td width="40%" height="30px" align="left" valign="top">
			<input type="button" value="処理一覧" id="btnList" name="btnList" style="width:150px;height:23px;background-color:tomato;color:white;" 
			onclick="parent.fraCommand.frmCommand.hidTmpReadFlg.value=0;asHozonNext(1);">
		</td>
	</tr>
</table>
	<input type="hidden" name="hidRecCnt" value="0">
	<input type="hidden" name="hyojiFlg" value="<%=Request("hyojiFlg")%>">
	<input type="hidden" name="hidHyojiFlg">
	<input type="hidden" name="hidPhase">
	<% for xIdx = 0 to 6 %>
	<input type="hidden" name="hidSentaku">
	<% next %>
	<input type="hidden" name="hidMastCtgryId" value="0">
	<input type="hidden" name="hidCtgryId" value="0">
	<input type="hidden" name="hidTmpDateTime" value="<%=agHozonData(0)%>">
	<input type="hidden" name="hidTmpGyosyaCD" value="<%=agHozonData(1)%>">
	<input type="hidden" name="hidTmpKigyoCD" value="<%=agHozonData(2)%>">
	<input type="hidden" name="hidTmpMakerCD" value="<%=agHozonData(3)%>">
	<input type="hidden" name="hidTmpMakerPvCD" value="<%=agHozonData(4)%>">
	<input type="hidden" name="hidTmpShohinCD" value="<%=agHozonData(5)%>">
	<input type="hidden" name="Kosin" value="1">
	<input type="hidden" name="gyosyaCd" value="<%=Request("gyosyaCd")%>">
	<input type="hidden" name="makerCd" value="<%=agHozonData(3)%>">
	<input type="hidden" name="makerPrvCd" value="<%=agHozonData(4)%>">
	<input type="hidden" name="cmGoodsCd" value="<%=agHozonData(5)%>">
	<input type="hidden" name="wkMakerCdKbn" value="<%=agHozonData(6)%>">
	<input type="hidden" name="wkMakerCd" value="<%=agHozonData(3)%>">
	<input type="hidden" name="wkMakerPrvCd" value="<%=agHozonData(4)%>">
	<input type="hidden" name="wkCmGoodsCd" value="<%=agHozonData(5)%>">
	<input type="hidden" name="hidWkTime" value="<%=agHozonData(0)%>">
	<input type="hidden" name="hidWork" value="hozon">
	<input type="hidden" name="GCd" value="<%=Request("GCd")%>">
	<% '2014/05/08 Add Start %>
	<input type="hidden" name="GSyokuzaiCd" value="<%=Request("GSyokuzaiCd")%>">
	<% '2014/05/08 Add End   %>
	<input type="hidden" name="hidLinkNo">
	<input type="hidden" name="hidTmpReadFlg" value="<%=Request("hidTmpReadFlg")%>">
	<input type="hidden" name="hidWkTbl">
	<input type="hidden" name="hidflgSecretHin" value="<%=Request("hidflgSecretHin")%>">
	<input type="hidden" name="hidflgSecretKak" value="<%=Request("hidflgSecretKak")%>">
	<input type="hidden" name="hidTransferFlg" value=<%=Request("hidTransferFlg")%>>
	<input type="hidden" name="hidKanrenUserID" value=<%=agKanrenUserID%>>
	<input type="hidden" name="hidTblFlg" value=<%=agblTblFlg%>>
	<input type="hidden" name="hidHyoujyunzeiritsu" value="<%=Request("hidHyoujyunzeiritsu")%>">
	<input type="hidden" name="hidKeigenzeiritsu" value="<%=Request("hidKeigenzeiritsu")%>">
	<input type="hidden" name="hidFdbFlg" value=<%=Request("hidFdbFlg")%>>
	<input type="hidden" name="hidTransferMakerName" value="<%=Request("hidTransferMakerName")%>">
	<input type="hidden" name="hidTransferItemName" value="<%=Request("hidTransferItemName")%>">
	<input type="hidden" name="hidTransferMakerItemKana" value="<%=Request("hidTransferMakerItemKana")%>">
	<%'一時保存後ﾒﾆｭｰへ戻るか%>
	<input type="hidden" name="hidMenuMoveFlg" value=<%=Request("hidMenuMoveFlg")%>>
	<% '2014/05/08 Add Start %>
	<input type="hidden" name="hidNoDataFlg" value="<%=Request("hidNoDataFlg")%>">
	<% '2014/05/08 Add End   %>
</form>
</body>
</html>

<%
end sub
%>

<% 
sub asGazoMeisaiHTML()
'************************************************************************
'*  関数名　　: asGazoMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 登録画像画面表示（明細）
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*            : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xIdx2
Dim xTblName
Dim xName		'要素名
Dim xRecCnt		'表示項目数
Dim xKubun		'画像区分
Dim xColumId
Dim xFontId

%>
<body onload="afModoruRecimgDisabled();afShinkiimg2(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');" onunload="asUnload();">
<form name="frmMeisai" action="meisai.asp" method="post" target="fraMeisai">
<br>
<div style="position:absolute; top:10px;width:720px;left:10px;">
<% if agstrMessage<>"" then %>
<!--ﾒｯｾｰｼﾞ表示-->
<font class="font03"><%=agstrMessage%></font>
<br>
<% end if %>
<br>
<div style="position:absolute;left:10px;top:20px;">
<table width="300px" align="left" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<td class="tdHeadHissu" align="left" valign="top">&nbsp;&nbsp;&nbsp;&nbsp;</td>
		<td align="left" valign="top">
			<font class="fontHissuSetsumei">&nbsp;：入力必須項目</font>
		</td>
	</tr>
</table>
</div>
<table width="775px" align="center" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<td width="50%" height="30px" align="right" valign="top">
			<% if Request("hyojiFlg")<>"2" then %>
			<input type="button" value="設　　定" id="btnModoru" name="btnModoru" style="width:150px;height:23px;background-color:tomato;color:white;" 
			onclick="if (afInputChk(0,'upload',<%=Request("hidKubun")%>)){asSetFileKbn(<%=Request("hidKubun")%>);asUpload(<%=Request("hidKubun")%>);}">&nbsp;
			<% else %>
			<input type="button" value="戻る" id="btnModoru" name="btnModoru" style="width:150px;height:23px;background-color:tomato;color:white;" onclick="asBack(<%=Request("hidKubun")%>);">&nbsp;			
			<% end if %>
		</td>
	</tr>
</table>
<% if Request("hyojiFlg")<>"2" then %>
<iframe SRC="fileupload.asp?hidWkTime=<%=agstrWkTime%>&amp;hidKubun=<%=Request("hidKubun")%>&amp;gyosyaCd=<%=Request("gyosyaCd")%>&amp;wkMakerCd=<%=Request("wkMakerCd")%>&amp;wkMakerPrvCd=<%=Request("wkMakerPrvCd")%>&amp;wkCmGoodsCd=<%=Request("wkCmGoodsCd")%>&amp;hyojiFlg=<%=agstrHyojiFlg%>" name="frmUpload" frameborder="outo" bordercolor="0000ff" scrolling="auto" marginwidth="0" marginheight="0" width="100%" height="40" align="center">
</iframe>
<% select case  Request("hidKubun") %>
<% case 9, 10,99 %>
<table width="775px" align="center" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<td width="50%" height="30px" align="right" valign="top">
			<input type="button" value="戻る" id="btnModoru2" name="btnModoru2" style="width:70px;height:23px;background-color:tomato;color:white;" onclick="hidModoru.value='modoru';asUpload(9);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; 
		</td>
	</tr>
</table>
<% case else %>
<table width="775px" align="center" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<td width="50%" height="30px" align="right" valign="top">
			<input type="button" value="戻る" id="btnModoru2" name="btnModoru2" style="width:70px;height:23px;background-color:tomato;color:white;" onclick="hidModoru.value='modoru';asUpload(9);">&nbsp; 
			<input type="reset" value="リセット" id="btnClear" name="btnClear" style="width:70px;height:23px;background-color:tomato;color:white;">&nbsp; 
		</td>
	</tr>
</table>
<% end select %>
<input type="hidden" name="hidModoru">
<% end if %>
</div>
<% if Request("hyojiFlg")<>"2" then %>
<div style="overflow-y:auto; height:70%; position:absolute; top:120px;width:720px;left:10px;">
<% else %>
<div style="overflow-y:auto; height:70%; position:absolute; top:60px;width:720px;left:10px;">
<% end if %>
<%
'画像区分が9か10以外の場合
select case  Request("hidKubun")
case 9,10,99
%>
<input type="hidden" name="hidCtgryName">
<%
case else
%>
<table width="775px" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
<%
	'取得ﾃﾞｰﾀ分の項目表示
	xTblName = ""
	for xIdx=0 to ubound(agstrCtgryData,2)
		xColumId = "tdColumn" & xIdx
		xFontId = "fontName" & xIdx
%>
	<tr>
		<% if agstrCtgryData(18,xIdx)="0" then	'常表示項目(ｶﾃｺﾞﾘｰCd=0)の場合 %>
			<td id="<%=xColumId%>" class="tdHeadNormal" width="40%">
		<% else %>
			<td id="<%=xColumId%>" class="tdHeadSonota" width="40%">		
		<% end if %>
		<% if agstrCtgryData(15,xIdx)<>"" then	'注釈ﾎﾟｯﾌﾟｱｯﾌﾟ<>""の場合リンクをはる %>
			&nbsp;&nbsp;<a id="<%=xFontId%>" class="fontNormal" href="javascript:asjSubWinOpenC(<%=agstrCtgryData(0,xIdx)%>,<%=agMastCtgryId%>)">
			<%=agstrCtgryData(1,xIdx)%></a></td>
		<% else		'注釈ﾎﾟｯﾌﾟｱｯﾌﾟ無しの場合 %>
		&nbsp;&nbsp;<font id="<%=xFontId%>" class="fontNormal"><%=agstrCtgryData(1,xIdx)%></font></td>
		<% end if %>
		<input type="hidden" name="hidCtgryName" value="<%=agstrCtgryData(1,xIdx)%>">
		<%if Request("hyojiFlg")<>"2" then%>
			<%if xIdx = 4 then	'画像区分
				if  len(Request("hidKubun")) = 1 then
					xKubun = "G0" & Request("hidKubun")
				else
					xKubun = "G" & Request("hidKubun")
				end if
				agstrInputData(xIdx, 0) = xKubun
		    %>
		    <td class="tdData" width="60%">&nbsp;&nbsp;
			<input type="text" name="input5" value="<%=xKubun%>" disabled>		
		　　<%else%>
				<% if asSetHikoukai(cint(agstrCtgryData(0,xIdx))) = 1 then %>
						<td bgcolor="gray" width="60%">&nbsp;&nbsp;
						<font color="white">非公開</font>
				<% elseif asSetHikoukai(cint(agstrCtgryData(0,xIdx))) = 2 then %>
						<td class="tdData" width="60%">&nbsp;&nbsp;
				<% else %>
					<td class="tdData" width="60%">&nbsp;&nbsp;
					<%=afGetInputType(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, 0, xName)%>
				<% end if %>
		　　<%end if%>
		<%else %>
			<% if asSetHikoukai(cint(agstrCtgryData(0,xIdx))) = 1 then %>
					<td bgcolor="gray" width="60%">&nbsp;&nbsp;
					<font color="white">非公開</font>
			<% elseif asSetHikoukai(cint(agstrCtgryData(0,xIdx))) = 2 then %>
					<td class="tdData" width="60%">&nbsp;&nbsp;
			<% else %>
				<td class="tdData" width="60%">&nbsp;&nbsp;
				<%=afGetInspectData(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)), xIdx, 0)%>
			<% end if %>
		<%end if%>
		
		</td>
		<!-- 隠し項目(項目名･入力ﾃﾞｰﾀ･ﾁｪｯｸ用桁数･ﾁｪｯｸ_必須･ﾁｪｯｸ_数値･ﾁｪｯｸ_日付･ﾁｪｯｸ_半角･ﾁｪｯｸ_全角･ﾁｪｯｸ_小文字･ﾁｪｯｸ_指定文字･ﾁｪｯｸ_改行ｺｰﾄﾞ･JavaScript関数名･型区分) -->
		<input type="hidden" name="hidCtgryInputName" value="<%=xName%>">
		<% if agstrCtgryData(2, xIdx)="1" and agstrCtgryData(19, xIdx)="1" and (agstrInputData(xIdx, 0)="" or isnull(agstrInputData(xIdx, 0))) then %>
		<input type="hidden" name="hidCtgryData" value="<%=afGetSelectCode(cint(agMastCtgryId), cint(agstrCtgryData(0,xIdx)))%>">
		<% else %>
		<input type="hidden" name="hidCtgryData" value="<%=agstrInputData(xIdx, 0)%>">
		<% end if %>
		<input type="hidden" name="hidKetasu" value="<%=agstrCtgryData(4,xIdx)%>">
		<input type="hidden" name="hidHissu" value="<%=agstrCtgryData(5,xIdx)%>">
		<input type="hidden" name="hidSuuti" value="<%=agstrCtgryData(6,xIdx)%>">
		<input type="hidden" name="hidHiduke" value="<%=agstrCtgryData(7,xIdx)%>">
		<input type="hidden" name="hidHankaku" value="<%=agstrCtgryData(8,xIdx)%>">
		<input type="hidden" name="hidZenkaku" value="<%=agstrCtgryData(9,xIdx)%>">
		<input type="hidden" name="hidKomoji" value="<%=agstrCtgryData(10,xIdx)%>">
		<input type="hidden" name="hidSiteimoji" value="<%=agstrCtgryData(11,xIdx)%>">
		<input type="hidden" name="hidKaigyo" value="<%=agstrCtgryData(12,xIdx)%>">
		<input type="hidden" name="hidJavascript" value="<%=agstrCtgryData(13,xIdx)%>">
		<input type="hidden" name="hidKataKubun" value="<%=agstrCtgryData(17,xIdx)%>">
	</tr>
	<%'必須項目は背景色を変える%>
	<%if CStr(agstrCtgryData(5,xIdx)) = "1" then '共通の必須項目%>
		<script language="JavaScript">
		<!--
		document.getElementById("<%=xColumId%>").className = "tdHeadHissu";
		document.getElementById("<%=xFontId%>").className = "fontHissu";
		-->
		</script>
	<%end if%>
	<%for xIdx2=0 to agHissDataCnt - 1 '企業／仕入先／メーカーごとに設定された必須項目
		if CStr(agstrHissData(0,xIdx2)) = CStr(agstrCtgryData(0,xIdx)) then%>
			<script language="JavaScript">
			<!--
			document.getElementById("<%=xColumId%>").className = "tdHeadHissu";
			document.getElementById("<%=xFontId%>").className = "fontHissu";
			-->
			</script>
	<%  end if
	  next
		xTblName = agstrCtgryData(16,xIdx)
	next	
%>
</table>
<%
end select
%>
	<input type="hidden" name="hidWkTbl" value="<%=xTblName%>">
	<input type="hidden" name="hidRecCnt" value="<%=xIdx%>">
	<input type="hidden" name="hidKubun">
	<input type="hidden" name="hidBtnClick">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidHyojiFlg">
	<input type="hidden" name="hidCtgryId">
	<input type="hidden" name="hidWkTime" value="<%=agstrWkTime%>">
	<input type="hidden" name="hidSelectID" value="<%=Request("selectID")%>">
	<input type="hidden" name="hidLinkNo" value="<%=Request("hidLinkNo")%>">
	<% for xIdx = 0 to 6 %>
	<input type="hidden" name="hidSentaku">
	<% next %>
	<input type="hidden" name="hidWork">
	<input type="hidden" name="hidMastCtgryId" value="<%=Request("hidMastCtgryId")%>">
	<input type="hidden" name="hyojiFlg" value="<%=Request("hyojiFlg")%>">
	<input type="hidden" name="gyosyaCd" value="<%=Request("gyosyaCd")%>">
	<input type="hidden" name="makerCd" value="<%=Request("makerCd")%>">
	<input type="hidden" name="makerPrvCd" value="<%=Request("makerPrvCd")%>">
	<input type="hidden" name="cmGoodsCd" value="<%=Request("cmGoodsCd")%>">
	<input type="hidden" name="wkMakerCdKbn" value="<%=agstrMakerCDKbn%>">
	<input type="hidden" name="wkMakerCd" value="<%=Request("wkMakerCd")%>">
	<input type="hidden" name="wkMakerPrvCd" value="<%=Request("wkMakerPrvCd")%>">
	<input type="hidden" name="wkCmGoodsCd" value="<%=Request("wkCmGoodsCd")%>">
	<input type="hidden" name="Kosin" value="<%=agKosin%>">
	<input type="hidden" name="SinkiFlg" value="<%=agSinkiFlg%>">
	<input type="hidden" name="hidITFCode" value="<%=Request("hidITFCode")%>">
	<input type="hidden" name="fileKbn">
	<input type="hidden" name="GCd" value="<%=Request("GCd")%>">
	<input type="hidden" name="GSyokuzaiCd" value="<%=Request("GSyokuzaiCd")%>">
	<input type="hidden" name="JisyaSyohin" value="<%=agJishaKubun%>">
	<input type="hidden" name="hidTmpReadFlg" value=1> <%'1:添付読込ﾃﾞｰﾀ%>
	<input type="hidden" name="hidflgSecretHin" value="<%=Request("hidflgSecretHin")%>">
	<input type="hidden" name="hidflgSecretKak" value="<%=Request("hidflgSecretKak")%>">
	<input type="hidden" name="hidTransferFlg" value=<%=Request("hidTransferFlg")%>>
	<input type="hidden" name="hidKanrenUserID" value=<%=agKanrenUserID%>>
	<input type="hidden" name="hidTblFlg" value=<%=agblTblFlg%>>
	<input type="hidden" name="hidHyoujyunzeiritsu" value="<%=Request("hidHyoujyunzeiritsu")%>">
	<input type="hidden" name="hidKeigenzeiritsu" value="<%=Request("hidKeigenzeiritsu")%>">
	<input type="hidden" name="hidFdbFlg" value=<%=Request("hidFdbFlg")%>>
	<input type="hidden" name="hidTransferMakerName" value="<%=Request("hidTransferMakerName")%>">
	<input type="hidden" name="hidTransferItemName" value="<%=Request("hidTransferItemName")%>">
	<input type="hidden" name="hidTransferMakerItemKana" value="<%=Request("hidTransferMakerItemKana")%>">
	
	<%'複写時、複写元ﾜｰｸｷｰ情報%>
	<input type="hidden" name="hidOldWkTime" value="<%=agstrWkTime%>">
	<%'一時保存後ﾒﾆｭｰへ戻るか%>
	<input type="hidden" name="hidMenuMoveFlg" value=<%=Request("hidMenuMoveFlg")%>>
	<% '2014/05/08 Add Start %>
	<input type="hidden" name="hidNoDataFlg" value="<%=Request("hidNoDataFlg")%>">
	<% '2014/05/08 Add End   %>
<br>
</div>
</form>
</body>
</html>

<%
end sub
%>

<% 
sub asEditHTMLWork()
'************************************************************************
'*  関数名　　: asEditHTMLWork() 
'*  版数　　　: 001
'*  機能概要　: 一時保存/未完了ﾃﾞｰﾀ表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*            : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'************************************************************************
Dim xIdx
Dim xJmpFlg
Dim xTemp
Dim xSql	
%>
<body onload="afModoruRecimgDisabled();afDeleteimg3(<%=Request("hyojiFlg")%>);afSyokuzaiimg3(0,'<%=agKanrenUserID%>','<%=agblTblFlg%>');afFukusyaimg3(<%=Request("hyojiFlg")%>);" 
onunload="asUnload();parent.fraTitle.asUnload();">
<div style="height:100%;overflow-y:auto;">
<br>
<form name="frmMeisai" action="meisai.asp" method="post" target="fraMeisai">

<table width="100%" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<td align="right" height="30px" valign="top">
		<%
		if Request("hyojiFlg")="0" then
		%>
			<input type="button" value="新規入力" id="btnNew" name="btnNew" style="width:150px;height:23px;background-color:tomato;color:white;" onclick="asNewBtnClick();">
		<%
		else
		%>
			<input type="button" value="更新続行" id="btnUpd" name="btnupd" style="width:150px;height:23px;background-color:tomato;color:white;" onclick="asUpdBtnClick();">
		<%
		end if
		%>
		</td>
	</tr>
</table>
<%
if agintMeisaiFlg2 = 1 then
%>
<!--ﾒｯｾｰｼﾞ表示-->
<table width="100%" border="0" cellspacing="0" cellpadding="0">
<font class="font03">
&nbsp;||一時保存データ<br>
&nbsp;&nbsp;一時保存されたデータがあります。<br>
&nbsp;&nbsp;登録の続きを行う場合は、下のリストから登録を行うデータをクリックしてください。<br><br>
</font>
</table>
<!--ﾜｰｸﾃﾞｰﾀ表示-->
<table width="100%" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr nowrap>
		<td class="tdHead" width="70px">&nbsp;</td>
		<td class="tdHead" align="center"><font class="font01">保存日時</font></td>
		<td class="tdHead" align="center"><font class="font01">メーカーコード</font></td>
		<td class="tdHead" align="center"><font class="font01">メーカープライベートコード</font></td>
		<td class="tdHead" align="center"><font class="font01">共通商品コード</font></td>
		<td class="tdHead" align="center"><font class="font01">メーカー正式商品名(カナ)</font></td>
		<td class="tdHead" align="center"><font class="font01">ITF</font></td>
		<td class="tdHead" align="center"><font class="font01">内訳</font></td>
		<td class="tdHead" align="center"><font class="font01">画像</font></td>
	</tr>
<%
	for xIdx=0 to ubound(agstrTmpData,2)
		'新規登録でかつ同ｷｰﾃﾞｰﾀが既にﾏｽﾀに存在する場合は次ﾚｺｰﾄﾞへ
%>
	<tr>
		<td class="tdData">
			<input type="button" align="center" style="width:100%" name="btnRead<%=xIdx%>" id="btnRead<%=xIdx%>" value="読 込" 
			onclick="parent.fraCommand.frmCommand.hidTmpReadFlg.value=1;afReadTmpData(<%=xIdx%>);">
		</td>
		<td class="tdData" align="center"><%=left(agstrTmpData(0,xIdx),16)%></td>
		<td class="tdData">&nbsp;<%=agstrTmpData(1,xIdx)%></td>
		<td class="tdData">&nbsp;<%=agstrTmpData(2,xIdx)%></td>
		<td class="tdData">&nbsp;<%=agstrTmpData(3,xIdx)%></td>
		<td class="tdData">&nbsp;<%=agstrTmpData(4,xIdx)%></td>
		<td class="tdData" align="center"><%=agstrTmpData(5,xIdx)%></td>
		<td class="tdData" align="center"><%=agstrTmpData(6,xIdx)%></td>
		<td class="tdData" align="center"><%=agstrTmpData(7,xIdx)%></td>
		<input type="hidden" name="hidTmpDateTime" value="<%=agstrTmpData(0,xIdx)%>">
		<input type="hidden" name="hidTmpGyosyaCD" value="<%=agstrTmpData(8,xIdx)%>">
		<input type="hidden" name="hidTmpKigyoCD" value="<%=agstrTmpData(9,xIdx)%>">
		<input type="hidden" name="hidTmpMakerCD" value="<%=agstrTmpData(1,xIdx)%>">
		<input type="hidden" name="hidTmpMakerPvCD" value="<%=agstrTmpData(2,xIdx)%>">
		<input type="hidden" name="hidTmpShohinCD" value="<%=agstrTmpData(3,xIdx)%>">
	</tr>
<%
	next
end if
%>
</table>
<br><br>
<table width="100%" border="0" cellspacing="0" cellpadding="0">
<%
if agintMeisaiFlg = 1 then
%>
<!--ﾒｯｾｰｼﾞ表示-->
<font class="font03">
&nbsp;||更新未完了データ<br>
&nbsp;&nbsp;更新処理が未完了のデータがあります。<br>
&nbsp;&nbsp;登録の続きを行う場合は、下のリストから登録を行うデータをクリックしてください。<br>
&nbsp;&nbsp;※同じユーザにて複数ログインしている場合、他の人が入力途中のデータが表示されている可能性がありますのでご注意ください。
<br><br>
</font>
</table>
<!--ﾜｰｸﾃﾞｰﾀ表示-->
<table width="100%" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr nowrap>
		<td class="tdHead" width="70px">&nbsp;</td>
		<td class="tdHead" align="center"><font class="font01">操作日時</font></td>
		<td class="tdHead" align="center"><font class="font01">メーカーコード</font></td>
		<td class="tdHead" align="center"><font class="font01">メーカープライベートコード</font></td>
		<td class="tdHead" align="center"><font class="font01">共通商品コード</font></td>
		<td class="tdHead" align="center"><font class="font01">メーカー正式商品名(カナ)</font></td>
		<td class="tdHead" align="center"><font class="font01">ITF</font></td>
		<td class="tdHead" align="center"><font class="font01">内訳</font></td>
		<td class="tdHead" align="center"><font class="font01">画像</font></td>
	</tr>
<%
	for xIdx=0 to ubound(agstrWorkData,2)
		'新規登録でかつ同ｷｰﾃﾞｰﾀが既にﾏｽﾀに存在する場合は次ﾚｺｰﾄﾞへ
		xJmpFlg = 0
		if Request("hyojiFlg")="0" then
			xSql = "SELECT 業者CD FROM M_FDB商品情報_商品基本他 WHERE "
			xSql = xSql & "業者CD=" & agstrGyosyaCd				
			xSql = xSql & " AND メーカーコード='" & agstrWorkData(1,xIdx) & "'"
			xSql = xSql & " AND メーカープライベートコード='" & agstrWorkData(2,xIdx) & "'"
			xSql = xSql & " AND 共通商品コード='" & agstrWorkData(3,xIdx) & "'"
			select case cfGetSearchData(xSql,xTemp,false)
			case SQL_SUCCESS
				xJmpFlg = 1
			end select
		end if
%>
	<% if xJmpFlg = 0 then %>
	<tr>
		<td class="tdData">
			<input type="button" align="center" style="width:100%" name="btnRead<%=xIdx%>" id="btnRead<%=xIdx%>" value="読 込" 
			onclick="parent.fraCommand.frmCommand.hidTmpReadFlg.value=0;afReadWKData(<%=xIdx%>);">
		</td>
		<td class="tdData" align="center"><%=left(agstrWorkData(0,xIdx),16)%></td>
		<td class="tdData">&nbsp;<%=agstrWorkData(1,xIdx)%></td>
		<td class="tdData">&nbsp;<%=agstrWorkData(2,xIdx)%></td>
		<td class="tdData">&nbsp;<%=agstrWorkData(3,xIdx)%></td>
		<td class="tdData">&nbsp;<%=agstrWorkData(4,xIdx)%></td>
		<td class="tdData" align="center"><%=agstrWorkData(5,xIdx)%></td>
		<td class="tdData" align="center"><%=agstrWorkData(6,xIdx)%></td>
		<td class="tdData" align="center"><%=agstrWorkData(7,xIdx)%></td>
		<input type="hidden" name="hidWKSessionID" value="<%=agstrWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKDateTime" value="<%=agstrWorkData(0,xIdx)%>">
		<input type="hidden" name="hidWKGyosyaCD" value="<%=agstrWorkData(9,xIdx)%>">
		<input type="hidden" name="hidWKMakerCDKbn" value="<%=agstrWorkData(10,xIdx)%>">
		<input type="hidden" name="hidWKMakerCD" value="<%=agstrWorkData(1,xIdx)%>">
		<input type="hidden" name="hidWKMakerPvCD" value="<%=agstrWorkData(2,xIdx)%>">
		<input type="hidden" name="hidWKShohinCD" value="<%=agstrWorkData(3,xIdx)%>">
	</tr>
	<% else %>
		<input type="hidden" name="hidWKSessionID" value="<%=agstrWorkData(8,xIdx)%>">
		<input type="hidden" name="hidWKDateTime" value="<%=agstrWorkData(0,xIdx)%>">
		<input type="hidden" name="hidWKGyosyaCD" value="<%=agstrWorkData(9,xIdx)%>">
		<input type="hidden" name="hidWKMakerCDKbn" value="<%=agstrWorkData(10,xIdx)%>">
		<input type="hidden" name="hidWKMakerCD" value="<%=agstrWorkData(1,xIdx)%>">
		<input type="hidden" name="hidWKMakerPvCD" value="<%=agstrWorkData(2,xIdx)%>">
		<input type="hidden" name="hidWKShohinCD" value="<%=agstrWorkData(3,xIdx)%>">
	<% end if %>
<%
	next
end if
%>
</table>
	<input type="hidden" name="hidRecCnt" value="0">
	<input type="hidden" name="hidWkTime">
	<input type="hidden" name="hidCtgryId">
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hidHyojiFlg">
	<input type="hidden" name="hidWKReadIndex">
	<input type="hidden" name="hidBtnClick">
	<input type="hidden" name="hidSelectID" value="<%=Request("selectID")%>">
	<input type="hidden" name="hidLinkNo" value>
	<% for xIdx = 0 to 6 %>
	<input type="hidden" name="hidSentaku">
	<% next %>
	<input type="hidden" name="hidWork" value="work">
	<input type="hidden" name="hidMastCtgryId" value="0">
	<input type="hidden" name="hyojiFlg" value="<%=Request("hyojiFlg")%>">
	<input type="hidden" name="Kosin" value="1">
	<input type="hidden" name="SinkiFlg" value="<%=agSinkiFlg%>">
	<input type="hidden" name="hidITFCode" value="<%=Request("hidITFCode")%>">
	<input type="hidden" name="GCd" value="<%=Request("GCd")%>">
	<input type="hidden" name="GSyokuzaiCd" value="<%=Request("GSyokuzaiCd")%>">
	<input type="hidden" name="JisyaSyohin" value="<%=agJishaKubun%>">
	<input type="hidden" name="gyosyaCd" value="<%=Request("gyosyaCd")%>">
	<input type="hidden" name="makerCd" value="<%=Request("makerCd")%>">
	<input type="hidden" name="makerPrvCd" value="<%=Request("makerPrvCd")%>">
	<input type="hidden" name="cmGoodsCd" value="<%=Request("cmGoodsCd")%>">
	<input type="hidden" name="hidWkTbl">
	<input type="hidden" name="hidflgSecretHin" value="<%=Request("hidflgSecretHin")%>">
	<input type="hidden" name="hidflgSecretKak" value="<%=Request("hidflgSecretKak")%>">
	<input type="hidden" name="hidTransferFlg" value=<%=Request("hidTransferFlg")%>>
	<input type="hidden" name="hidKanrenUserID" value=<%=agKanrenUserID%>>
	<input type="hidden" name="hidTblFlg" value=<%=agblTblFlg%>>
	<input type="hidden" name="hidHyoujyunzeiritsu" value="<%=Request("hidHyoujyunzeiritsu")%>">
	<input type="hidden" name="hidKeigenzeiritsu" value="<%=Request("hidKeigenzeiritsu")%>">
	<input type="hidden" name="hidFdbFlg" value=<%=Request("hidFdbFlg")%>>
	<input type="hidden" name="hidTransferMakerName" value="<%=Request("hidTransferMakerName")%>">
	<input type="hidden" name="hidTransferItemName" value="<%=Request("hidTransferItemName")%>">
	<input type="hidden" name="hidTransferMakerItemKana" value="<%=Request("hidTransferMakerItemKana")%>">
	<%'一時保存後ﾒﾆｭｰへ戻るか%>
	<input type="hidden" name="hidMenuMoveFlg" value=<%=Request("hidMenuMoveFlg")%>>
	<% '2014/05/08 Add Start %>
	<input type="hidden" name="hidNoDataFlg" value="<%=Request("hidNoDataFlg")%>">
	<% '2014/05/08 Add End   %>
</form>
</div>
</body>
</html>

<%
end sub
%>

<%
Sub asMakeCtgry(ByVal apstrTitle,ByVal apstrCtgryCd)
'************************************************************************
'*  関数名　　: asMakeCtgry() 
'*  版数　　　: 001
'*  機能概要　: カテゴリー項目ボタンを表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
	Dim xOnClk
	dim xButton
	xOnClk = "asCtgryBtnClk(" & apstrCtgryCd & ")"
	xButton="btnCtgry" & apstrCtgryCd
%>
	<a onMouseOver="window.status='<%=apstrTitle%>';return true">
		<input type="button" style="width:200px;height:25px;background-color:tomato;color:white;font-size:10pt;font-weight:bold;" 
		onclick="if (afInputChk(<%=agstrHyojiFlg%>,0,0)){asSetKey(<%=Request("hyojiFlg")%>,<%=agMastCtgryId%>);asSetMastCtgryId(<%=agMastCtgryId%>);asCtgryBtnClk(<%=apstrCtgryCd%>,<%=agstrHyojiFlg%>)}" value="<%=apstrTitle%>" id="<%=xButton%>">
	</a>
<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg() 
'*  機能概要    : ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数        : apintMsgCd:ﾒｯｾｰｼﾞCD
'*  備考        :
'*  更新履歴    : 2008/11/20  新規作成  by 土井
'*              : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*              : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'*              : Rev 22.1.13  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "表示できるメニューがありません(管理者に問い合わせてください)"
	case 1
		apstrMsg = ""
	case 2
		apstrMsg = "表示できるメニューがありません"
	case 10
		apstrMsg = "登録処理が正常に終了しました。"
	case 11
		apstrMsg = "登録処理に失敗しました。"
	case 12
		apstrMsg = "データが削除されています。"
	case 13
		apstrMsg = "削除処理が正常に終了しました。"
	case 14
		apstrMsg = "削除処理に失敗しました。"
	case 15
		apstrMsg = "一時保存データ削除処理が正常に終了しました。"
	case 20
		apstrMsg = "メーカーマスタが存在しません。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
Dim xUserAgent
Dim xWideButtonWidth
    xUserAgent = LCase(Request.ServerVariables("HTTP_USER_AGENT"))
    If InStr(xUserAgent, "msie") > 0 Or InStr(xUserAgent, "trident") > 0 Then
        xWideButtonWidth = "150px"
    Else
        xWideButtonWidth = "170px"
    End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis" id="button1" name="button1">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>
<% if apintMsgCd = 10 and agstrWarnPopup > 0 then %>
	<body onload="afCommandReload(<%=Request("hyojiFlg")%>);afModoruRecimgDisabled();afShinkiimg2(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');afDeleteimg3(1);parent.fraTitle.asjSubWinOpenError('<%=agstrWkTime%>',<%=agstrWarnPopup%>);" 
	onunload="asUnload();parent.fraTitle.asUnload();">
<% else%>
	<body onload="afCommandReload(<%=Request("hyojiFlg")%>);afModoruRecimgDisabled();afShinkiimg2(<%=Request("hyojiFlg")%>,'<%=agKanrenUserID%>','<%=agblTblFlg%>');afDeleteimg3(1);" 
	onunload="asUnload();parent.fraTitle.asUnload();">
<% end if %>

<form action="meisai.asp" name="frmMeisai" method="post" target="fraMeisai">
	<center>

	<% if apintMsgCd = 10 then %>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
		<tr align="center"><td>
			<table>
		<%
		'店舗、ﾒｰｶｰ以外は[食材ﾏｽﾀに登録]表示
		if cstr(SESSION("wk_ComType")) <> cstr(CON_TENPO) and _
			cstr(SESSION("wk_ComType")) <> cstr(CON_MAKERKBN) then
		%>
			<tr>
				<td align="center" colspan=2>
					<font color="red"><strong><%=apstrMsg%></strong></font>
					<% if apintMsgCd<>12 and Request("hyojiFlg")="0" then %>
					<br><br>
					<% end if %>
				</td>
			</tr>
			<tr>
				<td align="center">
					<input type="button" value="登録内容確認" id="btnBack" name="btnBack" style="width:150px;height:23px;background-color:tomato;color:white;" 
					onclick="asResult(1,'<%=agKanrenUserID%>','<%=agblTblFlg%>');">
				</td>
				<td align="center">
					<input type="button" value="この商品を食材ﾏｽﾀに登録" id="btnBack" name="btnBack" style="width:<%=xWideButtonWidth%>;height:23px;background-color:tomato;color:white;" 
					onclick="parent.fraCommand.afSyokuzaiTouroku(<%=Request("hyojiFlg")%>,<%=Request("hidTransferFlg")%>);">
				</td>
			</tr>
		<%else%>
			<tr>
				<td align="center">
					<font color="red"><strong><%=apstrMsg%></strong></font>
					<% if apintMsgCd<>12 and Request("hyojiFlg")="0" then %>
					<br><br>
					<% end if %>
				</td>
			</tr>
			<tr>
				<td align="center">
					<input type="button" value="登録内容確認" id="btnBack" name="btnBack" style="width:150px;height:23px;background-color:tomato;color:white;" 
					onclick="asResult(0,'<%=agKanrenUserID%>','<%=agblTblFlg%>');">
				</td>
			</tr>
		<%end if%>
			</table>
		</td></tr>
		</table>
	<% else %>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" height="100%" width="100%">
		<tr align="center">
			<td>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				<% if apintMsgCd<>12 and Request("hyojiFlg")="0" then %>
				<br><br>
				<% end if %>
			</td>
		</tr>
		</table>
	<% end if %>
	

	</center>
	<input type="hidden" name="hidPhase">
	<input type="hidden" name="hyojiFlg">
	<input type="hidden" name="hidHyojiFlg">
	<input type="hidden" name="hidWkTime">	
	<input type="hidden" name="hidMastCtgryId" value="0">
	<input type="hidden" name="hidRecCnt" value="0">
	<input type="hidden" name="hidCtgryId" value="0">
	<input type="hidden" name="hidWkTbl" value>
	<input type="hidden" name="hidLinkNo" value>
	<input type="hidden" name="hidWork" value>
	<input type="hidden" name="GCd" value="<%=Request("GCd")%>">
	<input type="hidden" name="GSyokuzaiCd" value="<%=Request("GSyokuzaiCd")%>">
	<input type="hidden" name="JisyaSyohin" value="<%=agJishaKubun%>">
	<input type="hidden" name="gyosyaCd" value="<%=Request("gyosyaCd")%>">
	<input type="hidden" name="makerCd" value="<%=Request("makerCd")%>">
	<input type="hidden" name="makerPrvCd" value="<%=Request("makerPrvCd")%>">
	<input type="hidden" name="cmGoodsCd" value="<%=Request("cmGoodsCd")%>">
	<input type="hidden" name="hidTransferFlg" value=<%=Request("hidTransferFlg")%>>
	<input type="hidden" name="hidKanrenUserID" value=<%=agKanrenUserID%>>
	<input type="hidden" name="hidTblFlg" value=<%=agblTblFlg%>>
	<input type="hidden" name="hidHyoujyunzeiritsu" value="<%=Request("hidHyoujyunzeiritsu")%>">
	<input type="hidden" name="hidKeigenzeiritsu" value="<%=Request("hidKeigenzeiritsu")%>">
	<input type="hidden" name="hidFdbFlg" value=<%=Request("hidFdbFlg")%>>
	<input type="hidden" name="hidTransferMakerName" value="<%=agstrTransferMakerName%>">
	<input type="hidden" name="hidTransferItemName" value="<%=agstrTransferItemName%>">
	<input type="hidden" name="hidTransferMakerItemKana" value="<%=agstrTransferMakerItemKana%>">
	<%'一時保存後ﾒﾆｭｰへ戻るか%>
	<input type="hidden" name="hidMenuMoveFlg" value=<%=Request("hidMenuMoveFlg")%>>
	<% '2014/05/08 Add Start %>
	<input type="hidden" name="hidNoDataFlg" value="<%=Request("hidNoDataFlg")%>">
	<% '2014/05/08 Add End   %>
</form>
</body>
	
</html>
<% 
End sub
%>
