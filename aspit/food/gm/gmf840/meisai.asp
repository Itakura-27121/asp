<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: オーダブックマスタの明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'*  更新履歴　    : 2007/07/03 Ver 7.3.3  コンボ選択チェック追加・入力チェック修正   by 大庭
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<SCRIPT Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function afUpdateMsg()
{
	if (confirm("更新しますか？")==false){
		return false;
	}else{
		frmMeisai.hidUpFlg.value=1;
		return true;
	}}

function afPluschk(xObject)
{
	//マイナス入力チェック
	//メッセージ表示・セットフォーカス
	var xVal = xObject.value;
	xVal=cfChgStrToNum(xVal)    //カンマ編集を一旦はずす
	if(xVal<0)
	{
		alert("0以上を入力して下さい");
		//ロックされていない場合のみセットフォーカス
		if(xObject.disabled == false){
			xObject.focus();
		}
		return false;
	}
}
<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>
//-->
</SCRIPT>
</HEAD>

<%
call cfFormatNumber		'カンマフォーマット

Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrKensakuNm		'検索条件名称
Dim agstrSQL			'SQL文
Dim agintKensakuHoko	'検索方向
Dim agstrMeisaiData		'明細データ
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ

Dim aglngKigyoCd		'企業CD
Dim aglngTenpoCd		'店舗CD OR 業態CD
Dim agstrUserId			'ﾕｰｻﾞｰID
	
Dim agintHyojiKensu		'表示件数
Dim agintCyubunrui		'発注分類
Dim agintDaibunrui		'大分類CD
Dim agintShiiresaki		'仕入先CD
	
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agintTenpoKbn		'店舗区分
Dim agintBtnAllFlg		'全件ボタンフラグ	
Dim aglngSelPage

	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Request("selTenpoList")					'店舗コード	
	agstrUserId = Session("LogonID")
	agintHyojiKensu = Request("selKensu")					'表示件数
	agintCyubunrui	= Request("selCyubunrui")				'中分類 
	agintDaibunrui  = Request("selDaibunrui")				'大分類コード
	
	agintKensakuHoko = Request("hidKensakuHoukou")			'検索方向
	agintRcdNum		= cint(Request("hidRcdNumber"))
	agstrSessionID	= Request("hidSessionID")				'セッションID
	agstrSysDate	= Request("hidSysDate")					'作成日時
	aglngSelPage = Request("hidSelPage")
	If aglngSelPage = "" Then
		aglngSelPage = 1
	End If
	
	if Request("hidFirstFlg") = "0" then
		if not (afCreateWkData()) then 	exit sub
	else
		if not(afWkUpdate()) then exit sub					'①WKデータ更新
	end if
	
	select case Request("hidUpFlg")
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		call afGetData										'②明細表示
	'◆更新ボタン
	case "1"
		'②マスタにデータ更新
		if not (afUpdate()) then exit sub
		'③更新終了のHTML表示
		call asMsgHTML("更新が正常に終了しました","")
	end select	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001    版数を001とする  by 宮城
'*  更新履歴　: 2007/07/03 Ver 7.3.3  レイアウト修正   by 大庭
'************************************************************************
Dim xHeight
Dim i
Dim xButtonNext  '次へボタン
Dim xButtonBack  '前へボタン

	xHeight=(ubound(agvalTblData,2) + 1) * 26 + ubound(agvalTblData,2) + 1 + 41

	'HTML作成
	%>
	
<BODY OnLoad="parent.fraKensaku.document.frmKensaku.hidCmdflg.value=0;parent.fraCommand.CommandRedrawOK();afNumChk();">
	<CENTER>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<table width=100% height="<%=xHeight%>px" align=center>
	<tr><td width=430px>
<%
'改ページボタン表示判別
	select case agintResultFlg
	'ボタン表示なし
	case BUTTON_NONE
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	'最初のページ
	case BUTTON_NEXT
		xButtonBack="&nbsp;"	
		xButtonNext="<input type='button' value='次のデータ' name=btnAfter style='WIDTH:75px' onclick='if (afNumChk()){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.hidSelPage.value++;frmMeisai.submit();}'>"	
	'途中のページ
	case BUTTON_BOTH
		xButtonBack="<input type='button' value='前のデータ' name=btnBefore style='WIDTH:75px' onclick='if (afNumChk()){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.hidSelPage.value--;frmMeisai.submit();}'>"
		xButtonNext="<input type='button' value='次のデータ' name=btnAfter style='WIDTH:75px' onclick='if (afNumChk()){frmMeisai.hidKensakuHoukou.value=1;frmMeisai.hidSelPage.value++;frmMeisai.submit();}'>"
	'最後のページ
	case BUTTON_BACK
		xButtonBack="<input type='button' value='前のデータ' name=btnBefore style='WIDTH:75px' onclick='if (afNumChk()){frmMeisai.hidKensakuHoukou.value=2;frmMeisai.hidSelPage.value--;frmMeisai.submit();}'>"
		xButtonNext="&nbsp;"	
	end select
		
%>
	<!--ボタン・件数部-->
	<TABLE  width=430 ALIGN=center BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<TR>
			<TD width=100% align=center>
				<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="1">
					<TR><TD width=25% align=right><%=xButtonBack%></TD>
					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = MASTER_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = agintRcdCnt %></STRONG></FONT>
									<FONT color=white>件 (</FONT>
									<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(frmMeisai.selPage.value);">
									<%for i=1 to (clng(agintRcdCnt)+clng(agintHyojiKensu)-1)\clng(agintHyojiKensu)
										if i = clng(agintRcdNum)/clng(agintHyojiKensu)+1 then
											%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
										else
											%><OPTION value="<%=i%>"><%=i%></OPTION><%
										end if
									next%></SELECT>
									<input type="hidden" name="hidSelPage" value=<%=aglngSelPage%>>
									<FONT color=white> / <% = (agintRcdCnt + cint(agintHyojiKensu) - 1) \ cint(agintHyojiKensu) %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					<TD width=25% align=left><%=xButtonNext%></TD></TR>
				</TABLE>
			</TD>		
		</TR>
	</TABLE>
	
	<!--見出し・明細部-->
	<div id="Layer_Left" style="position:absolute; width:100%; height:100%; z-index:1; left: 5px; top: 34px;">
	<TABLE WIDTH="430px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"  
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR bgcolor=<% = MASTER_TABLE_TITLE %> height="20px">
		<TD width="100px" align="center"><FONT color=white>食材コード</FONT></TD>
		<TD width="230px" align="center"><FONT color=white>食材名称</FONT></TD>
		<TD width="100px" align="center"><FONT color=white>規格</FONT></TD></TR>
<%
	for agintI = 0 to  ubound(agvalTblData,2)
%>
	<TR bgcolor=<% = MASTER_TABLE_FIELD %> height="24px">
		<TD align="right">
			<label><%=cfSetSpace(agvalTblData(2,agintI))%></label>
			<input type="hidden" name="hidSyokuzaiCD<%=agintI%>" value="<%=agvalTblData(2,agintI)%>"></TD>
		<TD align="left">
			<p style="width:230px; height:22px;overflow: auto"><label><%=agvalTblData(3,agintI)%></label></p></TD>
		<TD align="left">
			<p style="width:100px; height:22px;overflow: auto"><label><%=cfSetSpace(agvalTblData(6,agintI))%></label></p></TD>
	</TR>
<%	
	next
%>
	</table>
	</td>
	<td>
	<div id="Layer_Right" style="position:absolute; width=100%; height:<%=xHeight%>px; overflow: auto;z-index:1; left: 436px; top: 34px;">	
	<TABLE WIDTH="580px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
		   bordercolor		=<% = MASTER_TABLE_BORDERCOLOR %> 
		   bordercolordark	=<% = MASTER_TABLE_BORDERCOLORDARK %> 
		   bordercolorlight	=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
		<TR bgcolor=<% = MASTER_TABLE_TITLE %> height="20px">		
			<TD width=100px align=center>
				<FONT color=white>自動計算区分</FONT>
			</TD>
			<TD width=80px align=center>
				<FONT color=white>発注方法</FONT>
			</TD>
			<TD width=100px align=center>
				<FONT color=white>発注点</FONT>
			</TD>
			<TD width=100px align=center>
				<FONT color=white>定量数</font>
			</TD>
			<TD width=100px align=center>
				<FONT color=white>適正在庫数</FONT>
			</TD>
			<TD width=100px align=center>
				<FONT color=white>安全在庫数</FONT>
			</TD>
		</TR>
		<%for agintI = 0 to ubound(agvalTblData,2)%>
			<TR bgcolor=<% = MASTER_TABLE_FIELD %> height="24px">
				
				<TD width=100px align=center>
					<select name="selJidoKeisanKbn<%=agintI%>">
					<%if cint(agvalTblData(7,agintI)) = 0 then%>
						<option value=0 selected></option>
					<%else%>
						<option value=0></option>
					<%end if%>
					<%if cint(agvalTblData(7,agintI)) = 1 then%>
						<option value=1 selected>支援無し</option>
					<%else%>
						<option value=1>支援無し</option>
					<%end if%>
					<%if cint(agvalTblData(7,agintI)) = 2 then%>
						<option value=2 selected>発注点</option>
					<%else%>
						<option value=2>発注点</option>
					<%end if%>
					<%if cint(agvalTblData(7,agintI)) = 3 then%>
						<option value=3 selected>予測</option>
					<%else%>
						<option value=3>予測</option>
					<%end if%>
					</select>
				</TD>
				<TD width=80px align=center>
					<select name="selHaccyuHouhou<%=agintI%>">
					<%if cint(agvalTblData(8,agintI)) = 0 then%>
						<option value=0 selected></option>
					<%else%>
						<option value=0></option>
					<%end if%>
					<%if cint(agvalTblData(8,agintI)) = 1 then%>
						<option value=1 selected>定量</option>
					<%else%>
						<option value=1>定量</option>
					<%end if%>
					<%if cint(agvalTblData(8,agintI)) = 2 then%>
						<option value=2 selected>適正</option>
					<%else%>
						<option value=2>適正</option>
					<%end if%>
					<%if cint(agvalTblData(8,agintI)) = 3 then%>
						<option value=3 selected>計算</option>
					<%else%>
						<option value=3>計算</option>
					<%end if%>
					</select>
				</TD>
				<TD width=100px align=center>
					<input type="text" style="text-align:right;" maxlength="11" name="txtHaccyuTen<%=agintI%>" size="13" value="<%=agvalTblData(9,agintI)%>"
					onchange="afChange(document.frmMeisai.txtHaccyuTen<%=agintI%>)">
				</TD>
				<TD width=100px align=center>
					<input type="text" style="text-align:right;" maxlength="11" name="txtTeiryoSu<%=agintI%>" size="13" value="<%=agvalTblData(10,agintI)%>"
					onchange="afChange(document.frmMeisai.txtTeiryoSu<%=agintI%>)">
				</TD>
				<TD width=100px align=center>
					<input type="text" style="text-align:right;" maxlength="11" name="txtTekiseiZaiko<%=agintI%>" size="13" value="<%=agvalTblData(11,agintI)%>"
					onchange="afChange(document.frmMeisai.txtTekiseiZaiko<%=agintI%>)">
				</TD>
				<TD width=100px align=center>
					<input type="text" style="text-align:right;" maxlength="11" name="txtAnzenZaiko<%=agintI%>"  size="13"value="<%=agvalTblData(12,agintI)%>"
					onchange="afChange(document.frmMeisai.txtAnzenZaiko<%=agintI%>)">
				<input type="hidden" value = "<%=agintI%>">
				</TD>
				
			</TR>
		<%next%>
	</table>
	</td></tr>
	</TABLE>

	<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>				<!--企業CD-->
	<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>				<!--ﾕｰｻﾞｰID-->
	
	<INPUT type="hidden" name="selKensu"	 value=<% = agintHyojiKensu %>>			<!--表示件数-->
	<INPUT type="hidden" name="selTenpoList" value=<% = aglngTenpoCd %>>			<!--店舗CD-->
	<INPUT type="hidden" name="selDaibunrui" value=<% = agintDaibunrui %>>			<!--大分類CD-->
	<INPUT type="hidden" name="selCyubunrui" value=<% = agintCyubunrui %>>			<!--大分類CD-->
	<INPUT type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
	<INPUT type="hidden" name="hidRcdNumber" value=<%= agintRcdNum %>>				<!--開始ﾚｺｰﾄﾞ位置-->
	<INPUT type="hidden" name="hidUpFlg"	 value="0">								<!--更新ﾌﾗｸﾞ-->
	<INPUT type="hidden" name="hidMeisaiCnt" value=<%= ubound(agvalTblData,2) %>>	<!--明細件数-->
	<INPUT type="hidden" name="hidBtnMode"	 value=<%= Request("hidBtnMode")%>>		<!--ﾎﾞﾀﾝﾓｰﾄﾞ-->
	
	<INPUT type="hidden" name="hidSessionID" value=<%= agstrSessionID %>>			<!--ｾｯｼｮﾝID-->
	<INPUT type="hidden" name="hidSysDate"	 value="<%= agstrSysDate %>">			<!--作成日時-->
	<INPUT type="hidden" name="hidFirstFlg" value="1">								
	</form>
	</CENTER>
	</BODY>
	
	</HTML>
	
	
<script language="JavaScript">
<!--

function afNumChk()
{	
	for (xIdx = 0; xIdx <= <%= ubound(agvalTblData,2) %>; xIdx++)
	{
		if (afChange(document.frmMeisai.elements['txtHaccyuTen'+xIdx])==true){
		return false;}	
		if (afChange(document.frmMeisai.elements['txtTeiryoSu'+xIdx])==true){
		return false;}	
		if (afChange(document.frmMeisai.elements['txtTekiseiZaiko'+xIdx])==true){
		return false;}	
		if (afChange(document.frmMeisai.elements['txtAnzenZaiko'+xIdx])==true){
		return false;}	
		if (afCombChk(document.frmMeisai.elements['selJidoKeisanKbn'+xIdx],document.frmMeisai.elements['selHaccyuHouhou'+xIdx])==false){
		return false;}
		asZerotoBlank(xIdx)　
	}	
	return true;			
}

function afChange(xObject)
{  
	if (cfFormatNumber(xObject,6,3,1,true)==false){return true;} //数値チェック
	if (afPluschk(xObject)==false){return true;}                 //マイナスチェック
}

function afCombChk(xJido,xHaccyu)
{
//「自動計算区分」と「発注方法」の選択組み合わせチェック
	if(xJido.value==2){
		if(xHaccyu.value==3){
		alert("自動計算区分が｢発注点｣の場合は、｢定量｣または｢適正｣を選択してください。");
		xHaccyu.focus();
		return false;
		}else{
			if(xHaccyu.value==0){
			alert("自動計算区分が｢発注点｣の場合は、｢定量｣または｢適正｣を選択してください。");
			xHaccyu.focus();
			return false;
			}
		}
	}
	if(xJido.value==3){
		if(xHaccyu.value==1){
		alert("自動計算区分が｢予測｣の場合は、｢計算｣または｢適正｣を選択してください。");
		xHaccyu.focus();
		return false;
		}else{
			if(xHaccyu.value==0){
			alert("自動計算区分が｢予測｣の場合は、｢計算｣または｢適正｣を選択してください。");
			xHaccyu.focus();
			return false;
			}
		}
	}
	if(xJido.value==1){
		if(xHaccyu.value ==0){}else{
		alert("自動計算区分が｢支援無し｣の場合は、｢発注方法｣を選択しないでください。");
		xHaccyu.focus();
		return false;
		}
	}
	if(xJido.value==0){
		if(xHaccyu.value==0){}else{
		alert("｢自動計算区分｣が選択されていません。");
		xJido.focus();
		return false;
		}
	}
}

function asZerotoBlank(xIdx){
//０の場合は表示しない(初期表示時)
	if (document.frmMeisai.elements['txtHaccyuTen'+xIdx].value == "0.000"){
		document.frmMeisai.elements['txtHaccyuTen'+xIdx].value = ""}
	if (document.frmMeisai.elements['txtTeiryoSu'+xIdx].value == "0.000"){
		document.frmMeisai.elements['txtTeiryoSu'+xIdx].value = ""}	
	if (document.frmMeisai.elements['txtTekiseiZaiko'+xIdx].value == "0.000"){
		document.frmMeisai.elements['txtTekiseiZaiko'+xIdx].value = ""}	
	if (document.frmMeisai.elements['txtAnzenZaiko'+xIdx].value == "0.000"){
		document.frmMeisai.elements['txtAnzenZaiko'+xIdx].value = ""}		
}

function MovePage(xNum)
{
	if (afNumChk()){
		frmMeisai.hidSelPage.value=frmMeisai.selPage.value;
		frmMeisai.hidKensakuHoukou.value=1;
		frmMeisai.hidRcdNumber.value=<% = agintHyojiKensu%> * (xNum - 2);
		frmMeisai.submit();
	}else{
		frmMeisai.selPage.value=frmMeisai.hidSelPage.value;
	}
}
//-->
</script>
<%
end sub
%>


<%
function afCreateWkData()
'************************************************************************
'*  関数名　　: function afCreateWkData()
'*  版数　　　: 001
'*  機能概要　: マスタよりデータ取得＆ワークに登録
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSQL
Dim apTemp()
Dim apTempCnt
Dim apobjCommand		'ｺﾏﾝﾄﾞ


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afCreateWkData=false
	'システム日付・セッションID取得
	agstrSysDate	= cfSetDatetime()
	agstrSessionID	= session.SessionID
	
	agstrSQL = "select " & agstrSessionID & ",'" & agstrSysDate & "',VM_企業店舗食材.企業食材CD"
	agstrSQL = agstrSQL & ",VM_企業店舗食材.企業食材名称,VM_企業店舗食材.企業CD,VM_企業店舗食材.店舗CD"
	agstrSQL = agstrSQL & ",case when 新仕入先開始日 >= '" & left(agstrSysDate,10) & "' then VM_企業店舗食材.規格 else VM_企業店舗食材.新規格 end"
	agstrSQL = agstrSQL & ",case when M_食材在庫情報.自動計算区分 is null then 0 else M_食材在庫情報.自動計算区分 end"
	agstrSQL = agstrSQL & ",case when M_食材在庫情報.発注方法 is null then 0 else M_食材在庫情報.発注方法 end"
	agstrSQL = agstrSQL & ",case when M_食材在庫情報.発注点 is null then 0.000 else M_食材在庫情報.発注点 end"
	agstrSQL = agstrSQL & ",case when M_食材在庫情報.定量数 is null then 0.000 else M_食材在庫情報.定量数 end"
	agstrSQL = agstrSQL & ",case when M_食材在庫情報.適正在庫数 is null then 0.000 else M_食材在庫情報.適正在庫数 end"
	agstrSQL = agstrSQL & ",case when M_食材在庫情報.安全在庫数 is null then 0.000 else M_食材在庫情報.安全在庫数 end"
	agstrSQL = agstrSQL & " from VM_企業店舗食材 left join M_食材在庫情報 on"
	agstrSQL = agstrSQL & " VM_企業店舗食材.企業CD = M_食材在庫情報.企業CD"
	agstrSQL = agstrSQL & " and VM_企業店舗食材.店舗CD = M_食材在庫情報.店舗CD"
	agstrSQL = agstrSQL & " and VM_企業店舗食材.企業食材CD = M_食材在庫情報.企業食材CD"
	agstrSQL = agstrSQL & " where VM_企業店舗食材.企業CD = " & aglngKigyoCD
	agstrSQL = agstrSQL & " and VM_企業店舗食材.店舗CD = " & aglngTenpoCd
	if agintDaibunrui <> "NOSELECT" then
		agstrSQL = agstrSQL & " and VM_企業店舗食材.大分類CD = " & agintDaibunrui
	end if
	if agintCyubunrui <> "NOSELECT" then
		agstrSQL = agstrSQL & " and VM_企業店舗食材.中分類CD = " & agintCyubunrui
	end if
	
	select case cfMkArraySearchData(agstrSQL,apTempCnt,apTemp,True)	
	case SQL_NG
		call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください","")
		exit function
	case SQL_DATA_NONE	
		call asMsgHTML("検索データはありませんでした","")
		exit Function
	end select
	
	apstrSQL = agstrSQL
	
	'DB接続
	call cfConnectDatabase				
	
	agstrSQL = "insert into WM_食材在庫情報 (SESSIONID,作成日時,食材CD,食材名称,企業CD,店舗CD,規格"
	agstrSQL = agstrSQL & ",自動計算区分,発注方法,発注点,定量数,適正在庫数,安全在庫数) "
	agstrSQL = agstrSQL & apstrSQL
	
	select case cfExecSql(agstrSQL)
	case FALSE
		call cfCloseDatabase 
		call csOutputLogTxt(err.number, "afCreateWkData(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください","")
		exit function
	case true	
		call cfCloseDatabase 
	end select
	
	afCreateWkData=true
	
end function
%>
<%
sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************

	agstrSQL = "select * from WM_食材在庫情報 where SESSIONID = " & agstrSessionID & " and 作成日時 = '" & agstrSysDate & "'"
	agstrSQL = agstrSQL & " order by 食材CD"
		
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,true)
	
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML("検索データはありませんでした","")
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")

	'HTML文作成
	case else
		call asEditHTML
	end select
	
end sub

function afWkUpdate()
'************************************************************************
'*  関数名　　: function afWkUpdate()
'*  版数　　　: 001
'*  機能概要　: ワークテーブルに入力データを一時的に更新
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'*            : 2006/07/20 Rev6.7.20 バグ対応 by 安倍
'************************************************************************
Dim apintSyokuzaiCd		
Dim apintJido		
Dim apintHouhou			
Dim apintTen
Dim apintTeiryo
Dim apintTekisei
Dim apintAnzen
Dim apintindex

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	afWkUpdate=false
	'DB接続
	call cfConnectDatabase
	
''	for apintindex = 0 to cint(request("hidMeisaiCnt")) -1
	for apintindex = 0 to cint(request("hidMeisaiCnt"))
	
		apintSyokuzaiCd = request("hidSyokuzaiCD" & apintindex & "")
		apintJido = request("selJidoKeisanKbn" & apintindex & "")
		apintHouhou = request("selHaccyuHouhou" & apintindex & "")
		'テキストボックスが空白の場合は0で更新
		If request("txtHaccyuTen" & apintindex & "") <> "" then          
			apintTen = ccur(request("txtHaccyuTen" & apintindex & ""))
		else
			apintTen = 0
		end if
		if request("txtTeiryoSu" & apintindex & "") <> "" then
			apintTeiryo = ccur(request("txtTeiryoSu" & apintindex & ""))
		else
			apintTeiryo = 0
		end if
		if request("txtTekiseiZaiko" & apintindex & "") <> "" then
			apintTekisei = ccur(request("txtTekiseiZaiko" & apintindex & ""))
		else
			apintTekisei = 0
		end if
		if request("txtAnzenZaiko" & apintindex & "") <> "" then
			apintAnzen = ccur(request("txtAnzenZaiko" & apintindex & ""))
		else
			apintAnzen = 0
		end if
		agstrSQL = "update WM_食材在庫情報 set "
		agstrSQL = agstrSQL & " 自動計算区分 = " & apintJido
		agstrSQL = agstrSQL & ",発注方法 = " & apintHouhou
		agstrSQL = agstrSQL & ",発注点 = " & apintTen
		agstrSQL = agstrSQL & ",定量数 = " & apintTeiryo
		agstrSQL = agstrSQL & ",適正在庫数 = " & apintTekisei
		agstrSQL = agstrSQL & ",安全在庫数 = " & apintAnzen
		agstrSQl = agstrSQL & " where 企業CD = " & aglngKigyocd
		agstrSQL = agstrSQL & " and 店舗CD = " & aglngTenpocd
		agstrSQL = agstrSQl & " and 食材CD = '" & apintSyokuzaiCd & "'"
		agstrSQL = agstrSQL & " and SESSIONID = '" & agstrSessionID & "'"
		agstrSQL = agstrSQL & " and 作成日時 = '" & agstrSysDate & "'"
		
		select case cfExecSql(agstrSQL)
		case FALSE
			call cfCloseDatabase
			call csOutputLogTxt(err.number, "afWkUpdate(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
			call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください","")
			exit function
		end select		
	next
	
	call cfCloseDatabase 
	afWkUpdate=true
	
end function
%>


<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2007/07/03 Ver 7.3.3  更新条件変更  by 大庭
'************************************************************************
Dim apstrKoushin
Dim apobjCommand		'ｺﾏﾝﾄﾞ
Dim apintindex
Dim rowcount
Dim SCDtbl()
Dim xRcdCount

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false
	
	apstrKoushin = FORMAT(now,"yyyy/mm/dd") & " " & FORMAT(now,"hh:nn:ss")	
	'DB接続
	call cfConnectDatabase
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans		

	agstrSQL = "delete from M_食材在庫情報 "
	agstrSQL = agstrSQL & " where 企業CD = " & aglngKigyocd
	agstrSQL = agstrSQL & " and 店舗CD = " & aglngtenpoCd
	agstrSQL = agstrSQL & " and 企業食材CD IN " 
	agstrSQL = agstrSQL & " (SELECT 食材CD FROM WM_食材在庫情報 "
	agstrSQL = agstrSQL & " where SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & " and 作成日時 = '" & agstrSysDate & "'"
	agstrSQL = agstrSQl & " and 企業CD = " & aglngKigyocd
	agstrSQL = agstrSQL & " and 店舗CD = " & aglngTenpocd &")"
	
	On Error Resume Next
	objConn.EXECUTE agstrSQL,xRcdCount
	If Err=0 Then  '成功
		call csInsLog(1,agstrSQL,xRcdCount,Err.number,Err.description,False)	
	else          
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call cfCloseDatabase 
		call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		call csInsLog(1,agstrSQL,0,Err.number,Err.description,False)	
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください","")
		exit function
	end if
	
	agstrSQL = "insert into M_食材在庫情報 (企業CD,店舗CD,企業食材CD,自動計算区分,発注方法,発注点,定量数"
	agstrSQL = agstrSQL & ",適正在庫数,安全在庫数,ﾕｰｻﾞID,更新日付)"
	agstrSQL = agstrSQL & " select 企業CD,店舗CD,食材CD,自動計算区分,発注方法,発注点,定量数"
	agstrSQL = agstrSQL & ",適正在庫数,安全在庫数,'" & agstrUserId &"','" & apstrKoushin & "' from WM_食材在庫情報"
	agstrSQL = agstrSQL & " where SESSIONID = '" & agstrSessionID & "'"
	agstrSQL = agstrSQL & " and 作成日時 = '" & agstrSysDate & "'"
	agstrSQL = agstrSQl & " and 企業CD = " & aglngKigyocd
	agstrSQL = agstrSQL & " and 店舗CD = " & aglngTenpocd
	agstrSQL = agstrSQL & " and 自動計算区分 <> 0"
	
	On Error Resume Next
	objConn.EXECUTE agstrSQL,xRcdCount
	If Err=0 Then'成功
		call csInsLog(1,agstrSQL,xRcdCount,Err.number,Err.description,False)
	else
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		call cfCloseDatabase 
		call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		call csInsLog(1,agstrSQL,0,Err.number,Err.description,False)	
		call asMsgHTML("処理がタイムアウトになりました<br>時間をおいて再度実行してください","")
		exit function
	end if
	
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	call cfCloseDatabase 
	
	afUpdate=true
	
	
end function
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************

	'HTML作成
	%>
 
    <% if (Request("hidUpFlg") = "3") then %>
		<BODY onload="parent.fraKensaku.document.frmKensaku.submit();">
	<% else %>
		<BODY onload="parent.fraKensaku.document.frmKensaku.hidCmdflg.value=1;parent.fraCommand.CommandRedrawNone();">
	<% end if%>

	<BODY>
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>

<%
end sub
%>
