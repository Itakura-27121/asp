<%@ Language=VBScript %><% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : popmeisai.asp
'*  機能概要    : 明細詳細を表示
'*  備考        :
'*  更新履歴    : 2009/05/14 Ver 001 版数を001とする  by katahira
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GD_StyleSheet %>">
</head>
<%
	Dim agintpopPhase							'0:新規追加 1：検索参照
	Dim agintPartnerCD
	Dim agintrdoKbn
	Dim agintMainCD	
	Dim agintLineno	
	Dim agstrCreateDateTime		
	
	Dim agintMaxLineno		
	
	Dim apstrSelected()	'選択用配列	
	
	Dim agstrKanrenKigyoNm	
	
		
	agintpopPhase = Request("hidPopPhase")		'フェイズ設定				
	agintPartnerCD = Request("hidKigyoCd")							
	agintrdoKbn = Request("hidrdoKbn")
	
	agstrKanrenKigyoNm = ""

	if agintpopPhase = 0 then
		'明細追加時	
		agintMainCD = 0	
		agintLineno = 0	
		
	else
		'検索参照時
		agintMainCD = Request("hidMainCd")	
		agintLineno = Request("hidLineno")	
						
	end if

	if Request("hidCreateDateTime")	 = "" then
		agstrCreateDateTime = cfSetDatetime() 'システム日付
	else
		agstrCreateDateTime = Request("hidCreateDateTime")		
	end if


%>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//明細画面へのSubmit
function asOpenerSubmit()
{
	<%if agintPartnerCD=0 then	'新規時%>	
		parent.opener.frmKakunin.hidPhase.value = '10';
	<%else	'更新時%>	
		parent.opener.frmKakunin.hidPhase.value = '11';
	<%end if%>	

	parent.opener.asSubmit();
}

function ajDisable()
{


	if(frmMeisai.selShiharaikbn.value=="2"){
		frmMeisai.txtKoteikin.disabled=false;
		frmMeisai.txtRitsu.disabled=false;
	}else{
		if(frmMeisai.selShiharaikbn.value=="0"){	
			frmMeisai.txtKoteikin.disabled=true;
			frmMeisai.txtKoteikin.value=0;		
			frmMeisai.txtRitsu.disabled=false;			
		}else{
			frmMeisai.txtKoteikin.disabled=false;
			frmMeisai.txtRitsu.disabled=true;
			frmMeisai.txtRitsu.value="0.00";
		}
		
	}

	if(frmMeisai.hidKbn.value=="2"){
		frmMeisai.selKakinkbn.disabled=false;
		
		//hidKbn=2：仕入先かつselKakinkbn=1:受注の場合のみ関連企業がセットできる
		if(frmMeisai.selKakinkbn.value=="1"){
			frmMeisai.btnSearch_kanren.disabled=false;
		}else{	
			fntCdName_kanren.innerText	= ' ';
			frmMeisai.btnSearch_kanren.disabled=true;
		}	
		
	}else{
		frmMeisai.selKakinkbn.value=0;		
		frmMeisai.selKakinkbn.disabled=true;
		
		//hidKbn=2：仕入先以外の場合は関連企業をｸﾘｱ
		fntCdName_kanren.innerText	= ' ';
		frmMeisai.btnSearch_kanren.disabled=true;		
	}	

	
	
}

function afInputCheck()
{
	var xIdx;
	
	if (afChkCode(frmMeisai.txtKoteikin,'固定金額',10,false,0)==false){return false};		//固定金額チェック

	//固定金額か複合を選択時
	if (frmMeisai.selShiharaikbn.value==1 || frmMeisai.selShiharaikbn.value==2){
		if (frmMeisai.txtKoteikin.value==0 || frmMeisai.txtKoteikin.value==''){
			alert("固定金額を入力してください");
			frmMeisai.txtKoteikin.focus();
			return false
		}	
	}
	
	if (afChkNum(frmMeisai.txtRitsu,'料率',99999.99+"％")==false){return false};		    //料率チェック
	//料率か複合を選択時
	if (frmMeisai.selShiharaikbn.value==0 || frmMeisai.selShiharaikbn.value==2){
		if (frmMeisai.txtRitsu.value==0 || frmMeisai.txtRitsu.value==''){
			frmMeisai.txtRitsu.value="0.00";			
			alert("料率を入力してください");
			frmMeisai.txtRitsu.focus();
			return false
		}	
	}
				
	if (afChkStrBlk(frmMeisai.txtKoumoku,'項目',50,false)==false){return false};			//項目チェック			
	if (afChkCode(frmMeisai.txtYusen,'優先順位',4,false,0)==false){return false};			//優先順位チェック
	if (afChkStrBlk(frmMeisai.txtBikou,'備考',50,false)==false){return false};				//備考チェック
	
	return true;
}

//文字チェック
function afChkStrBlk(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apblnNum,apblnZen)
{
//	if (apblnNum==true){csFuncToHankaku(apCtlNm);};						//全角⇒半角
	csFuncChkSQL(apCtlNm);												//シングルクォーテーション削除
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
	if (apblnZen==true){
		if (csFuncChkZenkaku(apCtlNm)==false){return false};			//全角チェック
		}
}

//数値チェック
function afChkCode(apCtlNm,agstrMsg,aglngKeta,apblnBlk,apNum)
{
	if (apblnBlk==null || apblnBlk==true){
		if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false};}		//ブランクチェック
	if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
	if (csFuncIsCode(apCtlNm,apNum)==false){return false};				//コードチェック
	if (csFuncChkLength(apCtlNm,aglngKeta)==false){return false};		//桁数チェック
}

//(料率)チェック
function afChkNum(apCtlNm,agstrMsg,aglngKeta)
{
	if (csFuncToHankaku(apCtlNm)==false){return false};					//全角⇒半角
	if (cfChgStrToNum(apCtlNm.value)==null){alert("正しい数値を入力してください");apCtlNm.focus();return false;}
	if (apCtlNm.value>aglngKeta){alert(aglngKeta+"以上の入力はできません");apCtlNm.focus();return false;}
	if (csFuncIsBlank(apCtlNm,agstrMsg)==false){return false;}
	if (csFuncToHankaku(apCtlNm)==false){return false;}
	if (cfChgStrToNum(apCtlNm.value)<0){alert("0以上を入力して下さい");apCtlNm.focus();return false;}
	 frmMeisai.txtRitsu.value = cfChgStrToNum(frmMeisai.txtRitsu.value)
	<% csIsNumeric2 "frmMeisai.txtRitsu","5","2" %>										    //料率(小数部桁数)チェック
}

<% call csFuncIsCode %>
<% call csFuncChkSQL %>
<% call csFuncIsBlank %>
<% call csFuncChkLength %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric %>
<% call csFuncIsNumeric2 %>
<% call csFuncChkZenkaku %>
<% call csFuncChkDate%>
//-->
</script>

<%
	call csSetCookie
	
	Dim agstrTblData()		'検索結果データ
	Dim aglngRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrResultFlg      '検索結果フラグ
	Dim aglngCnt			'カウンタ
	Dim agintHyoujiKensu	'表示件数
	
	select Case Request("hidPhase")
	Case 0
		'メイン
		call asMain
	Case 1
		'メイン
		call asMain
	Case 7
	'データ削除終了
		call asSakujoHTML	
	Case 8
	'データ登録終了
		call asTourokuHTML					
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select	


Sub asMain()

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if

	agintHyoujiKensu=15
	
	xStr = " SELECT"
	xStr = xStr & " WD_パートナー支払明細.パートナーCD"
	xStr = xStr & ",WD_パートナー支払明細.企業区分"	
	xStr = xStr & ",WD_パートナー支払明細.企業CD"
	xStr = xStr & ",WD_パートナー支払明細.行番号"
	xStr = xStr & ",WD_パートナー支払明細.設定区分"
	xStr = xStr & ",WD_パートナー支払明細.店舗CD"
	xStr = xStr & ",WD_パートナー支払明細.項目名"
	xStr = xStr & ",WD_パートナー支払明細.優先順位"
	xStr = xStr & ",WD_パートナー支払明細.固定額"
	xStr = xStr & ",WD_パートナー支払明細.利率"
	xStr = xStr & ",WD_パートナー支払明細.システム明細出力ﾌﾗｸﾞ"
	xStr = xStr & ",WD_パートナー支払明細.備考"				
	xStr = xStr & ",CASE WHEN Isnull(D_請求.社名,'')='' THEN (CASE WHEN WD_パートナー支払明細.企業区分 = '3' THEN (CASE WHEN M_店舗.店舗名称 <> '' then M_企業.企業名称 + '【' + M_店舗.店舗名称 + '】' ELSE M_企業.企業名称 END) WHEN WD_パートナー支払明細.企業区分 = '2' THEN (CASE WHEN M_仕入先営業所.営業所名称 <> '' then M_仕入先.仕入先名称 + '【' + M_仕入先営業所.営業所名称 + '】' ELSE M_仕入先.仕入先名称 END) WHEN WD_パートナー支払明細.企業区分 = '6' THEN M_メーカー.メーカー名称 END) ELSE D_請求.社名 END"
	xStr = xStr & ",CASE WHEN WD_パートナー支払明細.課金区分='5' THEN '2' ELSE Isnull(WD_パートナー支払明細.課金区分,'0') END"
	xStr = xStr & ",Isnull(WD_パートナー支払明細.関連企業CD,'0')"					
	xStr = xStr & " FROM WD_パートナー支払明細 "

	xStr = xStr & " LEFT JOIN M_企業 "
	xStr = xStr & " ON M_企業.企業CD = WD_パートナー支払明細.企業CD "	

	xStr = xStr & " LEFT JOIN M_仕入先 "
	xStr = xStr & " ON M_仕入先.仕入先CD = WD_パートナー支払明細.企業CD "

	xStr = xStr & " LEFT JOIN M_メーカー "
	xStr = xStr & " ON M_メーカー.ASPITメーカーCD = WD_パートナー支払明細.企業CD "
	
	xStr = xStr & " LEFT JOIN M_店舗 "
	xStr = xStr & " ON M_店舗.企業CD = WD_パートナー支払明細.企業CD   and M_店舗.店舗CD = WD_パートナー支払明細.店舗CD and WD_パートナー支払明細.企業区分=3 "

	xStr = xStr & " LEFT JOIN M_仕入先営業所 "
	xStr = xStr & " ON M_仕入先営業所.仕入先CD = WD_パートナー支払明細.企業CD   and M_仕入先営業所.営業所CD = WD_パートナー支払明細.店舗CD and WD_パートナー支払明細.企業区分=2 "

	xStr = xStr & " LEFT JOIN D_請求 "
	xStr = xStr & " ON D_請求.企業CD = WD_パートナー支払明細.企業CD and D_請求.企業区分 = WD_パートナー支払明細.企業区分 "
		
	xStr = xStr & "WHERE "
	xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
	xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"		
	xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = " & agintPartnerCD
	xStr = xStr & " AND WD_パートナー支払明細.行番号 = " & agintLineno

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	agstrResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,true)
	select case agstrResultFlg
	case SQL_DATA_NONE
		If agintpopPhase = 0 then
			'新規追加
			call asEdithtml
		else
		'データ無し処理
			call asDisplayMsg(2)		
		end if

	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDisplayMsg(2)
	case SQL_NG
	'エラー時の処理
		call asDisplayMsg(99)
	case else
	'HTML文作成
		call asEdithtml
	end select
	
end sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名	 : Sub asEdithtml() 
'*  版数	 : 001
'*  機能概要 : 検索データ表示HTML文作成
'*  引数	 : 無し
'*  戻り値	 : 無し
'*  備考	 :
'*  更新履歴 : 2009/05/14 Ver 001 版数を001とする  by katahira
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<body  onload=ajDisable(); onunload="asWindowClose();">
	<form action="popmeisai.asp" method="POST" name="frmMeisai" target="_self" onsubmit="return false">
	<% 
	
	call cfChgStrToNum

	
	If agintpopPhase = 0 then
		'新規登録表示
		call asNewEdithtml
	else
		
		if agstrTblData(14,aglngCnt) <> "0" then
			'関連ﾃﾞｰﾀ取得
			if not (afGetKanren()) then
				exit sub
			end if	
		end if
				
		'結果表示	
		call asKekkaTbl	
	end if

	%>
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidpopPhase" value="<%=agintpopPhase%>">
		<input type="hidden" name="hidrdoKbn" value="<%=agintrdoKbn%>">
		<input type="hidden" name="hidTenpoCd">
		<input type="hidden" name="hidKigyoCd" value="<%=agintPartnerCD%>">	
		<input type="hidden" name="hidLineno" value="<%=agintLineno%>">				
		<input type="hidden" name="hidCreateDateTime" value="<%=agstrCreateDateTime%>">	
	</form>	
	
	
	<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
	
	<% 
	If agintpopPhase = 0 then
	%>
		<td align="center">
			<input type="button" value="登録" name="btnTouroku" style="HEIGHT:25px;WIDTH:110px" id="btnTouroku" onclick="if(afInputCheck()){frmMeisai.hidPhase.value=8;frmMeisai.submit();}"></td>
		<td align="center">	
			<input type="button" value="入力リセット" name="reset1" style="HEIGHT:25px;WIDTH:110px" id="reset1"onclick="frmMeisai.reset();frmMeisai.hidPhase.value=0;frmMeisai.submit();"></td>
	<%		
	else
	%>
		<td align="center">
			<input type="button" value="更新" name="btnKoushin" style="HEIGHT:25px;WIDTH:110px" id="btnKoushin" onclick="if(afInputCheck()){frmMeisai.hidPhase.value=9;frmMeisai.submit();}"></td>
		<td align="center">	
			<input type="button" value="入力リセット" name="reset1" style="HEIGHT:25px;WIDTH:110px" id="reset1"onclick="frmMeisai.reset();frmMeisai.hidPhase.value=0;frmMeisai.submit();"></td>
		<td align="center">
			<input type="button" value="削除" name="btnDel" style="HEIGHT:25px;WIDTH:110px" id="btnDel" onclick="frmMeisai.hidPhase.value=7;frmMeisai.submit();"></td>
	<%	
	end if
	%>	
	</table>
		
</body>
</html>
<%
end sub
%>

<%
Sub asNewEdithtml()
'************************************************************************
'*  関数名　　: Sub asNewEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by katahira
'************************************************************************
	aglngCnt = 0
	%>
	<br>

	<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td nowrap width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">コード/名称</font></td>
			<td align="left"  bgcolor="<% = GD_TABLE_FIELD %>"><font id="fntCdName">&nbsp;</font></td>
			<input type="hidden" name="hidKbn" value="0">			
			<input type="hidden" name="hidCd" value="0">
			<input type="hidden" name="hidTemCd" value="0">							
			<td  nowrap width="100px" align="right">			
				<input type="button" value="検索" name="btnSearch" style="HEIGHT:25px;WIDTH:110px" onclick="asSearchSubWin(frmMeisai.hidKigyoCd.value,'afNmSet(apstrKbn,apstrSyoCd,apstrSyoNm,apstrTenCd)','0');">
			</td>					
		</tr>

		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">課金区分</font></td>			
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="2">
				<select size="1" name="selKakinkbn" style="HEIGHT:22px; WIDTH:80px" onchange="ajDisable();">
				<%
				redim apstrSelected(1,2) '配列削除
				apstrSelected(1,1)="disabled"
				apstrSelected(0,0)="selected"
				apstrSelected(1,1)=""%>
					<option value="0" <%=apstrSelected(0,0)%>>関連なし</option>				
					<option value="1" <%=apstrSelected(0,1)%>>受注</option>
					<option value="5" <%=apstrSelected(0,2)%>>商品</option>
					</select></td>			
		</tr>
				
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td nowrap width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">関連企業<br>コード/名称</font></td>
			<td align="left"  bgcolor="<% = GD_TABLE_FIELD %>"><font id="fntCdName_kanren">&nbsp;</font></td>		
			<input type="hidden" name="hidCd_kanren" value="0">			
			<td  nowrap width="100px" align="right">			
				<input type="button" value="検索" name="btnSearch_kanren" style="HEIGHT:25px;WIDTH:110px" onclick="asSearchSubWin(frmMeisai.hidCd.value,'afNmSet_kanren(aplngKbn,aplngCode,aplngNM,apstrTenCd)',frmMeisai.hidCd.value);">
			</td>					
		</tr>
		
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">支払区分</font></td>			
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="2">
				<select size="1" name="selShiharaikbn" style="HEIGHT:22px; WIDTH:80px" onchange="ajDisable();">
				<%
				redim apstrSelected(2,2) '配列削除
				apstrSelected(1,1)="disabled"
				apstrSelected(0,0)="selected"
				apstrSelected(1,1)=""%>
					<option value="0" <%=apstrSelected(0,0)%>>料率</option>
					<option value="1" <%=apstrSelected(0,1)%>>固定</option>
					<option value="2" <%=apstrSelected(0,2)%>>複合</option>
					</select></td>	
		</tr>		
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">固定金額</font></td>			
			<td align="left" colspan="2" width="100px"><input name="txtKoteikin" value="0" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100px" maxlength="9"></td>
		</tr>
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">料率</font></td>			
			<td align="left" colspan="2" width="60px"><input name="txtRitsu" value="0.00" onfocus="this.select();" style="HEIGHT:22px;WIDTH:60px" maxlength="5">％</td>
		</tr>
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">項目</font></td>			
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>"  colspan="2">
				<input name="txtKoumoku" value="" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td>
		</tr>
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">優先順位</font></td>			
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>"  colspan="2" width="50px">			
				<input name="txtYusen" value="" onfocus="this.select();" style="HEIGHT:22px;WIDTH:50px" maxlength="4"></td>
		</tr>
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">明細出力</font></td>			
			<td align="left" colspan="2">
				<input type="radio" name="radOutput" value="1">有
				<input type="radio" name="radOutput" value="0" checked>無			
			</td>
		</tr>
		<tr>
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">備考</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>"  colspan="2">
				<input name="txtBikou" value="" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100%" maxlength="50"></td></tr>	
		
	</table>
	<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by katahira
'************************************************************************
	aglngCnt = 0
	%>
	<br>
	<table align="center" border="1" cellpadding="1" cellspacing="1" width="340px" bordercolor="<% = GD_TABLE_BORDERCOLOR %>" bordercolordark="<% = GD_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GD_TABLE_BORDERCOLORLIGHT %>">

		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td  nowrap width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">コード/名称</font></td>
<% if agstrTblData(1,aglngCnt) = "0" then
%>
			<td nowrap width="250px" align="left"  bgcolor="<% = GD_TABLE_FIELD %>"><font id="fntCdName">&nbsp;</font></td>
<% else
%>
			<td nowrap width="250px"align="left"  bgcolor="<% = GD_TABLE_FIELD %>"><font id="fntCdName"><% = agstrTblData(2,aglngCnt) %>/<% = agstrTblData(12,aglngCnt) %></font></td>
<% end if
%>				
			<input type="hidden" name="hidKbn" value="<%= agstrTblData(1,aglngCnt) %>">
			<input type="hidden" name="hidCd" value="<%= agstrTblData(2,aglngCnt) %>">
			<input type="hidden" name="hidTemCd" value="<%= agstrTblData(5,aglngCnt) %>">							
			<td nowrap width="110px" align="right">	
				<input type="button" value="検索" name="btnSearch" style="HEIGHT:25px;WIDTH:110px" onclick="asSearchSubWin(frmMeisai.hidKigyoCd.value,'afNmSet(apstrKbn,apstrSyoCd,apstrSyoNm,apstrTenCd)','0');">
			</td>					
		</tr>

		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">課金区分</font></td>			
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="2">
				<select size="1" name="selKakinkbn" style="HEIGHT:22px; WIDTH:80px" onchange="ajDisable();">
				<%
				redim apstrSelected(1,2) '配列削除
				apstrSelected(1,agstrTblData(13,aglngCnt))="disabled"
				apstrSelected(0,agstrTblData(13,aglngCnt))="selected"
				apstrSelected(1,1)=""%>
					<option value="0" <%=apstrSelected(0,0)%>>関連なし</option>				
					<option value="1" <%=apstrSelected(0,1)%>>受注</option>
					<option value="5" <%=apstrSelected(0,2)%>>商品</option>
					</select></td>			
		</tr>
		
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td  nowrap width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">関連企業<br>コード/名称</font></td>
<% if agstrTblData(14,aglngCnt) = "0" then
%>
			<td nowrap width="250px" align="left"  bgcolor="<% = GD_TABLE_FIELD %>"><font id="fntCdName_kanren">&nbsp;</font></td>
<% else
%>
			<td nowrap width="250px"align="left"  bgcolor="<% = GD_TABLE_FIELD %>"><font id="fntCdName_kanren"><% = agstrTblData(14,aglngCnt) %>/<% = agstrKanrenKigyoNm %></font></td>
<% end if
%>				
			<input type="hidden" name="hidCd_kanren" value="<%= agstrTblData(14,aglngCnt) %>">							
			<td nowrap width="110px" align="right">	
				<input type="button" value="検索" name="btnSearch_kanren" style="HEIGHT:25px;WIDTH:110px" onclick="asSearchSubWin(frmMeisai.hidCd.value,'afNmSet_kanren(aplngKbn,aplngCode,aplngNM,apstrTenCd)',frmMeisai.hidCd.value);">
			</td>					
		</tr>	
		
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">支払区分</font></td>			
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>" colspan="2">
				<select size="1" name="selShiharaikbn" style="HEIGHT:22px; WIDTH:80px" onchange="ajDisable();">
				<%
				redim apstrSelected(1,2) '配列削除
				apstrSelected(1,agstrTblData(4,aglngCnt))="disabled"
				apstrSelected(0,agstrTblData(4,aglngCnt))="selected"
				apstrSelected(1,1)=""%>
					<option value="0" <%=apstrSelected(0,0)%>>料率</option>
					<option value="1" <%=apstrSelected(0,1)%>>固定</option>
					<option value="2" <%=apstrSelected(0,2)%>>複合</option>
					</select></td>			
		</tr>		
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">固定金額</font></td>			
			<td align="left" colspan="2" width="100px"><input name="txtKoteikin" value="<% = agstrTblData(8,aglngCnt) %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:100px" maxlength="9"></td>
		</tr>
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">料率</font></td>			
			<td align="left" colspan="2" width="60px"><input name="txtRitsu" value="<% = FormatNumber( agstrTblData(9,aglngCnt),2,-1,0,-1) %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:60px" maxlength="5">％</td>
		</tr>
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">項目</font></td>			
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>"  colspan="2">
				<input name="txtKoumoku" value="<%= agstrTblData(6,aglngCnt) %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:360px" maxlength="50"></td>
		</tr>
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">優先順位</font></td>			
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>"  colspan="2"  width="50px">
<%
		if  agstrTblData(7,aglngCnt) = "9999" then
%>					
				<input name="txtYusen" value="" onfocus="this.select();" style="HEIGHT:22px;WIDTH:50px" maxlength="4"></td>
<%
		else
%>	
				<input name="txtYusen" value="<%= agstrTblData(7,aglngCnt) %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:50px" maxlength="4"></td>	
					
<%
		end if
%>				
				
		</tr>
		<tr bgcolor="<% = GD_TABLE_FIELD %>">
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>">
				<font color="white">明細出力</font></td>			
			<td align="left" colspan="2">
<% if agstrTblData(10,aglngCnt) = "1" then
%>				<input type="radio" name="radOutput" value="1" checked>有
				<input type="radio" name="radOutput" value="0">無
<% else
%>				<input type="radio" name="radOutput" value="1">有
				<input type="radio" name="radOutput" value="0" checked>無
<% end if
%>			
			</td>
		</tr>
		<tr>
			<td width="70px" align="center" bgcolor="<%= GD_TABLE_TITLE %>"><font color="white">備考</font></td>
			<td nowrap bgcolor="<%= GD_TABLE_FIELD %>"  colspan="2">
				<input name="txtBikou" value="<%= agstrTblData(11,aglngCnt) %>" onfocus="this.select();" style="HEIGHT:22px;WIDTH:360px" maxlength="50"></td></tr>	
	
	</table>	
	<%
end sub
%>

<%
Sub asSakujoHTML()
'************************************************************************
'*  関数名　　: Sub asSakujoHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
	
	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	

	'SQL文作成
	xStr = " SELECT パートナーCD "
	xStr = xStr & "FROM "
	xStr = xStr & "WD_パートナー支払明細 "
	xStr = xStr & "WHERE "
	xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
	xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"		
	xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = '" & agintPartnerCD & "'"		
	xStr = xStr & " AND WD_パートナー支払明細.行番号 = '" & agintLineno & "'"	

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF then
	
		'データがすでに削除されている時の処理
		'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(1)
		exit sub

	else
		'データ削除
		xStr = "DELETE WD_パートナー支払明細 "
		xStr = xStr & "WHERE "
		xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
		xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"		
		xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = '" & agintPartnerCD & "'"		
		xStr = xStr & " AND WD_パートナー支払明細.行番号 = '" & agintLineno & "'"	

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(5)
		end if
	
	
		objRS.Close
	end if
	
	call cfCloseDatabase
End sub
%>


<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
	
	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
'----支払明細①--------------------------------------------------------------------------

	'MAX行番号取得
	xStr = " SELECT Max(行番号) as 行番号 "
	xStr = xStr & "FROM "
	xStr = xStr & "WD_パートナー支払明細 "
	xStr = xStr & "WHERE "
	xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
	xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"		
	xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = '" & agintPartnerCD & "'"		

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if Isnull(objRS("行番号")) then
		agintMaxLineno = 1
	else
		agintMaxLineno = Cint(objRS("行番号")) +1
	end if

	if agintMaxLineno > 999 then
	'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(7)
		exit sub
	end if


	'データ登録
	xStr = "INSERT INTO WD_パートナー支払明細( "
	xStr = xStr & " SESSIONID"
	xStr = xStr & ",作成日時"
	xStr = xStr & ",パートナーCD "
	xStr = xStr & ",企業区分"
	xStr = xStr & ",企業CD"
	xStr = xStr & ",行番号"
	xStr = xStr & ",課金区分"	
	xStr = xStr & ",設定区分"
	xStr = xStr & ",店舗CD"
	xStr = xStr & ",関連企業CD"
	xStr = xStr & ",項目名"
	xStr = xStr & ",優先順位"
	xStr = xStr & ",固定額"
	xStr = xStr & ",利率"
	xStr = xStr & ",システム明細出力ﾌﾗｸﾞ"	
	xStr = xStr & ",備考"			
	xStr = xStr & " ) "
		
	xStr = xStr & " VALUES( "
	xStr = xStr & "'" & Session.SessionID & "'" 
	xStr = xStr & ",'" & agstrCreateDateTime & "'"		
	xStr = xStr & ",'" & agintPartnerCD & "'"	
	xStr = xStr & ",'" & Request("hidKbn") & "'"
	xStr = xStr & ",'" & Request("hidCd") & "'"		
	xStr = xStr & ",'" & agintMaxLineno & "'"
	if 	Request("selKakinkbn") = "" then
		xStr = xStr & ",'0'"		
	else
		xStr = xStr & ",'" & Request("selKakinkbn") & "'"	
	end if		

	xStr = xStr & ",'" & Request("selShiharaikbn") & "'"
	xStr = xStr & ",'" & Request("hidTemCd") & "'"
	xStr = xStr & ",'" & Request("hidCd_kanren") & "'"			
	xStr = xStr & ",'" & Request("txtKoumoku") & "'"
	if 	Request("txtYusen") = "" then
		xStr = xStr & ",'9999'"	
	else
		xStr = xStr & ",'" & Request("txtYusen") & "'"	
	end if
	if 	Request("txtKoteikin") = "" then
		xStr = xStr & ",'0'"	
	else
		xStr = xStr & ",'" & Request("txtKoteikin") & "'"	
	end if
	if 	Request("txtRitsu") = "" then
		xStr = xStr & ",'0'"	
	else
		xStr = xStr & ",'" & Request("txtRitsu") & "'"	
	end if		
	xStr = xStr & ",'" & Request("radOutput") & "'"
	xStr = xStr & ",'" & Request("txtBikou") & "'"				
	xStr = xStr & ")"

	objConn.EXECUTE xStr,apintRecCont

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(6)
	end if

	objRS.Close
	
	call cfCloseDatabase
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 9.5.14 新規作成  by katahira
'************************************************************************
Dim agstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim apIdx			
	
	on error resume next

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
'----支払明細①--------------------------------------------------------------------------
	
	'SQL文作成
	xStr = " SELECT パートナーCD "
	xStr = xStr & "FROM "
	xStr = xStr & "WD_パートナー支払明細 "
	xStr = xStr & "WHERE "
	xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
	xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"		
	xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = '" & agintPartnerCD & "'"		
	xStr = xStr & " AND WD_パートナー支払明細.行番号 = '" & agintLineno & "'"	

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(99)
		exit sub
	end if

	if objRS.EOF then
		'データがすでに削除されている時の処理
		'ﾒｯｾｰｼﾞ表示
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
		call asDisplayMsg(1)
		exit sub
	else
		'データ更新
		xStr = "UPDATE WD_パートナー支払明細 SET "
		xStr = xStr & "企業区分 = '" & Request("hidKbn") & "',"
		xStr = xStr & "企業CD = '" & Request("hidCd") & "',"
		
		if 	Request("selKakinkbn") = "" then
			xStr = xStr & "課金区分 = '0',"	
		else
			xStr = xStr & "課金区分 = '" & Request("selKakinkbn") & "',"
		end if		
		
		xStr = xStr & "設定区分 = '" & Request("selShiharaikbn") & "',"
		xStr = xStr & "店舗CD = '" & Request("hidTemCd") & "',"
		xStr = xStr & "関連企業CD = '" & Request("hidCd_kanren") & "',"		
		xStr = xStr & "項目名 = '" & Request("txtKoumoku") & "',"

		if 	Request("txtYusen") = "" then
			xStr = xStr & "優先順位 = '9999',"	
		else
			xStr = xStr & "優先順位 = '" & Request("txtYusen") & "',"
		end if
		if 	Request("txtKoteikin") = "" then
			xStr = xStr & "固定額 = '0',"	
		else
			xStr = xStr & "固定額 = '" & Request("txtKoteikin") & "',"
		end if
		if 	Request("txtRitsu") = "" then
			xStr = xStr & "利率 = '0',"	
		else
			xStr = xStr & "利率 = '" & Request("txtRitsu") & "',"	
		end if	
		
		xStr = xStr & "システム明細出力ﾌﾗｸﾞ = '" & Request("radOutput") & "',"	
		xStr = xStr & "備考 = '" & Request("txtBikou") & "'"		
		
		xStr = xStr & " WHERE"
		xStr = xStr & " WD_パートナー支払明細.SESSIONID='" & Session.SessionID & "'"
		xStr = xStr & " AND WD_パートナー支払明細.作成日時='" & agstrCreateDateTime & "'"		
		xStr = xStr & " AND WD_パートナー支払明細.パートナーCD = '" & agintPartnerCD & "'"		
		xStr = xStr & " AND WD_パートナー支払明細.行番号 = '" & agintLineno & "'"			

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gdf080")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if

		objRS.Close
	end if
	
	
	call cfCloseDatabase
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/05/14 Ver 001 版数を001とする  by katahira
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 3
		apstrMsg = "既に営業所設定されています。"
	case 4
		apstrMsg = "既に企業設定されています。"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"		
	case 7
		apstrMsg = "明細は最大999件までしか登録できません。"		
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>

<%
	if apintMsgCd = 5 or apintMsgCd = 6 then
%>
<body onload="asOpenerSubmit();">
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
		<form action="popmeisai.asp" method="post" name="frmMeisai" target="fraPopMeisai">
		<input type="hidden" name="selHyoujiKensuMeisai" value="<% = agintHyoujiKensu %>"></form></center>
</body>
</html>
<%
	else
%>
<body>
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
	</center>
</body>
</html>

<%
	end if
%>

<%
	
end sub
%>

<%
function afGetKanren()
'************************************************************************
'*  関数名      : function afGetKanren() 
'*  機能概要    : 関連企業データ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/05/14 Ver 001 版数を001とする  by katahira
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
Dim xstr
Dim apKanrenTotal
Dim apKanrenData()

	'データベース接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit function
	end if
	
	afGetKanren = false

	
	xstr = "select M_企業.企業CD,M_企業.企業名称 "
	xstr = xstr & "  from M_企業 "
'	xstr = xstr & "  left join M_企業選択 "
'	xstr = xstr & "  on M_企業.企業CD=M_企業選択.企業CD "	
	xstr = xstr & "  where M_企業.企業CD=" & agstrTblData(14,aglngCnt)
	
	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	'エラー時の処理
		call asDisplayMsg(99)	
		
	
		call cfCloseDatabase	
			
		exit function	
	end if


	agstrKanrenKigyoNm = objRS("企業名称")
	
	afGetKanren = true
		
	call cfCloseDatabase
	
end function
%>


<script language="JavaScript">
<!--
var subWin

function asSearchSubWin(apstrKigyo,apstrProc,apstrKigyocd){
	var url
	var option
		
	url = 'sub_search_default.asp?selKigyo=' + apstrKigyocd;
	
	option = 'width=520,height=570,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	subWin = window.open(url,'subWindow2',option)
	

}

//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

//サブウィンドウから食材名表示
function afNmSet(aplngKbn,aplngCode,aplngNM,apstrTenCd)
{

	frmMeisai.hidKbn.value = aplngKbn
	frmMeisai.hidCd.value = aplngCode
	frmMeisai.hidTemCd.value = apstrTenCd	
	fntCdName.innerText	= aplngCode + '/' + aplngNM;
	
	if(frmMeisai.hidKbn.value=="2"){
		frmMeisai.selKakinkbn.disabled=false;
	}else{
		frmMeisai.selKakinkbn.value=0;		
		frmMeisai.selKakinkbn.disabled=true;
	}				
	
	frmMeisai.hidCd_kanren.value = '0'
	fntCdName_kanren.innerText	= ' ';	
	
	ajDisable();	
	
	return true;
}

//サブウィンドウから食材名表示
function afNmSet_kanren(aplngKbn,aplngCode,aplngNM,apstrTenCd)
{
	
	frmMeisai.hidCd_kanren.value = aplngCode
	fntCdName_kanren.innerText	= aplngCode + '/' + aplngNM;				
	
	return true;
}


-->
</script>