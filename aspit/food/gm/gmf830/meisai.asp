<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/01/30 Ver 001 版数を001とする  by 宮城
'*  更新履歴　　　: 2007/07/30 Ver 7.7.30 「町域名」「世帯数」登録機能追加対応 by 大庭
'*  更新履歴　　　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'*  更新履歴　　　: 2008/08/18 Ver 8.1.18  ﾊﾞｸﾞ対応（submitする順番を変更） by 大庭
'*                : Rev 22.1.27 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by 横尾
'************************************************************************
%>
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
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
		<SCRIPT Language="JavaScript">
		<!--
		history.forward();	//ブラウザの戻るボタンを無効化

		<% call csFuncToHankaku()%>		
		<% call csFuncIsNumeric2 %>
		<% call csFuncChkLength  %>

		//更新ボタン押下時チェック		
		function jfChkIns(){
			if (csFuncToHankaku(frmKoushin.txtZip)==false){return false;}
			if (asInputChk(frmKoushin.txtZip,"郵便番号")== false){return false};
			if (asjZipChk()==false){return false;}
			if (csFuncChkLength(frmKoushin.txtZip,8)== false){return false};
	
			if (asInputChk(frmKoushin.txtKen,"都道府県名")== false){return false};
			if (csFuncChkLength(frmKoushin.txtKen,10)== false){return false};
			
			if (asInputChk(frmKoushin.txtShi,"市区町村名")== false){return false};
			if (csFuncChkLength(frmKoushin.txtShi,100)== false){return false};
			
			if (asInputChk(frmKoushin.txtChoiki,"町域名")== false){return false};
			if (csFuncChkLength(frmKoushin.txtChoiki,100)== false){return false};

			if (csFuncToHankaku(frmKoushin.txtAreaCd)==false){return false;}			
			if (asInputChk(frmKoushin.txtAreaCd,"エリアCD")== false){return false};
			if (csFuncIsNumeric2(frmKoushin.txtAreaCd,4,0)== false){return false};
			if (asjMinusChk(frmKoushin.txtAreaCd)== false){return false};
			
			if (asInputChk(frmKoushin.txtAreaNm,"エリア名")== false){return false};						
			if (csFuncChkLength(frmKoushin.txtAreaNm,30)== false){return false};
			
			if (csFuncToHankaku(frmKoushin.txtChiikiCd)==false){return false;}	
			if (asInputChk(frmKoushin.txtChiikiCd,"地域CD")== false){return false};
			if (csFuncIsNumeric2(frmKoushin.txtChiikiCd,4,0)== false){return false};
			if (asjMinusChk(frmKoushin.txtChiikiCd)== false){return false};

			if (asInputChk(frmKoushin.txtChiikiNm,"地域名")== false){return false};			
			if (csFuncChkLength(frmKoushin.txtChiikiNm,100)== false){return false};
			
			if (asInputChk(frmKoushin.txtChiikiKana,"ｶﾅ名")== false){return false};	
			if (csFuncChkLength(frmKoushin.txtChiikiKana,100)== false){return false};
			
			if (csFuncToHankaku(frmKoushin.txtSetaisu)==false){return false;}	
			if (asInputChk(frmKoushin.txtSetaisu,"世帯数")== false){return false};	
			if (csFuncIsNumeric2(frmKoushin.txtSetaisu,6,0)== false){return false};
			if (asjMinusChk(frmKoushin.txtSetaisu)== false){return false};
			
			if (csFuncToHankaku(frmKoushin.txtTime)==false){return false;}	
			if (asInputChk(frmKoushin.txtTime,"配達予測時間")== false){return false};
			if (csFuncIsNumeric2(frmKoushin.txtTime,3,0)== false){return false};
			if (asjMinusChk(frmKoushin.txtTime)== false){return false};

			if (confirm("追加/更新しますか?")==false){return false}
			return true;	
		}
		
		//入力チェック
		function asInputChk(xtxt,xtxtNm){
			if (xtxt.value == ""){
				alert(xtxtNm + "を入力してください。")
				xtxt.focus();
				return false;
			}
		}
		//マイナスチェック
		function asjMinusChk(xtxt){
			if (xtxt.value.charAt(0)=="-") {
				alert("正しい数値を入力してください");
				xtxt.focus();
				return false;
			}
		}		
		//郵便番号妥当性チェック
		function asjZipChk(){
			var xtxt =  "1234567890-";
			var xValue=frmKoushin.txtZip.value;
	
			for(xidx=0; xidx<xValue.length; xidx++){ 
				if(xtxt.indexOf(xValue.charAt(xidx),0) == -1){
					alert("郵便番号が不正です。");
					frmKoushin.txtZip.focus(); 
					return false;
				}
			}
		return true;
		}
		//市区町村名iframeをリロード
		function asReloadifraShi(){
			frmShi.hidKenCd.value = frmKoushin.selKenmei.value;
			frmShi.submit();
		}
		//町域名iframeをリロード
		function asReloadifraChoiki(){
			frmChoiki.hidShiCd.value = frmKoushin.selShi.value;
			frmChoiki.hidChoIdx.value = frmMeisai.hidChoIdx.value 
			frmChoiki.submit();
		}
		//非活性化
		function asjDisable(){
			frmKoushin.selKenmei.disabled = true;
			frmKoushin.btnIns.disabled = true;
			ifra_Shi.document.frmShi.selShi.disabled = true;
			ifra_Choiki.document.frmChoiki.selChoiki.disabled = true;
		}
		//活性化
		function asjEnable(){
			frmKoushin.selKenmei.disabled = false;
			ifra_Shi.document.frmShi.selShi.disabled = false;
			frmKoushin.btnIns.disabled = false;
		}
		//入力部初期化
		function asjClrTxt(){
			//frmKoushin.selArea.selectedIndex = 0;
			//asjSetArea();
			if (frmKoushin.txtChiikiCd.disabled == false){
				frmKoushin.txtChiikiCd.value = "";
			}
			frmKoushin.txtChiikiNm.value = "";
			frmKoushin.txtChiikiKana.value = "";
			frmKoushin.txtSetaisu.value = "";
			frmKoushin.txtTime.value = "";
		}
		//ｴﾘｱCD､ｴﾘｱ名ｾｯﾄ
		function asjSetArea(){
			if (frmKoushin.selArea.value == "NEW" ){
				frmKoushin.txtAreaCd.disabled = false;
				frmKoushin.txtAreaCd.value = "";
				frmKoushin.txtAreaNm.value = "";
			}else{
				frmKoushin.txtAreaCd.disabled = true;
				frmKoushin.txtAreaCd.value = frmKoushin.selArea.value;
				
				xResult = frmKoushin.selArea[frmKoushin.selArea.selectedIndex].text.lastIndexOf("(")
				frmKoushin.txtAreaNm.value = frmKoushin.selArea[frmKoushin.selArea.selectedIndex].text.substr(0,xResult);
			}
		}
		//更新ボタン押下時
		function asjClkKoushin(){
			parent.fraList.frmMeisai.hidKenIdx.value = frmKoushin.selKenmei.value 
			parent.fraList.frmMeisai.hidShiIdx.value = frmKoushin.selShi.value 
			parent.fraList.frmMeisai.hidChoIdx.value = frmKoushin.selChoiki.value 
			if (frmKoushin.txtChiikiCd.disabled == true) {
				frmKoushin.hidKoushinFlg.value = 1 
			}else{
				frmKoushin.hidKoushinFlg.value = 0 
			} 
			frmKoushin.txtChiikiCd.disabled=false;
			frmKoushin.txtAreaCd.disabled=false;
			frmKoushin.hidPhase.value=1;
			frmKoushin.submit();
			//frmMeisai.submit();
		}
		
		-->
		</SCRIPT>
	</head>
	<%	
	Dim agstrSQL
	Dim aglngKigyoCD
	Dim agintTenpoCD
	Dim agintValIdx
	'県名用配列
	Dim aglngOya		
	Dim agstrOya
	Dim agarrOya()
	'ｴﾘｱ用配列
	Dim aglngArea		
	Dim agstrArea
	Dim agarrArea()
		
	call asMain
%>
<%	
sub asMain()
'************************************************************************
'*  関数名　　: sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  備考　　　:
'*  更新履歴　: 2002/01/30 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2007/07/30 Ver 7.7.30 「町域名」「世帯数」登録機能追加対応 by 大庭
'*  更新履歴　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'************************************************************************
Dim apintindex
Dim apPhase
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCD = Session("wk_ComCd")
	agintTenpoCD = request("hidTenpoCD")
	
	'ｲﾝﾗｲﾝﾌﾚｰﾑにてｴﾗｰ時
	if (request("hidErr")<>"") then
		call asError(request("hidErr"))
		exit sub
	end if

	'県名データ取得
	if not (afGetKenmei()) then 
		exit sub
	end if	

	'エリアデータ取得
	if not (afGetArea()) then 
		exit sub
	end if		
	
	'画面表示	
	call asHTML
	
end sub
%>
<%
function afGetKenmei()
'************************************************************************
'*  関数名　　: function afGetKenmei() 
'*  版数　　　: 001
'*  機能概要　: 県名コンボ用データ取得
'*  備考　　　:
'*　戻り値　　: 成功;true 失敗;false
'*  更新履歴　: 2002/01/30 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2007/07/30 Ver 7.7.30 市町村名をｲﾝﾗｲﾝﾌﾚｰﾑにて表示に変更 by 大庭
'************************************************************************
Dim aparrTemp

	afGetKenmei = false
	
	agstrSQL = "select left(着店CD,2),県名 "
	agstrSQL = agstrSQL & "  from (select 着店CD,"
	agstrSQL = agstrSQL & "   case when right(left(上位住所,4),1)='県' then left(上位住所,4) else left(上位住所,3) end as 県名 "
	agstrSQL = agstrSQL & "  from M_住所) as WM_住所 "
	agstrSQL = agstrSQL & "   group by left(着店CD,2),県名"
	agstrSQL = agstrSQL & "   order by left(着店CD,2)"
	agstrOya = cfMkArraySearchData(agstrSQL,aglngOya,agarrOya,true)
	select case agstrOya
	case SQL_DATA_NONE
		call asError(1)
		exit function
	case SQL_NG
		'エラーログ
		call asError(SQL_NG)
		call csOutputLogTxt(err.number, "afGetKenmei(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf830")
		exit function
	end select
	
	if request("hidKenIdx") = "" then
	
		'県名コンボボックスのdefault用VALUE値取得（選択店舗の所在県を表示）
		agstrSQL = "select left(M_住所.着店CD, 2) from M_住所"
		agstrSQL = agstrSQL & " left join M_店舗"
		agstrSQL = agstrSQL & " on M_住所.新郵便番号 = M_店舗.所在地郵便番号"
		agstrSQL = agstrSQL & " where(M_店舗.企業CD = " & aglngKigyoCD & ") AND (M_店舗.店舗CD = " & agintTenpoCD & ")"
		agstrSQL = agstrSQL & " group by left(M_住所.着店CD, 2)"
	
		select case  cfGetSearchData(agstrSQL,agintValIdx,true)
		case SQL_DATA_NONE '該当県無し→初期値1;北海道
			agintValIdx = 1
		case SQL_NG
			'エラーログ
			call csOutputLogTxt(err.number, "afGetKenmei(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf830")
			call asError(SQL_NG)
			exit function
		end select
	
	else 
		agintValIdx = request("hidKenIdx")
	end if
	
	afGetKenmei = true
	
end function
%>
<%
function afGetArea()
'************************************************************************
'*  関数名　　: function afGetArea() 
'*  版数　　　: 001
'*  機能概要　: エリア名コンボ用データ取得
'*  備考　　　:
'*　戻り値　　: 成功;true 失敗;false
'*  更新履歴　: 2007/09/19 Ver 7.9.19 新規追加　 by 大庭
'************************************************************************
Dim aparrTemp

	afGetArea = false
	
	agstrSQl = "select ｴﾘｱCD,"
	agstrSQL = agstrSQL & " ｴﾘｱ名称 + '(' + convert(varchar,ｴﾘｱCD) + ')' from M_ｴﾘｱ "
	agstrSQL = agstrSQL & " where 企業CD = " & aglngKigyoCD
	agstrSQL = agstrSQL & " and 店舗CD = " & agintTenpoCD
	
	agstrArea = cfMkArraySearchData(agstrSQL,aglngArea,agarrArea,true)
	select case agstrArea
	case SQL_NG
		'エラーログ
		call csOutputLogTxt(err.number, "afGetArea(meisai.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf830")
		call asError(SQL_NG)
		exit function
	end select
	
	afGetArea = true
	
end function
%>
<%
sub asHTML
'************************************************************************
'*  関数名　　: sub asHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  備考　　　:
'*  更新履歴　: 2002/01/30 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2007/07/30 Ver 7.7.30 「町域名」「世帯数」登録機能追加対応 by 大庭
'*  更新履歴　: 2007/09/19 Ver 7.9.19  ｢ｴﾘｱ｣｢地域｣｢配達予測時間｣機能追加 by 大庭
'************************************************************************
%>
<body onload="asjSetArea();frmKoushin.hidPhase.value=0;frmKoushin.submit();">
<form action="Koushin.asp" method="post" name="frmKoushin" target="fraKoushin">
	<table width="600px"  align="center"><tr><td>
	<table width="100%" align="center" BORDER="1"  CELLPADDING="0" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>	CELLSPACING="1" CELLPADDING="2">
		<tr height=22px>
			<td width="20%" bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color="white"> 店舗コード</font>
			</td>
			<td width="20%" bgcolor=<% = MASTER_TABLE_FIELD %> align="right" nowrap>
				<% = request("hidTenpoCd") %>&nbsp;
			</td>
			<td width="20%" bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color="white"> 店舗名称</font>
			</td>
			<td width="40%" bgcolor=<% = MASTER_TABLE_FIELD %> nowrap>
				&nbsp<% = Request("hidTenpoNm") %>
			</td>		
		</tr>
	</table>
<!--入力支援部分-->
	<table width="100%"  align="center" BORDER="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %> CELLSPACING="1" CELLPADDING="0">
		<tr height=22px>
			<td align="center" bgcolor=<% = MASTER_TABLE_TITLE %> colspan="2">
				<font color="white"> 住所選択</font>
			</td>
		</tr>
		<tr height=22px>
			<td width="20%" bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color="white"> 都道府県名</font>
			</td>
			<td bgcolor=<% = MASTER_TABLE_FIELD %>>
				<select name="selKenmei"  size="1" style="width:120px;"
					onchange="asjDisable();asjClrTxt();asReloadifraShi();">
					<%call csMakeList(agarrOya,0,1,agintValIdx,false,clng(aglngOya))%>
				</select>	
			</td>
		</tr>
		<tr height=22px>
			<td width="20%" bgcolor=<% = MASTER_TABLE_TITLE %> >
				<font color="white"> 市区町村名</font>
			</td>
			<td valign="middle" bgcolor=<% = MASTER_TABLE_FIELD %>>
	<!--市区町村ｲﾝﾗｲﾝﾌﾚｰﾑ-->			
				<iframe src="./iframe_ShiKuChoSon.asp?hidKenCd=<%=agintValIdx%>&hidShiIdx=<%=request("hidShiIdx")%>&hidChoIdx=<%=request("hidChoIdx")%>" name="ifra_Shi" 
				 scrolling="no" frameborder="0" width=100% height=20px marginheight=0 marginwidth=0 valign="middle">
				</iframe>
				<input type="hidden" name="selShi">
			</td>
		</tr>
		<tr height=22px nowrap>
			<td width="20%" bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color="white"> 町域名</font>
			</td>
			<td valign="middle" bgcolor=<% = MASTER_TABLE_FIELD %>>
	<!--町域ｲﾝﾗｲﾝﾌﾚｰﾑ-->			
				<iframe src="../null.asp" name="ifra_Choiki" scrolling="no" frameborder="0" width=100% height=20px marginheight=0 marginwidth=0 valign="middle">
				</iframe>
				<input type="hidden" name="selChoiki">
			</td>
		</tr>
	</table>
	<table width=100%>
		<tr height=5Px><td></td></tr>
	</table>

<!--データ入力部分-->
	<table width="100%" align="center" BORDER="1" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>	CELLSPACING="1" CELLPADDING="0">
	<!--設定住所-->
		<tr height=22px>
			<td width="20%" bgcolor=<% = MASTER_TABLE_TITLE %> rowspan="3">
				<font color="white"> 設定住所</font>
			</td>
			<td bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">
				<input type="text" name="txtZip"  maxlength=8>
				&nbsp;&nbsp;（都道府県）
				<input type="text" name="txtKen" maxlength=10>
			</td>
		</tr>
		<tr>
			<td bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">
				<input type="text" name="txtShi" style="width:100%;" maxlength=100>
			</td>
		</tr>
		<tr>
			<td bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">
				<input type="text" name="txtChoiki" style="width:100%;" maxlength=100>
			</td>
		</tr>
	<!--ｴﾘｱ-->
		<tr>		
			<td width="20%" bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color="white">ｴﾘｱ(任意設定)</font>
			</td>
			<td bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">
				<table width="100%" CELLSPACING="1" CELLPADDING="0">
					<tr><td width="40%">
						<select name="selArea" size="1" style="width:100%;"onchange="asjSetArea();">
							<%call csMakeList(agarrArea,0,1,0,false,clng(aglngArea))%>
							<option value="NEW">新規追加</option>
						</select>
					</td>
					<td width="15%" align="center">
						<input type="text" name="txtAreaCd" style="width:90%;"  maxlength=4 disabled=true  style="text-align:right">
					</td>
					<td>
						<input type="text" name="txtAreaNm" style="width:100%;" maxlength=30>
					</td></tr>
				</table>
			</td>
		</tr>
	<!--地域名-->
		<tr>		
			<td width="20%" bgcolor=<% = MASTER_TABLE_TITLE %> rowspan="2">
				<font color="white">地域名</font>
			</td>
			<td bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">
				<table width="100%" CELLSPACING="1" CELLPADDING="0">
					<tr><td width="10%">地域CD</td>
					<td width="15%">
						<input type="text" name="txtChiikiCd" style="width:90%;" maxlength=4  style="text-align:right">
					</td><td>
						<input type="text" name="txtChiikiNm" style="width:100%;" maxlength=100>
					</td></tr>
				</table>
			</td>
		</tr>		
		<tr>
			<td bgcolor=<% = MASTER_TABLE_FIELD %> colspan="3">
				<table width="100%" CELLSPACING="1" CELLPADDING="0">
					<tr><td width="10%">ｶﾅ名</td><td>
					<input type="text" name="txtChiikiKana" style="width:100%;" maxlength=100>
				</td></table>
			</td>
		</tr>
	<!--世帯数-->
		<tr height=22px>
			<td width="20%" bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color="white"> 世帯数</font>
			</td>
			<td width="30%"bgcolor=<% = MASTER_TABLE_FIELD %> >
				<input type="text" name=txtSetaisu maxlength="6" style="text-align:right" size="10px">&nbsp;世帯
			</td>
	<!--配達予測時間-->
			<td width="20%" bgcolor=<% = MASTER_TABLE_TITLE %>>
				<font color="white"> 配達予測時間</font>
			</td>
			<td bgcolor=<% = MASTER_TABLE_FIELD %> width="40%">
				<input type="text" name=txtTime maxlength="3" style="text-align:right" size="10px">&nbsp;分
			</td>
		</tr>		
	</table>
	<table align="center" valign="bottom" border="0" height="30px">
		<tr valign=bottom><td>
			<input type="button" value="住所追加" name="btnIns" style="HEIGHT: 25px; WIDTH: 85px" 
			onclick="if (jfChkIns()){asjClkKoushin();}">
		</td></tr>
	</table>
	</td></tr></table>
	
		<input type="hidden" name="hidPhase" value=1>
		<input type="hidden" name="hidKoushinFlg">
		<input type="hidden" name="hidDispFlg" value="0" >
		<input type="hidden" name="hidDispFlgB" value="0" >
		<input type="hidden" name="hidTenpoCd" value="<%=agintTenpoCD%>">
		<input type="hidden" name="hidKenVal" value= "<%=agintValIdx%>" >
</form>

<form name="frmMeisai" action="meisai.asp" method="POST" target="fraMeisai">
	<input type="hidden" name="hidTenpoCd" value="<%=agintTenpoCD%>"> 
	<input type="hidden" name="hidTenpoNm" value="<%=Request("hidTenpoNm")%>">
	<input type="hidden" name="hidKenIdx">
	<input type="hidden" name="hidShiIdx">
	<input type="hidden" name="hidChoIdx">
	
</form>	

<form name="frmShi" action="./iframe_ShiKuChoSon.asp" method="post" target="ifra_Shi" onsubmit="return false;">
	<input type="hidden" name="hidKenCd">
	<input type="hidden" name="hidShiIdx">
</form>

<form name="frmChoiki" action="./iframe_Choiki.asp" method="post" target="ifra_Choiki" onsubmit="return false;">
	<input type="hidden" name="hidShiCd">
	<input type="hidden" name="hidChoIdx">
</form >
<SCRIPT Language="JavaScript">
<!--

//	frmKoushin.hidDispFlg.value = "1";

-->
</SCRIPT >

</body onload="afDispFlg();">

<%
end sub
%>
<%
Sub asError(xErrCd)
'************************************************************************
'*  関数名　　: Sub asError() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/30 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim xMsg

	select case cint(xErrCd)
	case 1
		xMsg = "住所マスタに必要な情報がありませんでした（管理者にお問い合わせください）"
	case SQL_NG
		xMsg = "処理がタイムアウトになりました　時間をおいて再度実行してください"
	end select

%>
	<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
			<strong><font color="red"><%=xMsg%></font></strong>
			</CENTER>
			</td>
		</tr>
	</table>
	</body>
	</html>
	<%
end sub
%>
