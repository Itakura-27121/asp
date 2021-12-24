<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->


<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2008/3/12 Rev 8.3.12 新規作成  by 姫原
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function asOn(){
	parent.fraCommand.koushinimg.disabled=false;
	parent.fraCommand.koushinimg1();
	parent.fraCommand.koushinimg.onMouseOver="parent.fraCommand.koushinimg1();"
	parent.fraCommand.koushinimg.onMouseOut="parent.fraCommand.koushinimg2();"
}

function afKingakuKei(pIdx)
{
	var wk=""
	if (frmMeisai.hidGenzaiGaku.length==undefined){
		wk=Number(frmMeisai.hidGenzaiGaku.value) + Number(frmMeisai.hidKonkaiGaku.value);
		ZanGaku.innerText=wk;

	}else{
		wk=Number(frmMeisai.hidGenzaiGaku[pIdx].value) + Number(frmMeisai.hidKonkaiGaku[pIdx].value);
		ZanGaku[pIdx].innerText=wk;
	}
}

function asIkkatsu()
{
	for (xIdx=0; xIdx<=frmMeisai.hidKensu.value; xIdx++){ 
		frmMeisai.hidKonkaiGaku[xIdx].value=frmIkkatsu.IkkatsuGaku.value
		}
}

function afTankaChk(pObj)
{

	<% csFuncIsNumeric2 %>
	
	if (csFuncIsNumeric2(pObj,6,2)== false){return false};

	if (pObj < 0) {
		alert("マイナス金額は入力できません");
		return false;}

	return true;
}

function afNenChk(pObj)
{

	<% csFuncIsNumeric2 %>
	
	if (csFuncIsNumeric2(pObj,4,0)== false){return false};

	if (pObj < 0) {
		alert("マイナス金額は入力できません");
		return false;}

	return true;
}

function afKoushinChk()
{

	<% csFuncIsNumeric2 %>

	var xIdx
	var xcntDate
	
	if (frmMeisai.hidKensu.value>0) 
	{
		for (xIdx=0; xIdx<=frmMeisai.hidKensu.value; xIdx++){
			if (csFuncIsNumeric2(frmMeisai.HeikinTanka[xIdx],6,2)== false){return false};

			if (csFuncIsNumeric2(frmMeisai.HeikinTanka_N[xIdx],6,2)== false){return false};

			if (frmMeisai.HeikinTanka[xIdx].value < 0){
				alert("マイナス金額は入力できません");
				return false;}

			if (frmMeisai.selYear[xIdx].value < 0){
				alert("マイナス金額は入力できません");
				return false;}

			if (frmMeisai.HeikinTanka_N[xIdx].value < 0){
				alert("マイナス金額は入力できません");
				return false;}
		
			xcntDate = 0
			if (frmMeisai.selYear[xIdx].value != ""){
				xcntDate=1 
				if (csFuncIsNumeric2(frmMeisai.selYear[xIdx],4,0)== false){return false};  
				<%csChkDate "document.frmMeisai.selYear[xIdx]","document.frmMeisai.selMonth[xIdx]","document.frmMeisai.selDay[xIdx]"%>	 
			}
		
			if (frmMeisai.selMonth[xIdx].value != ""){
				xcntDate=xcntDate+1  
				<%csChkDate "document.frmMeisai.selYear[xIdx]","document.frmMeisai.selMonth[xIdx]","document.frmMeisai.selDay[xIdx]"%>	 
			}
		
			if (frmMeisai.selDay[xIdx].value != ""){
				<%csChkDate "document.frmMeisai.selYear[xIdx]","document.frmMeisai.selMonth[xIdx]","document.frmMeisai.selDay[xIdx]"%>	 
				xcntDate=xcntDate+1  
			}
		
			if (xcntDate==3){
				if (document.frmMeisai.HeikinTanka_N[xIdx].value==""){
					alert("新平均単価を入力してください")
					document.frmMeisai.HeikinTanka_N[xIdx].focus();
					return false;
				}
			}		
		
			if (document.frmMeisai.HeikinTanka_N[xIdx].value!="")  {
				if (xcntDate<3){
					alert("新平均単価開始日を入力してください")
					document.frmMeisai.selYear[xIdx].focus();
					return false;
				}
			}		
			if (document.frmMeisai.HeikinTanka_N[xIdx].value!="")  {
				if (document.frmMeisai.HeikinTanka[xIdx].value==""){
					alert("平均単価入力してください")
					document.frmMeisai.HeikinTanka[xIdx].focus();
					return false;
				}
			}		

		
		}
		return true;

	}
	else
	{
		if (csFuncIsNumeric2(frmMeisai.HeikinTanka,6,2)== false){return false};

		if (csFuncIsNumeric2(frmMeisai.HeikinTanka_N,6,2)== false){return false};

		if (frmMeisai.HeikinTanka.value < 0){
			alert("マイナス金額は入力できません");
			return false;}

		if (frmMeisai.selYear.value < 0){
			alert("マイナス金額は入力できません");
			return false;}

		if (frmMeisai.HeikinTanka_N.value < 0){
			alert("マイナス金額は入力できません");
			return false;}
		
		xcntDate = 0
		if (frmMeisai.selYear.value != ""){
			xcntDate=1 
			if (csFuncIsNumeric2(frmMeisai.selYear,4,0)== false){return false};  
			<%csChkDate "document.frmMeisai.selYear","document.frmMeisai.selMonth","document.frmMeisai.selDay"%>	 
		}
		
		if (frmMeisai.selMonth.value != ""){
			xcntDate=xcntDate+1  
			<%csChkDate "document.frmMeisai.selYear","document.frmMeisai.selMonth","document.frmMeisai.selDay"%>	 
		}
		
		if (frmMeisai.selDay.value != ""){
			<%csChkDate "document.frmMeisai.selYear","document.frmMeisai.selMonth","document.frmMeisai.selDay"%>	 
			xcntDate=xcntDate+1  
		}
		
		if (xcntDate==3){
			if (document.frmMeisai.HeikinTanka_N.value==""){
					alert("新平均単価を入力してください")
					document.frmMeisai.HeikinTanka_N.focus();
					return false;
				}
			}		
		
		if (document.frmMeisai.HeikinTanka_N.value!="")  {
			if (xcntDate<3){
					alert("新平均単価開始日を入力してください")
					document.frmMeisai.selYear.focus();
					return false;
				}
			}		
		
		if (document.frmMeisai.HeikinTanka_N.value!="")  {
			if (document.frmMeisai.HeikinTanka.value==""){
					alert("平均単価を入力してください")
					document.frmMeisai.HeikinTanka_N.focus();
					return false;
				}
			}		
		
		return true;
	
	}	
}

//-->
</script>
<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintYear					'日付指定(年)
	Dim agintMonth					'日付指定(月)
	Dim agintDay					'日付指定(日)
	Dim agstrDate					'日付指定
	Dim agstrTaisyo					'選択対象名称(業態名or店舗名)
	Dim aglngTotalData				'データレコード数
	Dim aglngBusyoCnt				'部署数
	Dim agstrGetData()				'明細データ（配列）
	Dim agintResultData				'データ抽出結果
	Dim agstrUserID					'ユーザID
	Dim agstrDateTime				'システム日付
	Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業CD
	Dim aglngRcdNum

	Dim agstrSelTaisyo
	
	Dim agYear


'定数宣言
	Const COL_TENPOCD = 0
	Const COL_TENPO = 1
	Const COL_BUSYOCD = 2
	Const COL_BUSYO = 3
	Const COL_STAFFFLG = 4
	Const COL_KUBUN = 5
	Const COL_TANKA = 6
	Const COL_NEN = 7
	Const COL_GATU = 8
	Const COL_HI = 9
	Const COL_TANKA_N = 10
	
	'メイン
	call asMain

sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub

	'データベース接続
	if Not(cfConnectDatabase) then exit sub

	agstrUserID	   = Session("LogonID")							'ﾕｰｻﾞｰID
	aglngKigyoCd = Session("wk_ComCD")							'ログイン企業CD

	select case Request("hidPhase") 
	case "1"
	'更新&新規登録
		call asDataTouroku()
		exit sub
	case else
	'初期表示
		if not(afGetData()) then
			exit sub
		end if
		
		call asMeisaiHTML
	
	end select

End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/12 Rev 8.3.12 版数を001とする  by 姫原
'************************************************************************
Dim xIdx
Dim xTenpo
Dim xBusyo
Dim xflg
Dim xStr2
Dim xStr3
Dim HonbuFlg
 	
	afGetData=false

	xstr= " SELECT M_店舗.店舗CD,M_店舗.店舗名称,M_部署.部署CD,M_部署.部署名称,0 社員ﾌﾗｸﾞ,'PA',"
	xstr= xstr & " a.平均単価,"
	xstr= xstr & " CASE WHEN a.新平均単価開始日 IS NOT NULL "
	xstr= xstr & "		THEN LEFT(a.新平均単価開始日,4) " 
	xstr= xstr & "		ELSE '' "
	xstr= xstr & " END 年, "
	xstr= xstr & " CASE WHEN a.新平均単価開始日 IS NOT NULL "
	xstr= xstr & "		THEN SUBSTRING(a.新平均単価開始日,6,2) "
	xstr= xstr & "		ELSE 0 "
	xstr= xstr & " END 月, "
	xstr= xstr & " CASE WHEN a.新平均単価開始日 IS NOT NULL "
	xstr= xstr & "		THEN RIGHT(a.新平均単価開始日,2) "
	xstr= xstr & "		ELSE 0 "
	xstr= xstr & " END 日, "
	xstr= xstr & " a.新平均単価 "
	xstr= xstr & " FROM   M_店舗 "
	xstr= xstr & " LEFT JOIN "
	xstr= xstr & " 	   M_部署 "
	xstr= xstr & "	ON M_店舗.企業CD=M_部署.企業CD "
	xstr= xstr & " LEFT JOIN "
	xstr= xstr & "        (select * from A_平均単価F where A_平均単価F.社員ﾌﾗｸﾞ = 0) a "
	xstr= xstr & " 	ON M_店舗.企業CD=a.企業CD AND M_店舗.店舗CD=a.店舗CD AND M_部署.部署CD=a.部署CD "
	xstr= xstr & " WHERE M_店舗.企業CD=" & aglngKigyoCd & " AND M_店舗.店舗区分=0 "
	 
	HonbuFlg = request("hidHonbuFlg")
	if HonbuFlg = "1" then
		xTenpo = Request("selTenpo")
		if left(xTenpo,8) <> "NOSELECT" then
			xstr = xstr & " AND M_店舗.店舗CD IN (" & xTenpo & ") " 
		end if
	else
	    xstr = xstr & " AND M_店舗.店舗CD=" & Session("Wk_BrcCd")
	end if

	xBusyo = Request("selBusyo")
	if left(xBusyo,8) <> "NOSELECT" then
		xstr = xstr & " AND M_部署.部署CD IN (" & xBusyo & ") " 
	end if

	xstr2= " SELECT M_店舗.店舗CD,M_店舗.店舗名称,M_部署.部署CD,M_部署.部署名称,1 社員ﾌﾗｸﾞ,'社員',"
	xstr2= xstr2 & " a.平均単価,"
	xstr2= xstr2 & " CASE WHEN a.新平均単価開始日 IS NOT NULL "
	xstr2= xstr2 & "		THEN LEFT(a.新平均単価開始日,4) "
	xstr2= xstr2 & "		ELSE '' "
	xstr2= xstr2 & " END 年, "
	xstr2= xstr2 & " CASE WHEN a.新平均単価開始日 IS NOT NULL "
	xstr2= xstr2 & "		THEN SUBSTRING(a.新平均単価開始日,6,2) "
	xstr2= xstr2 & "		ELSE 0 "
	xstr2= xstr2 & " END 月, "
	xstr2= xstr2 & " CASE WHEN a.新平均単価開始日 IS NOT NULL "
	xstr2= xstr2 & "		THEN RIGHT(a.新平均単価開始日,2) "
	xstr2= xstr2 & "		ELSE 0 "
	xstr2= xstr2 & " END 日, "
	xstr2= xstr2 & " a.新平均単価 "
	xstr2= xstr2 & " FROM   M_店舗 "
	xstr2= xstr2 & " LEFT JOIN "
	xstr2= xstr2 & " 	   M_部署 "
	xstr2= xstr2 & "	ON M_店舗.企業CD=M_部署.企業CD "
	xstr2= xstr2 & " LEFT JOIN "
	xstr2= xstr2 & "       (select * from A_平均単価F where A_平均単価F.社員ﾌﾗｸﾞ = 1) a "
	xstr2= xstr2 & " 	ON M_店舗.企業CD=a.企業CD AND M_店舗.店舗CD=a.店舗CD AND M_部署.部署CD=a.部署CD "
	xstr2= xstr2 & " WHERE M_店舗.企業CD=" & aglngKigyoCd & " AND M_店舗.店舗区分=0 "
	 
	HonbuFlg = request("hidHonbuFlg")
	if HonbuFlg = "1" then
		xTenpo = Request("selTenpo")
		if left(xTenpo,8) <> "NOSELECT" then
			xstr2 = xstr2 & " AND M_店舗.店舗CD IN (" & xTenpo & ") " 
		end if
	else
	    xstr2 = xstr2 & " AND M_店舗.店舗CD=" & Session("Wk_BrcCd")
	end if
	    
	xBusyo = Request("selBusyo")
	if left(xBusyo,8) <> "NOSELECT" then
		xstr2 = xstr2 & " AND M_部署.部署CD IN (" & xBusyo & ") " 
	end if

	xFlg = Request("rdoStaff")
	select case xFlg
	   case 0	'社員
			xstr = xstr2  
	   case 1	'PA
			xstr = xstr 
	   case 2	'全て
			xstr = xstr & " UNION " & xstr2 
	end select

	xstr= xstr & " ORDER BY 店舗CD,部署CD,社員ﾌﾗｸﾞ DESC "
		
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")	

	agintResultData = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),500,aglngRcdNum,aglngTotalData,agstrGetData,true)				
	
	select case agintResultData
		case SQL_DATA_NONE
		'データ無し処理
			
		case SQL_NG
		'エラー時の処理
			call csOutputLogTxt(Err.Number,"afGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gaf710")
			call asDisplayMsg(99)
			exit function
	end select		

	afGetData=true

end function
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名      : Sub asMeisaiHTML() 
'*  機能概要    : 明細表示時のHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2008/03/12 Rev 8.3.12 版数を001とする  by 姫原
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

Dim xIdxData
Dim xIdx
Dim apstrTirasiHani
Dim KeyTenpo
Dim keyBusyo
Dim TenpoName
Dim BusyoName


%>
<body onload=asOn();>
			<table WIDTH="770px" align="center"  BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>" style="word-break: break-all;">
				<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
					<colgroup width="150px" height="18px"></colgroup>
					<colgroup width="100px" height="18px"></colgroup>
					<colgroup width="40px" height="18px"></colgroup>
					<colgroup width="90px" height="18px"></colgroup>
					<colgroup width="200px" height="18px"></colgroup>
					<colgroup width="90px" height="18px"></colgroup>
					
					<tr align="center">
						<td p class="sample1" bgcolor="<% = SELL_TABLE_TITLE %>"><font color="white">店舗名</font>
						<input type = "hidden" value = "1" name="hidPhase">
						</td>
						<td bgcolor="<% = SELL_TABLE_TITLE %>"><font color="white">部署名</font>
						</td>
						<td bgcolor="<% = SELL_TABLE_TITLE %>"><font color="white">区分</font>
						</td>
						<td bgcolor="<% = SELL_TABLE_TITLE %>"><font color="white">平均単価</font>
						</td>
						<td bgcolor="<% = SELL_TABLE_TITLE %>"><font color="white">新平均単価開始日</font>
						</td>
						<td bgcolor="<% = SELL_TABLE_TITLE %>"><font color="white">新平均単価</font>
						</td>
					</tr>
						<% for xIdxData = 0 to ubound(agstrGetData,2) %>
							<% if KeyTenpo = cint(agstrGetData(COL_TENPOCD,xIdxData)) then
								TenpoName = ""
								BusyoName = ""
							   else	
								TenpoName = agstrGetData(COL_TENPO,xIdxData)
  						       end if
							
							   if  KeyTenpo = cint(agstrGetData(COL_TENPOCD,xIdxData)) AND KeyBusyo = cint(agstrGetData(COL_BUSYOCD,xIdxData)) then
									BusyoName = ""
							   else	
									BusyoName = agstrGetData(COL_BUSYO,xIdxData)
							   end if
 							   KeyBusyo = cint(agstrGetData(COL_BUSYOCD,xIdxData))
							   KeyTenpo = cint(agstrGetData(COL_TENPOCD,xIdxData))
 
							%>
							
							<tr>
							<% if TenpoName = "" then %>
								<td style="border-top:none;border-bottom:none;" colspan="1" align="reft" bgcolor="<%=SELL_TABLE_FIELD%>">
							<% else %>	
								<td style="border-bottom:none;" colspan="1" align="reft" bgcolor="<%=SELL_TABLE_FIELD%>">
							<% end if %>	
								<input type="hidden" name="hidTenpoCD" value="<%=agstrGetData(COL_TENPOCD,xIdxData)%>">
								<%=TenpoName%>
								</td>
							<% if TenpoName = "" and BusyoName = "" then %>	
								<td style="border-top:none;border-bottom:none;" align="left" bgcolor="<%=SELL_TABLE_FIELD%>">
							<% else %>
								<td style="border-bottom:none;" align="left" bgcolor="<%=SELL_TABLE_FIELD%>">
							<% end if %>
									<input type="hidden" name ="hidBusyoCD" value="<%=agstrGetData(COL_BUSYOCD,xIdxData)%>">
									<%=BusyoName%>
								</td>
								<td align="center" bgcolor="<%=SELL_TABLE_FIELD%>">
									<input type="hidden" name ="hidStaffFlg" value="<%=agstrGetData(COL_STAFFFLG,xIdxData)%>">
									<%=agstrGetData(5,xIdxData)%>
								</td>
								<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>">
									<% if agstrGetData(COL_STAFFFLG,xIdxData) = "1" then%>
									日給
									<% else %>
									時給
									<% end if %>
									<input type="text" name ="HeikinTanka" maxlength="9" style="text-align: right;WIDTH: 60px" value="<%=agstrGetData(COL_TANKA,xIdxData)%>" onchange="afTankaChk(this)">
								</td>
								<td colspan=1 NOWRAP bgcolor="<% = SELL_TABLE_FIELD %>">
									<% if agstrGetData(COL_NEN,xIdxData) = "9999" then %>
										<input name="selYear" maxlength="4" style="text-align: right;HEIGHT: 20px; WIDTH: 60px" onchange="afNenChk(this)" >年
									<% else %>
										<input name="selYear" maxlength="4" style="text-align: right;HEIGHT: 20px; WIDTH: 60px" value="<%=agstrGetData(COL_NEN,xIdxData)%>" onchange="afNenChk(this)" >年
									<% end if %>
									<select name="selMonth" style="HEIGHT: 18px; WIDTH: 40px">
										<option value=""></option>
											<% for xIdx = 1 to 12	%>
												<% if (xIdx = cint(agstrGetData(COL_GATU,xIdxData))) then %>
													<option value="<%=xIdx%>" selected><%=xIdx%></option>
												<%else%>
													<option value="<%=xIdx%>"><%=xIdx%></option>
												<% end if %>		
											<% next %>
									</select>&nbsp;月&nbsp;
									<select name="selDay" style="HEIGHT: 15px; WIDTH: 40px">
										<option value=""></option>
											<% for xIdx = 1 to 31	%>
												<% if (xIdx = cint(agstrGetData(COL_HI,xIdxData))) then %>
													<option value="<%=xIdx%>" selected><%=xIdx%></option>
												<%else%>
													<option value="<%=xIdx%>"><%=xIdx%></option>
												<% end if %>		
											<% next %>
									</select>&nbsp;日
								</td>
								<td align="right" bgcolor="<%=SELL_TABLE_FIELD%>">
									<% if agstrGetData(COL_STAFFFLG,xIdxData) = "1" then%>
									日給
									<% else %>
									時給
									<% end if %>
									<% if agstrGetData(COL_NEN,xIdxData) = "9999" then %>
										<input style="text-align: right;WIDTH:60px;" name ="HeikinTanka_N" maxlength="9">
									<% else %>
										<input style="text-align: right;WIDTH:60px;" name ="HeikinTanka_N" maxlength="9" value="<%=agstrGetData(COL_TANKA_N,xIdxData)%>">
									<% end if %>
								</td>
							</tr>
						<% next	%>
				<input type="hidden" name ="hidKensu" value="<%=ubound(agstrGetData,2)%>">
			</form>
		</table>


	</body>
<script Language="JavaScript">
<!--

</script>
</html>

<%
end sub
%>

<%
Sub asDataTouroku()
'************************************************************************
'*  関数名　　: asDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/12 Rev 8.3.12 新規作成  by 姫原
'************************************************************************

Dim KigyoCD
Dim pTenpoCD
Dim pBusyoCD
Dim pFlg
Dim pHeikinTanka
Dim pKaisi_Nen
Dim pKaisi_Gatu
Dim pKaisi_Hi
Dim pHeikinTanka_N
Dim TenpoCD
Dim BusyoCD
Dim Flg
Dim HeikinTanka
Dim Kaisi_Nen
Dim Kaisi_Gatu
Dim Kaisi_Hi
Dim HeikinTanka_N
Dim xSql 
Dim xIdx 
Dim xMsgCd

Dim Heikin
Dim Kaisi
Dim Heikin_N

'on error resume next

	pTenpoCD = request("hidTenpoCD")
	pBusyoCD = request("hidBusyoCD")
	pFlg = request("hidStaffFlg")
	pHeikinTanka = request("HeikinTanka")
	pKaisi_Nen = request("selYear")
	pKaisi_Gatu = request("selMonth")
	pKaisi_Hi = request("selDay")
	pHeikinTanka_N = request("HeikinTanka_N")
	
	if request("hidKensu") = 0 then
			Kaisi=""
			if (trim(pKaisi_Nen) = "") or (pKaisi_Nen="0") then
				kaisi = "9999/99/99"
			else	
				Kaisi = format(pKaisi_Nen & "/" & pKaisi_Gatu & "/" & pKaisi_HI,"yyyy/mm/dd")
			end if
		
			xSql = " SELECT 平均単価 FROM A_平均単価F "	 	
			xSql = xSql & " WHERE 企業CD= "  & Session("wk_ComCD")	 	
			xSql = xSql & " AND   店舗CD= "  & pTenpoCD 	
			xSql = xSql & " AND   部署CD= "  & pBusyoCD 	 	
			xSql = xSql & " AND   社員ﾌﾗｸﾞ=" & pFlg 
			objRS.Open xSql,objConn
			
			if err<>0 then
				call csOutputLogTxt(Err.Number,"asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gaf710")
				call asDisplayMsg(99)
				exit sub
			end if
	
			if pHeikinTanka="" or isnull(pHeikinTanka) = true then
				pHeikinTanka="null"
			end if	
		
			if pHeikinTanka_N="" or isnull(pHeikinTanka_N) then
				pHeikinTanka_N="null"
			end if	
				
			if objRS.EOF then
				'if pHeikinTanka<>empty and pHeikinTanka_N = empty then
				'	pHeikinTanka_N = "0"
				'end if	
					xSql = " INSERT INTO A_平均単価F "
					xSql = xSql & " (企業CD,店舗CD,部署CD,社員ﾌﾗｸﾞ,平均単価,新平均単価開始日,新平均単価,ﾕｰｻﾞID,更新日付) "
					xSql = xSql & " VALUES "
					xSql = xSql & " (" & Session("wk_ComCD") & ","
					xSql = xSql & pTenpoCD & "," 
					xSql = xSql & pBusyoCD & "," 
					xSql = xSql & pFlg & ","
					xSql = xSql & pHeikinTanka & ","
					xSql = xSql & "'" & Kaisi & "',"
					xSql = xSql & pHeikinTanka_N & ","
					xSql = xSql & "'" & Session("LogonID") & "',"
					xSql = xSql & "'" & cfSetDateTime() & "')"
				'end if	
			else
				if pHeikinTanka=""  then
					xSql = " DELETE FROM A_平均単価F "
					xSql = xSql & " WHERE 企業CD="  & Session("wk_ComCD")	 	
					xSql = xSql & " AND   店舗CD="  & pTenpoCD 	
					xSql = xSql & " AND   部署CD="  & pBusyoCD	 	
					xSql = xSql & " AND   社員ﾌﾗｸﾞ=" & pFlg 	
				else
				
					xSql = " UPDATE A_平均単価F SET "
					xSql = xSql & " 平均単価="     & pHeikinTanka 
					xSql = xSql & ",新平均単価開始日=" & "'" & Kaisi & "'"
					xSql = xSql & ",新平均単価=" & pHeikinTanka_N
					xSql = xSql & ",ﾕｰｻﾞID="   & "'" & Session("LogonID") & "'"
					xSql = xSql & ",更新日付=" & "'" & cfSetDateTime() & "'"
					xSql = xSql & " WHERE 企業CD="  & Session("wk_ComCD")	 	
					xSql = xSql & " AND   店舗CD="  & pTenpoCD 	
					xSql = xSql & " AND   部署CD="  & pBusyoCD	 	
					xSql = xSql & " AND   社員ﾌﾗｸﾞ=" & pFlg
				end if 	
			end if
			xMsgCd = 1
			objRS.Close 
			objConn.execute xSql
			
			if err<>0 then
				call csOutputLogTxt(Err.Number,"asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gaf710")
				call asDisplayMsg(99)
				exit sub
			end if

			Heikin=""
			Heikin_N = ""
	
	else
		TenpoCD = split(pTenpoCD,",")
		BusyoCD = split(pBusyoCD,",")
		Flg = split(pFlg,",")
		HeikinTanka = split(pHeikinTanka,",")
		Kaisi_Nen = split(pKaisi_Nen,",")
		Kaisi_Gatu = split(pKaisi_Gatu,",")
		Kaisi_Hi = split(pKaisi_Hi,",")
		HeikinTanka_N = split(pHeikinTanka_N,",")

		for xIdx = 0 to request("hidKensu")
			
			Kaisi=""
			if (trim(Kaisi_Nen(xIdx)) = "") or (Kaisi_Nen(xIdx)="0") then
				kaisi = "9999/99/99"
			else	
				Kaisi = format(Kaisi_Nen(xIdx) & "/" & Kaisi_Gatu(xIdx) & "/" & Kaisi_HI(xIdx),"yyyy/mm/dd")
			end if
		
			xSql = " SELECT 平均単価 FROM A_平均単価F "	 	
			xSql = xSql & " WHERE 企業CD= "  & Session("wk_ComCD")	 	
			xSql = xSql & " AND   店舗CD= "  & TenpoCD(xIdx) 	
			xSql = xSql & " AND   部署CD= "  & BusyoCD(xIdx) 	 	
			xSql = xSql & " AND   社員ﾌﾗｸﾞ=" & Flg(xIdx) 
			objRS.Open xSql,objConn
	
			if err<>0 then
				call csOutputLogTxt(Err.Number,"asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gaf710")
				call asDisplayMsg(99)
				exit sub
			end if
	
			if trim(HeikinTanka(xIdx))="" or isnull(HeikinTanka(xIdx)) = true then
				Heikin = "null"
			else	
				Heikin = HeikinTanka(xIdx)
			end if
			
			if trim(HeikinTanka_N(xIdx))="" or isnull(HeikinTanka_N(xIdx)) = true then
				Heikin_N = "null" 
			else
				Heikin_N = HeikinTanka_N(xIdx)
			end if	
				
			if objRS.EOF then
				'if Heikin<>empty and Heikin_N = empty then
				'	Heikin_N = "0"
				'end if	
				'else
					xSql = " INSERT INTO A_平均単価F "
					xSql = xSql & " (企業CD,店舗CD,部署CD,社員ﾌﾗｸﾞ,平均単価,新平均単価開始日,新平均単価,ﾕｰｻﾞID,更新日付) "
					xSql = xSql & " VALUES "
					xSql = xSql & " (" & Session("wk_ComCD") & ","
					xSql = xSql & TenpoCD(xIdx) & "," 
					xSql = xSql & BusyoCD(xIdx) & "," 
					xSql = xSql & Flg(xIdx) & ","
					xSql = xSql & Heikin & ","
					xSql = xSql & "'" & Kaisi & "',"
					xSql = xSql & Heikin_N & ","
					xSql = xSql & "'" & Session("LogonID") & "',"
					xSql = xSql & "'" & cfSetDateTime() & "')"
				'end if	
			else
				if Heikin="" then
					xSql = " DELETE FROM A_平均単価F "
					xSql = xSql & " WHERE 企業CD="  & Session("wk_ComCD")	 	
					xSql = xSql & " AND   店舗CD="  & TenpoCD(xIdx) 	
					xSql = xSql & " AND   部署CD="  & BusyoCD(xIdx)	 	
					xSql = xSql & " AND   社員ﾌﾗｸﾞ=" & Flg(xIdx) 	
				else
					xSql = " UPDATE A_平均単価F SET "
					xSql = xSql & " 平均単価="     & Heikin 
					xSql = xSql & ",新平均単価開始日=" & "'" & Kaisi & "'"
					xSql = xSql & ",新平均単価=" & Heikin_N
					xSql = xSql & ",ﾕｰｻﾞID="   & "'" & Session("LogonID") & "'"
					xSql = xSql & ",更新日付=" & "'" & cfSetDateTime() & "'"
					xSql = xSql & " WHERE 企業CD="  & Session("wk_ComCD")	 	
					xSql = xSql & " AND   店舗CD="  & TenpoCD(xIdx) 	
					xSql = xSql & " AND   部署CD="  & BusyoCD(xIdx)	 	
					xSql = xSql & " AND   社員ﾌﾗｸﾞ=" & Flg(xIdx) 	
				end if
			end if
			xMsgCd = 1
			objRS.Close 
			objConn.execute xSql

			if err<>0 then
				call csOutputLogTxt(Err.Number,"asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gaf710")
				call asDisplayMsg(99)
				exit sub
			end if
	
			Heikin=""
			Heikin_N = ""
		next	
	end if
	
	'データベース接続解除
	call cfCloseDatabase

	call asDisplayMsg(xMsgCd)
end sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 1.0.0
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/12 Rev 8.3.12 新規作成  by 姫原
'************************************************************************
Dim apstrMsg

	select case pMsgCd
	case 1
		apstrMsg = "登録が終了しました"
	case 2
		apstrMsg = "該当データがありません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet %>">
<script Language="JavaScript">
<!--
	history.forward();
	parent.fraCommand.koushinimg.src="../images/koushin_disable.gif";
	parent.fraCommand.koushinimg.disabled=true;
//-->
</script>
</head>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<font color="red"><b><%=apstrMsg%></b></font></td></tr>
	</table>
</body>
	
</html>
<% 
End sub
%>


