<%@ Language=VBScript %><% Option Explicit %>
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
'*  更新履歴    : 2008/03/04 Rev 8.3.4 新規作成  by 姫原
'*              : 2009/10/01 Rev 9.10.1 一度も締めが行われていない場合、検索結果なしとなるバグ修正 by M.Iiduka
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
function asOn()
{
    parent.fraCommand.koushinimg.removeAttribute("disabled");
    parent.fraCommand.koushinimg.src="../images/koushin.gif";
	parent.fraCommand.koushinimg.onMouseOver="parent.fraCommand.koushinimg1();"
	parent.fraCommand.koushinimg.onMouseOut="parent.fraCommand.koushinimg2();"
}

//検索ボタン使用不可解除
function CommandRedrawOK()
{
    parent.fraCommand.kensakuimg.removeAttribute("disabled");
    parent.fraCommand.kensakuimg.src="../images/kensakukaishi.gif";
}

function afKingakuKei(pIdx)
{
	var wk=0
	if (frmMeisai.hidGenzaiGaku.length==undefined){
		if (frmMeisai.hidKonkaiGaku.value==""){
			wk=cfChgStrToNum(frmMeisai.hidGenzaiGaku.value) + 0;
			}
		else
			{	
			wk=cfChgStrToNum(frmMeisai.hidGenzaiGaku.value) + Number(frmMeisai.hidKonkaiGaku.value)
			}
		wk=(wk*100)
		wk=Math.round(wk)
		wk=(wk / 100)
		ZanGaku.innerText=cfChgNumToStr(wk.toFixed(2),1);
	}else{
		if (frmMeisai.hidKonkaiGaku[pIdx].value==""){
			wk=cfChgStrToNum(frmMeisai.hidGenzaiGaku[pIdx].value) + 0;
			}
		else
			{	
			wk=cfChgStrToNum(frmMeisai.hidGenzaiGaku[pIdx].value) + Number(frmMeisai.hidKonkaiGaku[pIdx].value)
			}
		wk=(wk*100)
		wk=Math.round(wk)
		wk=(wk / 100)
		ZanGaku[pIdx].innerText=cfChgNumToStr(wk.toFixed(2),1);
	}
}

function asIkkatsu()
{
	
	var wk1
	var wk2
		
	if (frmIkkatsu.IkkatsuGaku.value==""){
		return false;}
		 
	if (frmMeisai.hidKensu.value==0){
		frmMeisai.hidKonkaiGaku.value=frmIkkatsu.IkkatsuGaku.value
		wk=cfChgStrToNum(frmMeisai.hidGenzaiGaku.value)+cfChgStrToNum(frmIkkatsu.IkkatsuGaku.value)
		ZanGaku.innerText=cfChgNumToStr(wk.toFixed(2),1);
		}
	else{
		for (xIdx=0; xIdx<=frmMeisai.hidKensu.value; xIdx++){ 
			frmMeisai.hidKonkaiGaku[xIdx].value=frmIkkatsu.IkkatsuGaku.value
			wk=cfChgStrToNum(frmMeisai.hidGenzaiGaku[xIdx].value) + cfChgStrToNum(frmIkkatsu.IkkatsuGaku.value);
			ZanGaku[xIdx].innerText=cfChgNumToStr(wk.toFixed(2),1);
			}
	}
}

function afTextChk(pObj)
{

	<% csFuncIsNumeric2 %>

	if (csFuncIsNumeric2(pObj,6,0)== false){return false};
	
	if (pObj < 0) {
		alert("マイナス金額は入力できません");
		return false;}

	return true;
}

function afKoushinChk()
{

	<% csFuncIsNumeric2 %>
	
	var wk=""
	var xIdx
	if (frmMeisai.hidGenzaiGaku.length==undefined){
		wk=Number(frmMeisai.hidGenzaiGaku.value) + Number(frmMeisai.hidKonkaiGaku.value);
		
		if (csFuncIsNumeric2(frmMeisai.hidKonkaiGaku,6,0)== false){return false};

		if (frmMeisai.hidKonkaiGaku.value < 0){
			alert("マイナス金額は入力できません");
			return false;}

	}else{
		
		for (xIdx=0; xIdx<frmMeisai.hidGenzaiGaku.length; xIdx++){
			wk=Number(frmMeisai.hidGenzaiGaku[xIdx]) + Number(frmMeisai.hidKonkaiGaku[xIdx].value);

			if (csFuncIsNumeric2(frmMeisai.hidKonkaiGaku[xIdx],6,0)== false){return false};

			if (frmMeisai.hidKonkaiGaku[xIdx].value < 0){
				alert("マイナス金額は入力できません");
				return false;}
			}
	}			
		
	if (wk > 99999999) {
		alert("入金後残高が99,999,999を越えています")
		return false;
	}else{
		return true;
	}		
}

//-->
</script>
<%
	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintHyoujiKensu			'表示件数
	Dim agintTirasiSikibetuCdFrom	'ﾁﾗｼ識別番号(From)
	Dim agintTirasiSikibetuCdTo		'ﾁﾗｼ識別番号(To)
	Dim agstrTirasiNm				'ﾁﾗｼ名称
	Dim agintTirasiSetteiKbn		'ﾁﾗｼ設定区分
	Dim agintYear					'日付指定(年)
	Dim agintMonth					'日付指定(月)
	Dim agintDay					'日付指定(日)
	Dim agstrDate					'日付指定
	Dim agstrTaisyo					'選択対象名称(業態名or店舗名)
	Dim aglngTotalData				'データレコード数
	Dim agstrGetData()				'データ（配列）
	Dim agintResultData				'データ抽出結果
	Dim agintTirasiKbn				'ﾁﾗｼ区分
	Dim agstrUserID					'ユーザID
	Dim agstrDateTime				'システム日付
	Dim aglngKigyoCd				'ﾛｸﾞｲﾝ企業CD
	Dim agintPageSosu				'ページ総数
	Dim agintPage					'現在ページ
	Dim aglngRcdNum

	Dim agstrSelTaisyo
	
	Dim agYear


'定数宣言
	Const COL_GYOTAICD = 0
	Const COL_TAISYONM = 1
	Const COL_TIRASICD = 2
	Const COL_TIRASINM = 3
	Const COL_KAISHI = 4
	Const COL_SYURYO = 5
	Const COL_SYOHINSU = 6
	Const COL_TENPOCD = 7
	Const COL_TENPONM = 8
	Const COL_DATAKBN = 9
	Const COL_TIRASIKBN = 10
	
	'メイン
	call asMain
	
	'データベース接続解除
	call cfCloseDatabase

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
		if not(afChkSime()) then
			exit sub
		end if
			
		if not(afGetData()) then
			exit sub
		end if
		
		call asMeisaiHTML
	
	end select

End sub
%>

<%
function afChkSime()
'************************************************************************
'*  関数名　　: afChkSime() 
'*  版数　　　: 001
'*  機能概要　: 締日チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/04 Rev 8.3.4 版数を001とする  by 姫原
'*  更新履歴  : 2008/12/03 Rev 8.12.3 店舗単位での締めに伴う対応  by M.Iiduka
'*  更新履歴  : 2009/10/01 Rev 9.10.1 一度も締めが行われていない場合、検索結果なしとなるバグ修正 by M.Iiduka
'************************************************************************
Dim xIdx
Dim xTenpo
	
	afChkSime=false

	agstrDate="'" & Request("kensakuYear") & "/" & right("0" & Request("kensakuMonth"),2) & "/" & right("0" & Request("kensakuDay"),2) & "'"
	xTenpo = Request("selTaisyo")
	
	xstr = " SELECT 店舗最小締年月日"
	xstr = xstr & " FROM ("
	'xstr = xstr & "	  SELECT MIN(締年月日) 店舗最小締年月日"
	'xstr = xstr & "	  FROM (SELECT MAX(締年月日) 締年月日 FROM f_小口現金締f WHERE 企業cd=" & aglngKigyoCd & " GROUP BY 店舗cd)F_締"
	xstr = xstr & "SELECT MIN(締年月日) 店舗最小締年月日 "
	xstr = xstr & "FROM (SELECT ISNULL(MAX(締年月日),'0000/00/00') 締年月日 FROM (SELECT * FROM M_店舗 WHERE 店舗区分=0) M_店舗 LEFT JOIN F_小口現金締F "
	xstr = xstr & "ON M_店舗.企業CD=F_小口現金締F.企業CD AND M_店舗.店舗CD=F_小口現金締F.店舗CD "
	xstr = xstr & "WHERE M_店舗.企業cd=" & aglngKigyoCd & " GROUP BY M_店舗.店舗cd)F_締 "
	xstr = xstr & " )F_締2 WHERE 店舗最小締年月日 >= " & agstrDate
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")	

	agintResultData = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),100,aglngRcdNum,aglngTotalData,agstrGetData,false)				
	
	select case agintResultData
		case SQL_DATA_NONE
		case SQL_NG
		'エラー時の処理
			call csOutputLogTxt(Err.Number,"afChkSime(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gff120")
			call asDisplayMsg(99)
			exit function
		case else	
			call asDisplayMsg(3)
			exit function
	end select		

	afChkSime=true
	

End function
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
'*  更新履歴　: 2008/03/04 Rev 8.3.4 版数を001とする  by 姫原
'*  更新履歴  : 2008/12/03 Rev 8.12.3 店舗単位での締めに伴う対応  by M.Iiduka
'*  更新履歴  : 2009/10/01 Rev 9.10.1 一度も締めが行われていない場合、検索結果なしとなるバグ修正 by M.Iiduka
'************************************************************************
Dim xIdx
Dim flg
Dim xTenpo
Dim xTenpoSql
	
	afGetData=false

	agstrDate="'" & Request("kensakuYear") & "/" & right("0" & Request("kensakuMonth"),2) & "/" & right("0" & Request("kensakuDay"),2) & "'"
	xTenpo = Request("selTaisyo")

	xstr= " SELECT 店舗.*,前回日付.最終日付,前回金額.前回入金額,金額 今回入金額,残高.前月残高,入金.今月入金額,出金.今月出金額 "
	xstr= xstr & " FROM "
	xstr= xstr & " (SELECT 企業CD,店舗CD,店舗名称 "
	xstr= xstr & " FROM M_店舗 WHERE 店舗区分=0) 店舗 "
	xstr= xstr & " LEFT JOIN "
	xstr= xstr & " F_小口現金入金F "
	xstr= xstr & " ON 店舗.企業CD=F_小口現金入金F.企業CD AND 店舗.店舗CD=F_小口現金入金F.店舗CD AND F_小口現金入金F.年月日=" & agstrDate
	xstr= xstr & " LEFT JOIN "
	xstr= xstr & " (SELECT 企業cd,店舗cd,max(年月日) 最終日付 "
	xstr= xstr & " FROM f_小口現金入金f "
	xstr= xstr & " WHERE 年月日<" & agstrDate
	xstr= xstr & " GROUP BY 店舗cd,企業CD) 前回日付 "
	xstr= xstr & " ON 前回日付.企業cd=店舗.企業cd "
	xstr= xstr & " AND 前回日付.店舗cd=店舗.店舗cd "
	xstr= xstr & " LEFT JOIN "
	xstr= xstr & " (SELECT 企業cd,店舗cd,年月日,金額 前回入金額 "
	xstr= xstr & " FROM f_小口現金入金f ) 前回金額 "
	xstr= xstr & " ON 前回金額.企業cd=店舗.企業cd "
	xstr= xstr & " AND 前回金額.店舗cd=店舗.店舗cd "
	xstr= xstr & " AND 前回金額.年月日=前回日付.最終日付 "
	xstr= xstr & " LEFT JOIN "
	xstr= xstr & " (SELECT 企業CD,店舗CD,締年月日,当月残高 前月残高 "
	xstr= xstr & " FROM F_小口現金締F "
	xstr= xstr & " WHERE 企業CD=" & aglngKigyoCd & " AND 締年月日=(SELECT MAX(締年月日) FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & ") ) 残高 "
	xstr= xstr & " ON 残高.企業CD=店舗.企業CD AND 残高.店舗CD=店舗.店舗CD "
	xstr= xstr & " LEFT JOIN "
	xstr= xstr & " (SELECT 企業CD,店舗CD,SUM(金額) 今月入金額 "
	xstr= xstr & " FROM F_小口現金入金F "
	xstr= xstr & " WHERE 企業CD=" & aglngKigyoCd & " AND 年月日>ISNULL((SELECT MAX(締年月日) FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & "),'1900/01/01') "
	xstr= xstr & " AND 年月日 <=" & agstrDate 
	xstr= xstr & " GROUP BY 企業CD,店舗CD) 入金 "
	xstr= xstr & " ON 入金.企業CD=店舗.企業CD AND 入金.店舗CD=店舗.店舗CD "
	xstr= xstr & " LEFT JOIN "
	xstr= xstr & " (SELECT 企業CD,店舗CD,SUM(金額) 今月出金額 "
	xstr= xstr & " FROM F_小口現金出金F "
	xstr= xstr & " WHERE 企業CD=" & aglngKigyoCd & " AND 年月日>ISNULL((SELECT MAX(締年月日) FROM F_小口現金締F WHERE 企業CD=" & aglngKigyoCd & "),'1900/01/01')"
	xstr= xstr & " AND 年月日 <=" & agstrDate 
	xstr= xstr & " GROUP BY 企業CD,店舗CD) 出金 "
	xstr= xstr & " ON 出金.企業CD=店舗.企業CD AND 出金.店舗CD=店舗.店舗CD "
	xstr= xstr & " WHERE 店舗.企業CD=" & aglngKigyoCd
	
	if left(xTenpo,8) <> "NOSELECT" then
		xstr = xstr & " AND 店舗.店舗CD IN (" & xTenpo & ") "
	end if

	xstr = xstr & " AND 店舗.店舗CD IN ("
'	xstr = xstr & " SELECT 店舗CD FROM (SELECT 店舗CD,MAX(締年月日) 締年月日 FROM f_小口現金締f WHERE 企業CD=" & aglngKigyoCd
'	xstr = xstr & " GROUP BY 店舗cd) F_締 "
'	xstr = xstr & " WHERE 締年月日 < " & agstrDate
	xstr = xstr & " SELECT 店舗CD FROM (SELECT M_店舗.店舗CD,isnull(MAX(締年月日),'0000/00/00') 締年月日 "
	xstr = xstr & "						FROM (SELECT * FROM M_店舗 WHERE 店舗区分=0) M_店舗 LEFT JOIN f_小口現金締f ON M_店舗.企業CD=F_小口現金締F.企業CD and M_店舗.店舗CD=F_小口現金締F.店舗CD "
	xstr = xstr & "						WHERE M_店舗.企業CD=" & aglngKigyoCd & " GROUP BY M_店舗.店舗CD) F_締 " 
	xstr = xstr & " WHERE 締年月日 < " & agstrDate 
	xstr = xstr & " ) "
	xstr = xstr & " ORDER BY 店舗.店舗CD "

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")	

	agintResultData = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),100,aglngRcdNum,aglngTotalData,agstrGetData,false)				
	
	select case agintResultData
		case SQL_DATA_NONE
		'データ無し処理
			call asDisplayMsg(2)
			exit function
		case SQL_NG
		'エラー時の処理
			call csOutputLogTxt(Err.Number,"afGetData(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gff120")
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
'*  更新履歴    : 2008/03/04 Rev 8.3.4 版数を001とする  by 姫原
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

Dim xIdx
Dim apstrTirasiHani
Dim xCurWk
%>
<script language="javascript">
<!--
    CommandRedrawOK();
//-->
</script>
<body onload=asOn();>
<% call cfChgNumToStr%>
<% call cfChgStrToNum %>

<table WIDTH="770px" align="center">
<tr>
<td>
			<table WIDTH="340px" align="right"  BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
				<form action="kakunin.asp" method="post" name="frmIkkatsu" target="fraIkkatsu" onsubmit="return false">
					<tr align="center" height="22px">
						<td width="110px" bgcolor="<% = GF_TABLE_TITLE %>"><font color="white">一括入金</font>
						</td>
						<td align="right" bgcolor="<%=GF_TABLE_FIELD%>">
							<input style="text-align: right; width:calc(100% - 65px);" name="IkkatsuGaku" maxlength=6 onchange="afTextChk(this)">
							<input type = "button" value = "　反　映　" name="hidTirasiSikibetuCd" onclick="asIkkatsu()">
						</td>
					</tr>
				</form>
			</table>	
</td></tr>
</table>
			<table WIDTH="770px" align="center"  BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
				<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
					<colgroup width="220px" height="22px"></colgroup>
					<colgroup width="110px" height="22px"></colgroup>
					<colgroup width="110px" height="22px"></colgroup>
					<colgroup width="110px" height="22px"></colgroup>
					<colgroup width="110px" height="22px"></colgroup>
					<colgroup width="110px" height="22px"></colgroup>
					
					<tr align="center">
						<td bgcolor="<% = GF_TABLE_TITLE %>"><font color="white">店舗名</font>
						<input type = "hidden" value = "1" name="hidPhase">
						</td>
						<td bgcolor="<% = GF_TABLE_TITLE %>"><font color="white">前回入金日</font>
						</td>
						<td bgcolor="<% = GF_TABLE_TITLE %>"><font color="white">前回入金額</font>
						</td>
						<td bgcolor="<% = GF_TABLE_TITLE %>"><font color="white">現在残高</font>
						</td>
						<td bgcolor="<% = GF_TABLE_TITLE %>"><font color="white">今回入金額</font>
						</td>
						<td bgcolor="<% = GF_TABLE_TITLE %>"><font color="white">入金後残高</font>
						</td>
					</tr>
					<% for xIdx = 0 to ubound(agstrGetData,2) 	%>
							<tr>
								<td colspan="1" align="reft" bgcolor="<%=GF_TABLE_FIELD%>">
									<input type="hidden" name="hidTenpoCD" value="<%=agstrGetData(1,xIdx)%>">
									<%=agstrGetData(2,xIdx)%>
								</td>
								
								<td align="center" bgcolor="<%=GF_TABLE_FIELD%>">
									<input type="hidden" name ="hidZenkaiDay">
										<%=agstrGetData(3,xIdx)%>
							</td>
								<td align="right" bgcolor="<%=GF_TABLE_FIELD%>">
									<input type="hidden" name ="hidZenkaiGaku">
									<% if isnull(agstrGetData(4,xIdx)) = false then %>
										<%=FormatNumber(agstrGetData(4,xIdx),0)%>
									<% end if %>	
								</td>
								<td align="right" bgcolor="<%=GF_TABLE_FIELD%>">
									<% xCurWk=0
									   if isnull(agstrGetData(6,xIdx)) = false then 
											xCurWk = ccur(agstrGetData(6,xIdx))
									   end if	
									
									   if isnull(agstrGetData(7,xIdx)) = false then 	
											xCurWk = xCurWk + ccur(agstrGetData(7,xIdx))
									   end if	
									  
									   if isnull(agstrGetData(8,xIdx)) = false then 	
											xCurWk = xCurWk - ccur(agstrGetData(8,xIdx))
									   end if
									   
									   if isnull(agstrGetData(5,xIdx)) = false then
											xCurWk = xCurWk - ccur(agstrGetData(5,xIdx))
									   end if	
									   %> 	
									
									<input type="hidden" name ="hidGenzaiGaku" value="<%=FormatNumber(xCurWk,2,true,false,true)%>">
									  <% if xCurWk = 0 then %>
										<%="0.00"%>
									  <% else %>	
										<%=FormatNumber(xCurWk,2,true,false,true)%>
									  <% end if %>	
								</td>
								<td align="right" bgcolor="<%=GF_TABLE_FIELD%>">
									<%if agstrGetData(5,xIdx) = "0" then %>
										<input style="text-align: right;" name ="hidKonkaiGaku" maxlength=6 onchange="if(afTextChk(this)){afKingakuKei(<%=xIdx%>);}">
									<%else%>	
										<input style="text-align: right;" name ="hidKonkaiGaku" maxlength=6 value="<%=agstrGetData(5,xIdx)%>" onchange="if(afTextChk(this)){afKingakuKei(<%=xIdx%>);}">
									<%end if%>
								</td>
								<td align="right" bgcolor="<%=GF_TABLE_FIELD%>">
									<input align="right" type="hidden" name ="hidZanGaku">
									<span id="ZanGaku">
									<% 'if xCurWk = 0 then %>
										<%'="0.00"%>
									<% 'else %>
										<% 	if isnull(agstrGetData(5,xIdx)) = false then
												xCurWk = xCurWk + ccur(agstrGetData(5,xIdx))
											end if %>

										<%=FormatNumber(xCurWk ,2,true,false,true)%>
									<% 'end if %></span>	
								</td>
						</tr>	
							

				<% next	%>
				<input type="hidden" name ="hidKensu" value="<%=ubound(agstrGetData,2)%>">
				<!--input type="hidden" name="selYear">
				<input type="hidden" name="selMonth">
				<input type="hidden" name="selDay"-->
				<input type="hidden" name="selYear" value="<%=Request("kensakuYear")%>">
				<input type="hidden" name="selMonth" value="<%=Request("kensakuMonth")%>">
				<input type="hidden" name="selDay" value="<%=Request("kensakuDay")%>">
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
'*  機能概要　: 
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/04 Rev 8.3.4 新規作成  by 姫原
'*  更新履歴  : 2008/12/03 Rev 8.12.3 店舗単位での締めに伴う対応  by M.Iiduka
'************************************************************************

Dim InsDate
Dim pTenpoCD
Dim TenpoCD
Dim pKingaku
Dim Kingaku 
Dim xSql 
Dim xIdx 
Dim xMsgCd
Dim xWk

on error resume next

	agstrDate="'" & Request("selYear") & "/" & right("0" & Request("selMonth"),2) & "/" & right("0" & Request("selDay"),2) & "'"
	
	pKingaku = request("hidKonkaiGaku")
	
	pTenpoCD = request("hidTenpoCD")
	
	'締チェック
	xstr = " SELECT 店舗最小締年月日"
	xstr = xstr & " FROM ("
	xstr = xstr & "	  SELECT MIN(締年月日) 店舗最小締年月日"
	xstr = xstr & "	  FROM (SELECT MAX(締年月日) 締年月日 FROM f_小口現金締f WHERE 企業cd=" & aglngKigyoCd & " GROUP BY 店舗cd)F_締"
	xstr = xstr & " )F_締2 WHERE 店舗最小締年月日 >= " & agstrDate

	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")	

	agintResultData = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),100,aglngRcdNum,aglngTotalData,agstrGetData,false)				
	
	select case agintResultData
		case SQL_DATA_NONE
		case SQL_NG
		'エラー時の処理
			call csOutputLogTxt(Err.Number,"asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gff120")
			call asDisplayMsg(99)
			exit sub
		case else	
			call asDisplayMsg(3)
			exit sub
	end select		
	
	'データ登録処理
	if request("hidKensu")=0 then
		Kingaku = pKingaku
	
		xSql = " SELECT 金額 FROM F_小口現金入金F "	 	
		xSql = xSql & " WHERE 企業CD="  & Session("wk_ComCD")	 	
		xSql = xSql & " AND   店舗CD="  & pTenpoCD 	
		xSql = xSql & " AND   年月日=" & agstrDate & ""	 	
		objRS.Open xSql,objConn
	
		if objRS.EOF then
			if Kingaku <> "0" and trim(Kingaku) <> "" then
			xSql = " INSERT INTO F_小口現金入金F "
			xSql = xSql & " (企業CD,店舗CD,年月日,金額,ﾕｰｻﾞID,更新日付) "
			xSql = xSql & " VALUES "
			xSql = xSql & " (" & Session("wk_ComCD") & ","
			xSql = xSql & pTenpoCD & "," 
			xSql = xSql & agstrDate & "," 
			xSql = xSql & Kingaku & ","
			xSql = xSql & "'" & Session("LogonID") & "',"
			xSql = xSql & "'" & cfSetDateTime() & "')"
			end if
		else
			if trim(Kingaku)="" then
				Kingaku = 0
			end if
			
			xSql = " UPDATE F_小口現金入金F SET "
			xSql = xSql & " 金額="     & Kingaku
			xSql = xSql & ",ﾕｰｻﾞID="   & "'" & Session("LogonID") & "'"
			xSql = xSql & ",更新日付=" & "'" & cfSetDateTime() & "'"
			xSql = xSql & " WHERE 企業CD="  & Session("wk_ComCD")	 	
			xSql = xSql & " AND   店舗CD="  & pTenpoCD 	
			xSql = xSql & " AND   年月日=" & agstrDate & " "	 	
		end if
		xMsgCd = 1
		objRS.Close 
		objConn.execute xSql

		if err <> 0 then
			call csOutputLogTxt(Err.Number,"asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gff120")
			call asDisplayMsg(99)
			exit sub
		end if			
	else
		Kingaku = split(pKingaku,",")
		TenpoCD = split(pTenpoCD,",")
		
		for xIdx = 0 to request("hidKensu")
			
			xSql = " SELECT 金額 FROM F_小口現金入金F "	 	
			xSql = xSql & " WHERE 企業CD="  & Session("wk_ComCD")	 	
			xSql = xSql & " AND   店舗CD="  & TenpoCD(xIdx) 	
			xSql = xSql & " AND   年月日=" & agstrDate & ""	 	
			objRS.Open xSql,objConn
	
			if objRS.EOF then
				if Kingaku(xIdx) <> "0" and TRIM(Kingaku(xIdx)) <> "" then
				xSql = " INSERT INTO F_小口現金入金F "
				xSql = xSql & " (企業CD,店舗CD,年月日,金額,ﾕｰｻﾞID,更新日付) "
				xSql = xSql & " VALUES "
				xSql = xSql & " (" & Session("wk_ComCD") & ","
				xSql = xSql & TenpoCD(xIdx) & "," 
				xSql = xSql & agstrDate & "," 
				xSql = xSql & Kingaku(xIdx) & ","
				xSql = xSql & "'" & Session("LogonID") & "',"
				xSql = xSql & "'" & cfSetDateTime() & "')"
				end if
			else
				if trim(Kingaku(xIdx))="" then
					Kingaku(xIdx) = 0
				end if
									
				xSql = " UPDATE F_小口現金入金F SET "
				xSql = xSql & " 金額="     & Kingaku(xIdx)
				xSql = xSql & ",ﾕｰｻﾞID="   & "'" & Session("LogonID") & "'"
				xSql = xSql & ",更新日付=" & "'" & cfSetDateTime() & "'"
				xSql = xSql & " WHERE 企業CD="  & Session("wk_ComCD")	 	
				xSql = xSql & " AND   店舗CD="  & TenpoCD(xIdx) 	
				xSql = xSql & " AND   年月日=" & agstrDate & " "	 	
			end if
			xMsgCd = 1
			objRS.Close 
			objConn.execute xSql

			if err <> 0 then
				call csOutputLogTxt(Err.Number,"asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gff120")
				call asDisplayMsg(99)
				exit sub
			end if			

		next	
	end if	

	call asDisplayMsg(xMsgCd)
end sub
%>

<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/4 Rev 8.3.4 新規作成  by 姫原
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim apstrMsg

	select case pMsgCd
	case 1
		apstrMsg = "登録が終了しました"
	case 2
		apstrMsg = "該当データがありません"
	case 3
		apstrMsg = "締日を過ぎたデータは入力できません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_StyleSheet %>">
<script Language="JavaScript">
<!--
    history.forward();
    CommandRedrawOK();
	parent.fraCommand.koushinimg.src="../images/koushin_disable.gif";
	parent.fraCommand.koushinimg.setAttribute("disabled", true);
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


