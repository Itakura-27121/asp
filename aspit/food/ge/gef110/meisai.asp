<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=GE_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</script>

</head>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/10/04 Ver 001 版数を001とする  by 高松
'************************************************************************
	dim agvalKihonTbl()		'データ保存配列(M_シフト基本)
							'0:【分析時間単位】
							'1:【開始時間】
							'2:【終了時間】
	
	dim agvalKihonCnt		'M_シフト基本抽出レコード件数		
	

	dim agvalJininTbl()		'データ保存配列(E_曜日別時間別人員F)
							'0:【時間】
							'1:【分】
							'2:【必要人数】

	dim agvalJininCnt		'E_曜日別時間別人員F抽出レコード件数		
							
	dim agvalTimeTbl()		'データ保存配列
							'0:【WK時間】
							'1:【99時 or 99時99分】
							'2:【必要人員】

	dim agvalMakeTbl()		'データ保存配列
							'0:【WK時間】
							'1:【99時 or 99時99分】
							'2:【必要人員】



	dim agvalDataCnt		'検索結果データ件数

	dim agvalTimeCnt		'検索結果データ件数
	dim agvalTimeKbn        '分析時間単位【0:1時間,1:30分】


	dim agPhase				'フェイズフラグ

	Dim aglngKigyoCd		'企業CD



	dim apstrZero		'デフォルト表示
	dim apintPoint		'小数桁数
	dim apstrTblName	'検索の時[E_曜日別時間別人員 or E_曜日別時間別確定人員F],再計算の時[E_ｼﾌﾄ売上割合WK]
	dim apintMaxLength	'入力可能桁数



	select case request("hidPatern")
	case "2"
		apstrTblName = "E_曜日別時間別確定人員F"
		apintPoint = 0
		apstrZero = "0"
		apintMaxLength = 3
	case "3"
		apstrTblName = "E_曜日別時間別人員WK"
		apintPoint = 2
		apstrZero = "0.00"
		apintMaxLength = 6
	case else
		apstrTblName = "E_曜日別時間別人員F"
		apintPoint = 2
		apstrZero = "0.00"
		apintMaxLength = 6
	end select
	

	'メイン処理
	call asMain

sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	call cfChgNumToStr
	call cfChgStrToNum
	call cfFormatNumber

	aglngKigyoCd = Session("wk_ComCD")			'企業CDの保存
	
	agPhase = Request("hidPhase")				'処理モードの保存(1:検索,2:再計算,3:更新)

	select case agPhase
	case "1","2"	'1:検索,2:再計算
		select case afGetShiftTime				'シフト基本Ｍ検索
		case SQL_SUCCESS
			select case afDataGet				'E_曜日別時間別人員Ｆ検索
			case SQL_SUCCESS, SQL_DATA_NONE
				call asHTML
				call asEditJAVA
			case SQL_NG
			end select
		case SQL_DATA_NONE
			call asDisplayMsg(4)				'シフト基本Ｍが無い！！
		case SQL_NG
			call asDisplayMsg(4)				'シフト基本Ｍが無い！！
		end select
	case "3"		'3:更新
		if afDataTouroku = true then
			call asDisplayMsg(2)
		end if
	end select

End sub

%>
<%
Function afDataGet()
'************************************************************************
'*  関数名　　: afDataGet() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（E_ｼﾌﾄ売上割合F・E_WK_ｼﾌﾄ売上割合F）
'*  引数　　　: apintFileCd:ﾌｧｲﾙ呼び出しCD
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
	dim apintDataCnt    'ｼﾌﾄ売上割合件数
	dim apintTimeCnt    'ｼﾌﾄ時間帯件数
	Dim apintResultFlg
	Dim xTempArray()
	Dim xTemp
	Dim apstrStartTime
	Dim apstrEndTime
	
	dim sResult			'SQL実行結果
	
	dim apstrChgTime	'分析が1時間単位の時 0分,30分単位の時 0or30分がセット
	dim apintBunbo		'分析が1時間単位の時 4,30分単位の時 2

	dim apintIdx		'添え字

	dim i

on error resume next



	if agvalTimeKbn = "0" then 
		apstrChgTime = 0 
		apintBunbo = 4
	else 
		apstrChgTime = 30 
		apintBunbo = 2
	end if

	'--*---*---ファイル検索--*---*---
	'SQL文作成
	xStr = "SELECT 時間, "
	xStr = xStr & "CASE  分 "
	xStr = xStr & "WHEN 0 THEN 0 "
	xStr = xStr & "WHEN 15 THEN 0 "
	xStr = xStr & "WHEN 30 THEN " & apstrChgTime & " " 
	xStr = xStr & "WHEN 45 THEN " & apstrChgTime & " "
	xStr = xStr & "ELSE 0 END AS 分, "
	xStr = xStr & "SUM(必要人数)/" & apintBunbo & " AS 必要人数, "
	xStr = xStr & "CASE 曜日 WHEN 1 THEN 8 "
	xStr = xStr & "ELSE 曜日 END AS 曜日 "
	if Request("hidPatern") <> "2" then  '2:確定人数以外の場合 
		xStr = xStr & ",平均売上金額 "
	end if
	xStr = xStr & "FROM " & apstrTblName & " "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 店舗CD = " & Request("selTenpo")
	xStr = xStr & " AND 部署CD = " & Request("selBusyo")
'		xStr = xStr & " AND 曜日 = " & Request("selWeek")
	xStr = xStr & " GROUP BY 時間,"
	xStr = xStr & "CASE  分 "
	xStr = xStr & "WHEN 0 THEN 0 "
	xStr = xStr & "WHEN 15 THEN 0 "
	xStr = xStr & "WHEN 30 THEN " & apstrChgTime & " " 
	xStr = xStr & "WHEN 45 THEN " & apstrChgTime & " "
	xStr = xStr & "ELSE 0 END, "	
	xStr = xStr & "CASE 曜日 WHEN 1 THEN 8 "
	xStr = xStr & "ELSE 曜日 END "
	if Request("hidPatern") <> "2" then  '2:確定人数以外の場合
		xStr = xStr & ",平均売上金額 "
	end if
	xStr = xStr & "ORDER BY "
	xStr = xStr & "時間,"
	xStr = xStr & "CASE  分 "
	xStr = xStr & "WHEN 0 THEN 0 "
	xStr = xStr & "WHEN 15 THEN 0 "
	xStr = xStr & "WHEN 30 THEN " & apstrChgTime & " " 
	xStr = xStr & "WHEN 45 THEN " & apstrChgTime & " "
	xStr = xStr & "ELSE 0 END, "	
	xStr = xStr & "CASE 曜日 WHEN 1 THEN 8 "
	xStr = xStr & "ELSE 曜日 END "
	'データ取得
	sResult = cfMkArraySearchData(xStr,agvalJininCnt,agvalJininTbl,true)
	

	redim preserve agvalMakeTbl(4,336)

	'曜日ごとのタイムテーブル作成
	for apintTimeCnt = 0 to agvalTimeCnt - 1 step 1
		for apintIdx=0 to 6
			'"0800"
			agvalMakeTbl(0,cint(apintTimeCnt)*7+cint(apintIdx))=agvalTimeTbl(0,apintTimeCnt)
			'"08時00分"
			agvalMakeTbl(1,cint(apintTimeCnt)*7+cint(apintIdx))=agvalTimeTbl(1,apintTimeCnt)
			'必要人数
			agvalMakeTbl(2,cint(apintTimeCnt)*7+cint(apintIdx))=0
			'曜日(月～日,2～8)
			agvalMakeTbl(3,cint(apintTimeCnt)*7+cint(apintIdx))=apintIdx+2
			'平均売上金額
			agvalMakeTbl(4,cint(apintTimeCnt)*7+cint(apintIdx))=0
		next
	next


	'--*---*---ＷＫ領域へデータ格納--*---*---
	select case sResult
	case SQL_SUCCESS

		'レコード取得件数分繰り返す
		for agvalJininCnt = 0 to agvalJininCnt - 1 step 1
			
			'タイムテーブル件数分繰り返す
			for apintTimeCnt = 0 to ubound(agvalMakeTbl,2) - 1 step 1

				'タイムテーブルと一致した時間のみ必要人数をセットする(時間、曜日)
				if (right("0" & trim(agvalJininTbl(0,agvalJininCnt)),2) & right("0" & trim(agvalJininTbl(1,agvalJininCnt)),2) _
					= trim(agvalMakeTbl(0,apintTimeCnt))) and _
					(trim(agvalJininTbl(3,agvalJininCnt)) = trim(agvalMakeTbl(3,apintTimeCnt))) then

					agvalMakeTbl(2,apintTimeCnt) = agvalJininTbl(2,agvalJininCnt)             '必要人数
					
					exit for

				end if

			next
			
			if Request("hidPatern") <> "2" then  '2:確定人数以外の場合                        '平均売上金額
				agvalMakeTbl(4,trim(agvalJininTbl(3,agvalJininCnt)) - 2) = agvalJininTbl(4,agvalJininCnt)
			end if
		next

	end select	
	afDataGet = sResult
end Function
%>

<%
function afGetshiftTime()
'************************************************************************
'*  関数名　　: afGetshiftTime() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得（M_ｼﾌﾄ基本）
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
	dim apstrEndTime	'シフト管理終了時間
	dim apstrWkTime		'WK時間

	dim apintCnt		'添え字
	
	dim sResult			'SQL実行結果
	
	apintCnt = 0

	erase agvalTimeTbl

	'--*---*---ファイル検索--*---*---
	'SQL文作成
	xStr = "SELECT 分析時間単位,開始時間,終了時間 "
	xStr = xStr & "FROM M_ｼﾌﾄ基本 "
	xStr = xStr & "WHERE 企業CD = " & Session("wk_ComCD")
	
	'データ取得
	sResult = cfMkArraySearchData(xStr,agvalKihonCnt,agvalKihonTbl,true)
	
	'--*---*---ＷＫ領域へデータ格納--*---*---
	select case sResult		'シフト基本有り
	case SQL_SUCCESS

		agvalTimeKbn = agvalKihonTbl(0,0)										'分析時間単位
		apstrWkTime = left(agvalKihonTbl(1,0),2) & right(agvalKihonTbl(1,0),2)	'シフト管理開始時間
		apstrEndTime = left(agvalKihonTbl(2,0),2) & right(agvalKihonTbl(2,0),2)	'シフト管理終了時間

		
'開始時間か終了時間のどちらかに時間が入ってない場合は、データがないと見なす
		if isNull(Trim(apstrWkTime)) or isNull(Trim(apstrEndTime)) then
			afGetShiftTime = SQL_DATA_NONE
			exit function
		end if
	

		do 
			
'時間単位の編集
			redim preserve agvalTimeTbl(2,apintCnt * 7 + 1) 

			agvalTimeTbl(0,apintCnt) = apstrWkTime   '時間

'分析時間単位
'1時間単位
			if agvalTimeKbn = "0" then
				agvalTimeTbl(1,apintCnt) = left(apstrWkTime,2) & "時"
'30分単位
			else
				agvalTimeTbl(1,apintCnt) = left(apstrWkTime,2) & "時" & right(apstrWkTime,2) & "分"
			end if

			agvalTimeTbl(2,apintCnt) = 0			'必要人員の初期化

			apintCnt = apintCnt + 1					'カウントアップ
			
			
			'時間の繰り上げ
			'ＷＫ時間の作成
			if (agvalTimeKbn = "0") or (agvalTimeKbn = "1" and right(apstrWkTime,2) = "30") then
				if cint(left(apstrWkTime,2)) < 23 then
					apstrWkTime = right("0" & (left(apstrWkTime,2) + 1) & "00" ,4)
				else
					apstrWkTime = "0000"
				end if
			else
				apstrWkTime = left(apstrWkTime,2) & "30"
			end if

			'終了チェック
			if agvalTimeKbn = "0" then
				if left(apstrWkTime,2) = left(apstrEndTime,2) then
					agvalTimeCnt = apintCnt
					exit do
				end if
			else
				if apstrWkTime = apstrEndTime then
					agvalTimeCnt = apintCnt
					exit do
				end if
			end if

		loop
	end select
	
	afGetshiftTime = sResult
	
	
end function
%>

<%
Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
dim apintCnt
dim apstrRow
dim apintCol


'HTML作成
%>
<body onload="parent.fraCommand.agOnMode()">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr valign="top">
		<td NOWRAP align="center">			
		<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
			<table height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GE_TABLE_BORDERCOLOR %>" bordercolordark="<% = GE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GE_TABLE_BORDERCOLORLIGHT %>">
			<tr>
				<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">時　間</font></td>
				<td width="80px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">月</font></td>
				<td width="80px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">火</font></td>
				<td width="80px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">水</font></td>
				<td width="80px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">木</font></td>
				<td width="80px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">金</font></td>
				<td width="80px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">土</font></td>
				<td width="80px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">日</font></td>
			</tr>
				<%for apintCnt = 0 to agvalTimeCnt - 1 step 1%>
					<tr>
						<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_FIELD %>"><%=agvalTimeTbl(1,apintCnt)%>
							<!--時-->
							<input type="hidden" name="hidHour" value="<%=left(agvalTimeTbl(0,apintCnt),2)%>">
							<!--分-->
							<input type="hidden" name="hidMinute" value="<%=right(agvalTimeTbl(0,apintCnt),2)%>"></td>
						<td width="80px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>" align="right">
							<input type="text" name="txtNinzu" 
								maxlength="<%=apintMaxLength%>" style="width:50px;height:20px;text-align:right" 
								value="<%=formatnumber(agvalMakeTbl(2,apintCnt * 7 ),apintPoint,true,false,true)%>" 
								onfocus="this.focus();" 
								onblur="afFormatNinzu(<%=apintCnt * 7%>)">
						</td>
						<td width="80px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>" align="right">
							<input type="text" name="txtNinzu" 
								maxlength="<%=apintMaxLength%>" style="width:50px;height:20px;text-align:right" 
								value="<%=formatnumber(agvalMakeTbl(2,apintCnt * 7 + 1),apintPoint,true,false,true)%>" 
								onfocus="this.focus();" 
								onblur="afFormatNinzu(<%=apintCnt * 7 + 1%>)">
						</td>
						<td width="80px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>" align="right">
							<input type="text" name="txtNinzu" 
								maxlength="<%=apintMaxLength%>" style="width:50px;height:20px;text-align:right" 
								value="<%=formatnumber(agvalMakeTbl(2,apintCnt * 7 + 2),apintPoint,true,false,true)%>" 
								onfocus="this.focus();" 
								onblur="afFormatNinzu(<%=apintCnt * 7 + 2%>)">
						</td>
						<td width="80px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>" align="right">
							<input type="text" name="txtNinzu" 
								maxlength="<%=apintMaxLength%>" style="width:50px;height:20px;text-align:right" 
								value="<%=formatnumber(agvalMakeTbl(2,apintCnt * 7 + 3),apintPoint,true,false,true)%>" 
								onfocus="this.focus();" 
								onblur="afFormatNinzu(<%=apintCnt * 7 + 3%>)">
						</td>
						<td width="80px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>" align="right">
							<input type="text" name="txtNinzu" 
								maxlength="<%=apintMaxLength%>" 
								style="width:50px;height:20px;text-align:right" 
								value="<%=formatnumber(agvalMakeTbl(2,apintCnt * 7 + 4),apintPoint,true,false,true)%>" 
								onfocus="this.focus();" 
								onblur="afFormatNinzu(<%=apintCnt * 7 + 4%>)">
						</td>
						<td width="80px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>" align="right">
							<input type="text" name="txtNinzu" 
								maxlength="<%=apintMaxLength%>" style="width:50px;height:20px;text-align:right" 
								value="<%=formatnumber(agvalMakeTbl(2,apintCnt * 7 + 5),apintPoint,true,false,true)%>" 
								onfocus="this.focus();" 
								onblur="afFormatNinzu(<%=apintCnt * 7 + 5%>)">
						</td>
						<td width="80px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>" align="right">
							<input type="text" name="txtNinzu" 
								maxlength="<%=apintMaxLength%>" style="width:50px;height:20px;text-align:right" 
								value="<%=formatnumber(agvalMakeTbl(2,apintCnt * 7 + 6),apintPoint,true,false,true)%>" 
								onfocus="this.focus();" 
								onblur="afFormatNinzu(<%=apintCnt * 7 + 6%>)">
						</td>
					</tr>
				<%next%>
				<%if Request("hidPatern") <> "2" then  '2:確定人数以外の場合%>
					<tr>
						<!--平均売上金額-->
						<td width="100px" height="26px" align="center" bgcolor="<%=GE_TABLE_TITLE%>"><font color="white">平均売上金額</font></td>
						<%for apintCol = 0 to 6 step 1%>
						<td width="80px" height="26px" bgcolor="<%=GE_TABLE_FIELD %>" align="right">
							<input type="text" name="txtKingaku" 
								maxlength="8" style="width:75px;height:20px;text-align:right" 
								value="<%=formatnumber(agvalMakeTbl(4,apintCol),0,true,false,true)%>" 
								onfocus="this.focus();" 
								onblur="afFormatKingaku(<%=apintCol%>)">
						</td>
						<%next%>
					</tr>
				<%end if%>
			</table>
			<!--指定店舗CD-->
			<input type="hidden" name="hidTenpoCd" value="<%= Request("selTenpo")%>">
			<!--指定部署CD-->
			<input type="hidden" name="hidBusyoCd" value="<%= Request("selBusyo")%>">
			<!--曜日-->
			<input type="hidden" name="hidWeekDay" value="<%= Request("selWeek") %>">
			<!--分析時間単位-->
			<input type="hidden" name="hidTimeKbn" value="<%= agvalTimeKbn %>">
			<!--表示明細件数-->
			<input type="hidden" name="hidRecordCnt" value="<%= agvalTimeCnt %>">

			<!--表示レコード件数-->
			<input type="hidden" name="hidRecCnt" value="<%= apintCnt * 7%>">
			
			<!--登録パターン-->
			<input type="hidden" name="hidPatern" value="<%=Request("hidPatern")  %>">

			<!--処理モード-->
			<input type="hidden" name="hidPhase" value="3">
		</form>
		</td>
	</tr>
	</table>
</body>
</html>

<%
End sub
%>

<%
Sub asEditJAVA()
'************************************************************************
'*  関数名　　: asEditJAVA() 
'*  版数　　　: 001
'*  機能概要　: JAVA文作成
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************

%>
<script Language="JavaScript">
<!--
//必要人数ロストフォーカス時編集処理
function afFormatNinzu(xRow){
	//未入力時 デフォルト値(0.00)を表示
	if (frmMeisai.txtNinzu[xRow].value == ''){
		frmMeisai.txtNinzu[xRow].value = '<%=apstrZero%>';
		return true
	}

	//全角数値を半角数値に変換
	if (csFuncToHankaku(document.frmMeisai.txtNinzu[xRow])==false){
		return false;
	}

	//必要人数の編集
	cfFormatNumber(frmMeisai.txtNinzu[xRow],3,<%= apintPoint %>,1,false);

}

//必要人数チェック処理及び編集
function afChkNinzu(xRow){

	var strNinzu

	//未入力時 デフォルト値(0.00)を表示
	if (frmMeisai.txtNinzu[xRow].value == ''){
		frmMeisai.txtNinzu[xRow].value = '<%=apstrZero%>';
		return true
	}

	//全角数値を半角数値に変換
	if (csFuncToHankaku(document.frmMeisai.txtNinzu[xRow])==false){
		return false;
	}

	//数値チェック
	strNinzu = cfChgStrToNum(frmMeisai.txtNinzu[xRow].value);

	if (strNinzu == null){
		alert("正しい数値を入力して下さい");
		frmMeisai.txtNinzu[xRow].focus();
		return false;
	}

	frmMeisai.txtNinzu[xRow].value = strNinzu
	
	//桁数チェック		
	if (csFuncIsNumeric2(document.frmMeisai.txtNinzu[xRow],3,<%= apintPoint %>)==false){
		return false;
	}
	
	//マイナスチェック
	if (frmMeisai.txtNinzu[xRow].value<0){
		alert("０以上を入力して下さい");
		frmMeisai.txtNinzu[xRow].focus();
		return false;
	}
	
	
	//必要人数の編集
	cfFormatNumber(frmMeisai.txtNinzu[xRow],3,<%= apintPoint %>,1,false);

	return true
}

//平均売上金額ロストフォーカス時編集処理
function afFormatKingaku(xCol){
	//未入力時 デフォルト値(0)を表示
	if (frmMeisai.txtKingaku[xCol].value == ''){
		frmMeisai.txtKingaku[xCol].value = '0';
		return true
	}

	//全角数値を半角数値に変換
	if (csFuncToHankaku(document.frmMeisai.txtKingaku[xCol])==false){
		return false;
	}

	//平均売上金額の編集
	cfFormatNumber(frmMeisai.txtKingaku[xCol],8,0,1,false);
}

//平均売上金額チェック処理及び編集
function afChkKingaku(xCol){
	
	var strKingaku

	//未入力時 デフォルト値(0)を表示
	if (frmMeisai.txtKingaku[xCol].value == ''){
		frmMeisai.txtKingaku[xCol].value = '0';
		return true
	}

	//全角数値を半角数値に変換
	if (csFuncToHankaku(document.frmMeisai.txtKingaku[xCol])==false){
		return false;
	}

	//数値チェック
	strKingaku = cfChgStrToNum(frmMeisai.txtKingaku[xCol].value);

	if (strKingaku == null){
		alert("正しい数値を入力して下さい");
		frmMeisai.txtKingaku[xCol].focus();
		return false;
	}

	frmMeisai.txtKingaku[xCol].value = strKingaku
	
	//桁数チェック		
	if (csFuncIsNumeric2(document.frmMeisai.txtKingaku[xCol],8,0)==false){
		return false;
	}
	
	//マイナスチェック
	if (frmMeisai.txtKingaku[xCol].value<0){
		alert("０以上を入力して下さい");
		frmMeisai.txtKingaku[xCol].focus();
		return false;
	}
	
	
	//平均売上金額人数の編集
	cfFormatNumber(frmMeisai.txtKingaku[xCol],8,0,1,false);

	return true
}

function afChkAll(){
	var xIdx
	
	//必要人数チェック処理
	for (xIdx = 0; xIdx<=eval(frmMeisai.hidRecCnt.value) - 1; xIdx++){
		if (afChkNinzu(xIdx) == false){ 
			return false
		}
	}
	
	//平均売上金額チェック処理(2:確定人数以外の場合)
	if (frmMeisai.hidPatern.value != '2'){
		for (xIdx = 0; xIdx<=6; xIdx++){
			if (afChkKingaku(xIdx) == false){ 
				return false
			}
		}
	}

	if (confirm("更新してもよろしいですか？")) {
		frmMeisai.submit();		
	}

}


<% call csFuncIsBlank %>
<% call csFuncToHankaku %>
<% call csFuncIsNumeric2 %>

//-->
</script>
<%
End Sub
%>

<%
function afDataTouroku()
'************************************************************************
'*  関数名　　: afDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: true,false
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
	dim apintRecCont
	dim apintCnt
	dim apTime
	dim apAveUriGak
	dim apAveUriSu
	dim apAveUriGakHi
	dim apAveUriSuHi
	Dim xTempArray()
	Dim xTemp
	Dim apstrStartTime
	Dim apstrEndTime
	Dim apstrKbn
	Dim apintResultFlg
	Dim wkTblNm			'テーブル
	
	
	dim apintIdx		'添え字
	dim apintIdxRec		'添え字
	
	
	afDataTouroku = false
	

	if request("hidPatern") = "2" then
		wkTblNm = "E_曜日別時間別確定人員F"
	else
		wkTblNm = "E_曜日別時間別人員F"
	end if


	'--*---*---データ取得--*---*---
	apTime = split(Request("hidTime"),",")                   '時刻
	apAveUriGak = split(Request("txtAveUriGak")," ")         '平均売上金額
	apAveUriGakHi = split(Request("hidAveUriGakHi"),",")     '金額構成比
	apAveUriSu = split(Request("txtAveUriSu")," ")           '平均売上客数
	apAveUriSuHi = split(Request("hidAveUriSuHi"),",")       '客数構成比
	
	
	'--*---*---全件削除処理--*---*---
	'SQL文作成
	xStr = "SELECT 開始時間,終了時間 FROM M_ｼﾌﾄ基本 WHERE 企業CD = " & aglngKigyoCd
	apintResultFlg = cfMkArraySearchData(xStr,xTemp,xTempArray,true)		
	select case apintResultFlg
	case SQL_SUCCESS
		apstrStartTime = Replace(xTempArray(0,0),":","")
		apstrEndTime =  Replace(xTempArray(1,0),":","")
	case SQL_DATA_NONE
		call asDisplayMsg(4)
		exit function
	case SQL_NG
		call asDisplayMsg(99)
		exit function
	end select
	
	'データベース接続
	call cfConnectDatabase
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans		
	

	'対象データ全件削除

	xStr = "DELETE FROM " & wkTblNm & " "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " AND 店舗CD = " & cint(Request("hidTenpoCd"))
	xStr = xStr & " AND 部署CD = " & cint(Request("hidBusyoCd"))
'	xStr = xStr & " AND 曜日 = " & Request("hidWeekDay")

	objConn.EXECUTE xStr,apintRecCont
		
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans	
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		exit function
	end if
	
	
	'--*---*---全件登録処理--*---*---
'	for apintCnt = 0 to Request("hidvalTimeCnt") - 1 step 1

	'分析時間単位が１時間の時は４件登録
	'３０分の時は２件登録
	if request("hidTimeKbn") = "0" then
		apintIdx = 4
	else
		apintIdx = 2
	end if


'	for apintIdxRec = 1 to cint(request("hidRecordCnt")) step 1

	for apintIdxRec = 1 to cint(Request("hidRecCnt"))
		for apintCnt = 1 to apintIdx step 1

			xStr = "INSERT INTO " & wkTblNm & " ("

			xStr = xStr & "企業CD,"
			xStr = xStr & "店舗CD,"
			xStr = xStr & "部署CD,"
			xStr = xStr & "曜日,"
			xStr = xStr & "時間,"
			xStr = xStr & "分,"
			xStr = xStr & "必要人数,"
			if Request("hidPatern") <> "2" then  '2:確定人数以外の場合
				xStr = xStr & "平均売上金額,"
			end if
			xStr = xStr & "ﾕｰｻﾞID,"
			xStr = xStr & "更新日付"
			xStr = xStr & ") VALUES ("
			xStr = xStr & aglngKigyoCd & ","					'企業CD
			xStr = xStr & Request("hidTenpoCd") & ","			'店舗CD
			xStr = xStr & Request("hidBusyoCd") & ","			'部署CD

			xStr = xStr & (apintIdxRec  mod 7) + 1 & ","  ' Request("hidWeekDay") & ","			'曜日

			if apintIdxRec mod 7 = 0 then
				xStr = xStr & Request("hidHour")(apintIdxRec / 7 ) & ","
				xStr = xStr & cint(Request("hidMinute")(apintIdxRec / 7 )) + 15 * (apintcnt - 1) & ","
			else
				xStr = xStr & Request("hidHour")((apintIdxRec + (7 - apintIdxRec mod 7)) / 7 ) & ","
				xStr = xStr & cint(Request("hidMinute")((apintIdxRec + (7 - apintIdxRec mod 7)) / 7 )) + 15 * (apintcnt - 1) & ","
			end if

			xStr = xStr & request("txtNinzu")(apintIdxRec) & ","
			
			if Request("hidPatern") <> "2" then  '2:確定人数以外の場合					        '平均売上金額
				if apintIdxRec mod 7 = 0 then
					xStr = xStr & clng(request("txtKingaku")(apintIdxRec mod 7 + 7)) & ","
				else
					xStr = xStr & clng(request("txtKingaku")(apintIdxRec mod 7)) & ","
				end if
			end if
			
			xStr = xStr & "'" & Session("LogonID") & "',"
			xStr = xStr & "'" & cfSetDateTime() & "')"
			
			objConn.EXECUTE xStr,apintRecCont
			
			if err<>0 then
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans	
				'ﾒｯｾｰｼﾞ表示
				call asDisplayMsg(99)
				exit function
			end if
		next
	next
	
	'ｺﾐｯﾄ
	objConn.CommitTrans		
	
	'データベース接続解除
	call cfCloseDatabase
	
	afDataTouroku = true
	
end Function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 1.0.0 版数を001とする  by 高松
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 2
		apstrMsg = "更新が終了しました"
	case 3
		apstrMsg = "再計算が終了しました<br>変更がある場合は検索してデータを修正してください"
	case 4
		apstrMsg = "勤怠基本マスタが登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください"
	end select
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = GE_STYLESHEET %>">
	</head>
	<body onload="frmCommand.submit() ">
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidCommandPhase" value="0"></form>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>