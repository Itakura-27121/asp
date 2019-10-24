<!-- tankatime.asp -->
<%
function afGetTankaJikan(pKigyo,pTenpo,pDate,pSyukuKbn,rTankaTime())
'************************************************************************
'*  関数名　　: afGetTankaJikan()
'*  版数　　　: 001
'*  機能概要　: 特定日付の単価設定を返す
'*  引数　　　: pKigyo:企業CD, pTenpo:店舗CD, pDate:日付
'*  戻り値　　: rTankaTime(配列):時間設定
'*  備考　　　:
'*  更新履歴　: 2007/02/13 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2011/05/17 Rev 11.5.17 M_単価時間設定が無い場合はM_勤怠基本から取得するように修正 by 神田
'************************************************************************
Dim xSql			'SQL
Dim xCnt			'Temp
Dim xSettei()		'単価時間設定参照組織
Dim xTankaTime()	'単価時間設定格納(全適用区分)
Dim xIdx			'INDEX
Dim xCol			'INDEX

	afGetTankaJikan=SQL_NG
	
	'SELECT(企業設定)
	xSql = "SELECT TOP 1 2 設定区分,企業CD,業態CD,店舗CD FROM M_単価時間設定"
	xSql = xSql & " WHERE 企業CD=" & pKigyo & " AND 業態CD=0 AND 店舗CD=0"
	xSql = xSql & " GROUP BY 企業CD,業態CD,店舗CD"
	'UNION(業態設定)
	xSql = xSql & " UNION SELECT TOP 1 1 設定区分,企業CD,業態CD,店舗CD FROM M_単価時間設定"
	xSql = xSql & " WHERE 企業CD=" & pKigyo & " AND 業態CD IN (SELECT 業態CD FROM M_店舗 WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo & ") AND 店舗CD=0"
	xSql = xSql & " GROUP BY 企業CD,業態CD,店舗CD"
	'UNION(店舗設定)
	xSql = xSql & " UNION SELECT TOP 1 0 設定区分,企業CD,業態CD,店舗CD FROM M_単価時間設定"
	xSql = xSql & " WHERE 企業CD=" & pKigyo & " AND 店舗CD=" & pTenpo
	xSql = xSql & " GROUP BY 企業CD,業態CD,店舗CD"
	'ORDER BY 
	xSql = xSql & " ORDER BY 1"
	
	'単価時間設定のﾃﾞｰﾀﾁｪｯｸ(2:企業設定のみ,1:業態設定有,0:店舗設定有)
	select case cfMkArraySearchData(xSql,xCnt,xSettei,false)
	case SQL_SUCCESS
		'単価時間設定取得(SELECT)
		xSql = " SELECT"
		xSql = xSql & " 単価1開始時間"
		xSql = xSql & ",単価2開始時間"
		xSql = xSql & ",単価3開始時間"
		xSql = xSql & ",単価4開始時間"
		xSql = xSql & ",深夜区分1"
		xSql = xSql & ",深夜区分2"
		xSql = xSql & ",深夜区分3"
		xSql = xSql & ",深夜区分4"
		xSql = xSql & ",基本単価UP設定"
		xSql = xSql & ",単価1UP設定"
		xSql = xSql & ",単価2UP設定"
		xSql = xSql & ",単価3UP設定"
		xSql = xSql & ",単価4UP設定"
		xSql = xSql & ",残業UP設定"
		xSql = xSql & ",基本単価UP設定区分"
		xSql = xSql & ",単価1UP設定区分"
		xSql = xSql & ",単価2UP設定区分"
		xSql = xSql & ",単価3UP設定区分"
		xSql = xSql & ",単価4UP設定区分"
		xSql = xSql & ",残業UP設定区分"
		xSql = xSql & ",特殊日付FROM"
		xSql = xSql & ",特殊日付TO"
		xSql = xSql & ",特定単価UP区分"
		xSql = xSql & ",適用区分"
		'FROM
		xSql = xSql & " FROM M_単価時間設定"
		'WHERE
		xSql = xSql & " WHERE 企業CD=" & xSettei(1,0)
		xSql = xSql &   " AND 業態CD=" & xSettei(2,0)
		xSql = xSql &   " AND 店舗CD=" & xSettei(3,0)
		'ORDER
		xSql = xSql & " ORDER BY 適用区分 DESC"
	case SQL_NG
		exit function
	case SQL_DATA_NONE
		'ﾃﾞｰﾀ無時はM_勤怠基本より取得(SELECT)
		xSql = " SELECT"
		xSql = xSql & " 単価1開始時間"
		xSql = xSql & ",単価2開始時間"
		xSql = xSql & ",単価3開始時間"
		xSql = xSql & ",単価4開始時間"
		xSql = xSql & ",深夜区分1"
		xSql = xSql & ",深夜区分2"
		xSql = xSql & ",深夜区分3"
		xSql = xSql & ",深夜区分4"
		xSql = xSql & ",0 基本単価UP設定"
		xSql = xSql & ",0 単価1UP設定"
		xSql = xSql & ",0 単価2UP設定"
		xSql = xSql & ",0 単価3UP設定"
		xSql = xSql & ",0 単価4UP設定"
		xSql = xSql & ",0 残業UP設定"
		xSql = xSql & ",0 基本単価UP設定区分"
		xSql = xSql & ",0 単価1UP設定区分"
		xSql = xSql & ",0 単価2UP設定区分"
		xSql = xSql & ",0 単価3UP設定区分"
		xSql = xSql & ",0 単価4UP設定区分"
		xSql = xSql & ",0 残業UP設定区分"
		xSql = xSql & ",'' 特殊日付FROM"
		xSql = xSql & ",'' 特殊日付TO"
		xSql = xSql & ",0 特定単価UP区分"
		xSql = xSql & ",0 適用区分"
		'FROM
		xSql = xSql & " FROM M_勤怠基本"
		'WHERE
		xSql = xSql & " WHERE 企業CD=" & pKigyo
	end select		

	select case cfMkArraySearchData(xSql,xCnt,xTankaTime,false)
	case SQL_SUCCESS
		for xIdx=0 to xCnt-1
			select case cint(xTankaTime(23,xIdx))	'適用区分ﾁｪｯｸ
			case 3,4,5 	'SP1～SP3
				if xTankaTime(20,xIdx)<=xTankaTime(21,xIdx) then
				'FROM<TO
					if xTankaTime(20,xIdx)<=RIGHT(pDate,5) and xTankaTime(21,xIdx)>=RIGHT(pDate,5) then exit for	'SP対象期間
				else
				'FROM>TO
					if xTankaTime(20,xIdx)<=RIGHT(pDate,5) then exit for	'SP対象期間
					if xTankaTime(21,xIdx)>=RIGHT(pDate,5) then exit for	'SP対象期間
				end if
			case 2
				If IsNull(pSyukuKbn) Then
					pSyukuKbn = ""
				End If
				'祝日ﾁｪｯｸ
				select case pSyukuKbn
				case "1"
					if Weekday(pDate)<>1 then
						if cfChkHoriDay(pDate)=1 then exit for	'祝日
					else
						exit for	'日曜日
					end if
				case ""
				'祝日ではない
					if Weekday(pDate)=1 then
						exit for	'日曜日
					end if
				case else
				'祝日
					exit for
				end select
			case 1
				'土曜日ﾁｪｯｸ
				if Weekday(pDate)=7 then exit for	'土曜日
			case else
				exit for
			end select
		next
		xCnt=cfArrayCount(rTankaTime,2)
		redim preserve rTankaTime(25,xCnt)
		for xCol=0 to 23
			rTankaTime(xCol,xCnt)=xTankaTime(xCol,xIdx)
		next
		rTankaTime(24,xCnt)=pTenpo
		rTankaTime(25,xCnt)=pDate
	case SQL_NG
		exit function
	case SQL_DATA_NONE
		afGetTankaJikan=SQL_DATA_NONE
		exit function
	end select

	
	afGetTankaJikan =SQL_SUCCESS

end function
%>
