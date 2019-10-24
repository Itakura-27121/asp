<%
Sub asDropbox_time(xSelect,xDefTime,xFlg)
'************************************************************************
'*  関数名　　      : asDropbox_time
'*  版数　　　      : 001
'*  機能概要　      : ドロップボックス作成(00:00～23:59)
'*  引数　　　      : xSelect:時間(=0)or分(=1)選択フラグ,xDefTime:デフォルト時刻,xFlg:選択有無
'*  戻り値　　      : 無し
'*  備考            :
'*  更新履歴        : 2007/11/29 Ver 7.11.29 新規作成  by Iiduka
'************************************************************************
Dim xIdx
Dim xIdx2

	select case xSelect
	case 0
		if (xFlg) then
%>				<OPTION value=""></OPTION><%
		end if
		for xIdx=0 to 23
			if len(xIdx) = 1 then
				xIdx2 = "0" & xIdx
			else
				xIdx2 = xIdx
			end if
			if cstr(xIdx2) = left(xDefTime,2) then%>
				<OPTION SELECTED value="<%=xIdx2%>"><%=xIdx2%></OPTION>
			<%else%>
				<OPTION value="<%=xIdx2%>"><%=xIdx2%></OPTION>
			<%end if
		next
	case 1
		if (xFlg) then
%>				<OPTION value=""></OPTION><%
		end if
		for xIdx=0 to 45 step 15
			if len(xIdx) = 1 then
				xIdx2 = "0" & xIdx
			else
				xIdx2 = xIdx
			end if
			if cstr(xIdx2) = right(xDefTime,2) then%>
				<OPTION SELECTED value="<%=xIdx2%>"><%=xIdx2%></OPTION>
			<%else%>
				<OPTION value="<%=xIdx2%>"><%=xIdx2%></OPTION>
			<%end if
		next
	end select
End sub
%>