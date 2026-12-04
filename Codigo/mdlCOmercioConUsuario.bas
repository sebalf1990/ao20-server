Attribute VB_Name = "mdlCOmercioConUsuario"
' Argentum 20 Game Server
'
'    Copyright (C) 2023-2026 Noland Studios LTD
'
'    This program is free software: you can redistribute it and/or modify
'    it under the terms of the GNU Affero General Public License as published by
'    the Free Software Foundation, either version 3 of the License, or
'    (at your option) any later version.
'
'    This program is distributed in the hope that it will be useful,
'    but WITHOUT ANY WARRANTY; without even the implied warranty of
'    MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'    GNU Affero General Public License for more details.
'
'    You should have received a copy of the GNU Affero General Public License
'    along with this program.  If not, see <https://www.gnu.org/licenses/>.
'
'    This program was based on Argentum Online 0.11.6
'    Copyright (C) 2002 Márquez Pablo Ignacio
'
'    Argentum Online is based on Baronsoft's VB6 Online RPG
'    You can contact the original creator of ORE at aaron@baronsoft.com
'    for more information about ORE please visit http://www.baronsoft.com/
'
'
'
Option Explicit



'origen: origen de la transaccion, originador del comando
'destino: receptor de la transaccion
Public Function IniciarComercioConUsuario(ByVal Origen As Integer, ByVal Destino As Integer) As Boolean
    On Error GoTo ErrHandler
    ' Plan 27.001 (05.002 wave 7): secure trade has TWO doors. HandleCommerceStart validates the
    ' request, but the acceptance (HandleResponderPregunta Case 4) enters here without revalidating
    ' anything: one could ask in town, leave the question unanswered, enter the event or duel and
    ' accept there. This is the choke point of both paths, so the gate lives here.
    If CustomScenarios.IsUserInMatch(Origen) Or CustomScenarios.IsUserInMatch(Destino) Then
        Call FinComerciarUsu(Origen, True)
        Call FinComerciarUsu(Destino, True)
        IniciarComercioConUsuario = False
        Exit Function
    End If
    'Si ambos pusieron /comerciar entonces
    If UserList(Origen).ComUsu.DestUsu.ArrayIndex = Destino And UserList(Destino).ComUsu.DestUsu.ArrayIndex = Origen Then
        If UserList(Origen).pos.Map <> UserList(Destino).pos.Map Then
            Call WriteLocaleMsg(Origen, MSG_NO_COMERCIO_CANCEL_PORQUE_ESTN_MISMO_MAPA, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja) 'Msg2108= El comercio se cancel porque ya no estn en el mismo mapa.
            Call WriteLocaleMsg(Destino, MSG_NO_COMERCIO_CANCEL_PORQUE_ESTN_MISMO_MAPA, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja) 'Msg2108= El comercio se cancel porque ya no estn en el mismo mapa.
            Call FinComerciarUsu(Origen, True)
            Call FinComerciarUsu(Destino, True)
            IniciarComercioConUsuario = False
            Exit Function
        End If
        'Actualiza el inventario del usuario
        Call UpdateUserInv(True, Origen, 0)
        'Decirle al origen que abra la ventanita.
        Call WriteUserCommerceInit(Origen)
        UserList(Origen).flags.Comerciando = True
        'Actualiza el inventario del usuario
        Call UpdateUserInv(True, Destino, 0)
        'Decirle al origen que abra la ventanita.
        Call WriteUserCommerceInit(Destino)
        UserList(Destino).flags.Comerciando = True
        'Limpio los arrays antes de iniciar el comercio seguro.
        Erase UserList(Origen).ComUsu.itemsAenviar
        Erase UserList(Destino).ComUsu.itemsAenviar
        UserList(Destino).ComUsu.Oro = 0
        UserList(Origen).ComUsu.Oro = 0
        'Call EnviarObjetoTransaccion(Origen)
    Else
        'Es el primero que comercia ?
        'Call WriteConsoleMsg(Destino, UserList(Origen).Name & " desea comerciar. Si deseas aceptar, Escribe /COMERCIAR.", e_FontTypeNames.FONTTYPE_TALK)
        Call SetUserRef(UserList(Destino).flags.TargetUser, Origen)
        UserList(Destino).flags.pregunta = 4
        Call WritePreguntaBox(Destino, MSG_DESEA_COMERCIAR_CONTIGO_ACEPTAS, UserList(Origen).name) 'Msg1594= ¬1 desea comerciar contigo. ¿Aceptás?
    End If
    IniciarComercioConUsuario = True
    Exit Function
ErrHandler:
    Call LogError("Error en IniciarComercioConUsuario: " & Err.Description)
End Function

Public Sub EnviarObjetoTransaccion(ByVal AQuien As Integer, ByVal UserIndex As Integer, ByRef ObjAEnviar As t_Obj)
    On Error GoTo EnviarObjetoTransaccion_Err
    Dim FirstEmptyPos     As Byte
    Dim FoundPos          As Byte
    Dim nada              As Boolean
    Dim cantidadTotalItem As Long
    Dim restante          As Long
    Dim i                 As Long
    Dim j                 As Long
    'Me fijo si recibe oro
    If ObjAEnviar.ObjIndex = 0 Then
        'Si es oro simplemente me fijo si ya habia agregado antes y se lo sumo
        If UserList(UserIndex).ComUsu.Oro + ObjAEnviar.amount <= UserList(UserIndex).Stats.GLD Then
            UserList(UserIndex).ComUsu.Oro = UserList(UserIndex).ComUsu.Oro + ObjAEnviar.amount
        Else
            ' Msg1936=No tienes esa cantidad disponible para agregar.
            Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_ESA_CANTIDAD_DISPONIBLE_AGREGAR, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja, vbNullString)
            Exit Sub
        End If
    Else
        'me fijo si tiene esas cantidades para que no duplique items
        For j = 1 To UBound(UserList(UserIndex).ComUsu.itemsAenviar)
            If UserList(UserIndex).ComUsu.itemsAenviar(j).ObjIndex = ObjAEnviar.ObjIndex And UserList(UserIndex).ComUsu.itemsAenviar(j).elementalTags = ObjAEnviar.elementalTags Then
                cantidadTotalItem = cantidadTotalItem + UserList(UserIndex).ComUsu.itemsAenviar(j).amount
            End If
        Next j
        cantidadTotalItem = cantidadTotalItem + ObjAEnviar.amount
        If Not TieneObjetos(ObjAEnviar.ObjIndex, cantidadTotalItem, UserIndex, ObjAEnviar.ElementalTags) Then
            ' Msg1997=No tienes esa cantidad disponible para agregar.
            Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_ESA_CANTIDAD_DISPONIBLE_AGREGAR_1997, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja, vbNullString)
            Exit Sub
        End If
        'Busco si el item ya esta en la oferta con lugar y de paso guardo la primer posicion vacia
        For i = 1 To UBound(UserList(UserIndex).ComUsu.itemsAenviar)
            If UserList(UserIndex).ComUsu.itemsAenviar(i).ObjIndex = ObjAEnviar.ObjIndex And UserList(UserIndex).ComUsu.itemsAenviar(i).ElementalTags = ObjAEnviar.ElementalTags _
                    And UserList(UserIndex).ComUsu.itemsAenviar(i).Amount <= GetMaxInvOBJ() Then
                If UserList(UserIndex).ComUsu.itemsAenviar(i).amount + ObjAEnviar.amount <= GetMaxInvOBJ() Then
                    UserList(UserIndex).ComUsu.itemsAenviar(i).amount = UserList(UserIndex).ComUsu.itemsAenviar(i).amount + ObjAEnviar.amount
                    nada = True
                    Exit For
                Else
                    FoundPos = i
                End If
            ElseIf UserList(UserIndex).ComUsu.itemsAenviar(i).ObjIndex = 0 And FirstEmptyPos = 0 Then
                FirstEmptyPos = i
            End If
        Next i
        'Si ya se sumo a un slot existente no hay nada mas que hacer
        If Not nada Then
            With UserList(UserIndex).ComUsu
                If FoundPos > 0 And FirstEmptyPos > 0 Then
                    'Parto el stack: un slot queda lleno y el resto va al slot vacio
                    restante = .itemsAenviar(FoundPos).Amount + ObjAEnviar.Amount - GetMaxInvOBJ()
                    If FoundPos > FirstEmptyPos Then
                        .itemsAenviar(FoundPos).Amount = restante
                        .itemsAenviar(FirstEmptyPos).Amount = GetMaxInvOBJ()
                    Else
                        .itemsAenviar(FoundPos).Amount = GetMaxInvOBJ()
                        .itemsAenviar(FirstEmptyPos).Amount = restante
                    End If
                    .itemsAenviar(FirstEmptyPos).ObjIndex = ObjAEnviar.ObjIndex
                    .itemsAenviar(FirstEmptyPos).elementalTags = ObjAEnviar.elementalTags
                ElseIf FoundPos = 0 And FirstEmptyPos <> 0 Then
                    .itemsAenviar(FirstEmptyPos).ObjIndex = ObjAEnviar.ObjIndex
                    .itemsAenviar(FirstEmptyPos).Amount = ObjAEnviar.Amount
                    .itemsAenviar(FirstEmptyPos).elementalTags = ObjAEnviar.elementalTags
                Else
                    ' Msg1998=No tienes suficiente lugar para agregar esa cantidad o item.
                    Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_SUFICIENTE_LUGAR_AGREGAR_ESA_CANTIDAD, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja, vbNullString)
                    Exit Sub
                End If
            End With
        End If
    End If
    'Le envio la data al cliente para agregar en la lista.
    Call WriteChangeUserTradeSlot(AQuien, UserList(UserIndex).ComUsu.itemsAenviar, UserList(UserIndex).ComUsu.Oro, False)
    Call WriteChangeUserTradeSlot(UserIndex, UserList(UserIndex).ComUsu.itemsAenviar, UserList(UserIndex).ComUsu.Oro, True)
    Exit Sub
EnviarObjetoTransaccion_Err:
    Call TraceError(Err.Number, Err.Description, "mdlCOmercioConUsuario.EnviarObjetoTransaccion", Erl)
End Sub

Private Function HasOfferedItems(ByVal UserIndex As Integer) As Boolean
    On Error GoTo HasOfferedItems_Err
    Dim offerSlot     As Long
    Dim compareSlot   As Long
    Dim inventorySlot As Long
    Dim offeredAmount As Long
    Dim ownedAmount   As Long
    With UserList(UserIndex)
        For offerSlot = 1 To UBound(.ComUsu.itemsAenviar)
            If .ComUsu.itemsAenviar(offerSlot).ObjIndex > 0 Then
                offeredAmount = 0
                For compareSlot = 1 To UBound(.ComUsu.itemsAenviar)
                    If .ComUsu.itemsAenviar(compareSlot).ObjIndex = .ComUsu.itemsAenviar(offerSlot).ObjIndex And .ComUsu.itemsAenviar(compareSlot).elementalTags = .ComUsu.itemsAenviar(offerSlot).elementalTags Then
                        offeredAmount = offeredAmount + .ComUsu.itemsAenviar(compareSlot).Amount
                    End If
                Next compareSlot
                ownedAmount = 0
                For inventorySlot = 1 To .CurrentInventorySlots
                    If .invent.Object(inventorySlot).ObjIndex = .ComUsu.itemsAenviar(offerSlot).ObjIndex And .invent.Object(inventorySlot).elementalTags = .ComUsu.itemsAenviar(offerSlot).elementalTags Then
                        ownedAmount = ownedAmount + .invent.Object(inventorySlot).Amount
                    End If
                Next inventorySlot
                If offeredAmount > ownedAmount Then Exit Function
            End If
        Next offerSlot
    End With
    HasOfferedItems = True
    Exit Function
HasOfferedItems_Err:
    Call TraceError(Err.Number, Err.Description, "mdlCOmercioConUsuario.HasOfferedItems", Erl)
End Function

Public Sub FinComerciarUsu(ByVal UserIndex As Integer, Optional ByVal Invalido As Boolean = False)
    On Error GoTo FinComerciarUsu_Err
    If UserIndex = 0 Then Exit Sub
    With UserList(UserIndex)
        If IsValidUserRef(.ComUsu.DestUsu) And Not Invalido Then
            Call WriteUserCommerceEnd(UserIndex)
        End If
        .ComUsu.Acepto = False
        .ComUsu.cant = 0
        Call SetUserRef(.ComUsu.DestUsu, 0)
        .ComUsu.Objeto = 0
        .ComUsu.DestNick = vbNullString
        .flags.Comerciando = False
        .flags.UsingBank = False
    End With
    Exit Sub
FinComerciarUsu_Err:
    Call TraceError(Err.Number, Err.Description, "mdlCOmercioConUsuario.FinComerciarUsu", Erl)
End Sub

Public Sub AceptarComercioUsu(ByVal UserIndex As Integer)
    On Error GoTo AceptarComercioUsu_Err
    Dim objOfrecido    As t_Obj
    Dim OtroUserIndex  As Integer
    Dim TerminarAhora  As Boolean
    Dim finalGold      As Long
    Dim otherFinalGold As Long
    Dim i              As Long
    TerminarAhora = UserList(UserIndex).ComUsu.DestUsu.ArrayIndex <= 0 Or UserList(UserIndex).ComUsu.DestUsu.ArrayIndex > MaxUsers
    OtroUserIndex = UserList(UserIndex).ComUsu.DestUsu.ArrayIndex
    If Not TerminarAhora Then
        TerminarAhora = Not UserList(OtroUserIndex).flags.UserLogged Or Not UserList(UserIndex).flags.UserLogged
    End If
    If Not TerminarAhora Then
        TerminarAhora = UserList(OtroUserIndex).ComUsu.DestUsu.ArrayIndex <> UserIndex
    End If
    If TerminarAhora Then
        Call FinComerciarUsu(UserIndex)
        'Solo cierro al otro si su comercio era conmigo (no romper un comercio ajeno)
        If OtroUserIndex > 0 And OtroUserIndex <= MaxUsers Then
            If UserList(OtroUserIndex).ComUsu.DestUsu.ArrayIndex = UserIndex Then
                Call FinComerciarUsu(OtroUserIndex)
            End If
        End If
        Exit Sub
    End If
    If UserList(UserIndex).flags.Muerto = 1 Or UserList(OtroUserIndex).flags.Muerto = 1 Then
        'Msg1166= No podes comerciar con los muertos
        Call WriteLocaleMsg(UserIndex, MSG_PODES_COMERCIAR_MUERTOS, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_SUBASTA)
        Call WriteLocaleMsg(OtroUserIndex, MSG_PODES_COMERCIAR_MUERTOS, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_SUBASTA)
        GoTo FinalizarComercio
    End If
    UserList(UserIndex).ComUsu.Acepto = True
    If UserList(OtroUserIndex).ComUsu.Acepto = False Then
        'Msg1596= El otro usuario aun no ha aceptado tu oferta.
        Call WriteLocaleMsg(UserIndex, MSG_NO_OTRO_USUARIO_AUN_HA_ACEPTADO_OFERTA, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
        Exit Sub
    End If
    If UserList(UserIndex).ComUsu.Oro > UserList(UserIndex).Stats.GLD Then
        'Msg1597= No tienes esa cantidad.
        Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_ESA_CANTIDAD_1597, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
        GoTo FinalizarComercio
    End If
    If UserList(OtroUserIndex).ComUsu.Oro > UserList(OtroUserIndex).Stats.GLD Then
        'Msg1999= No tienes esa cantidad.
        Call WriteLocaleMsg(OtroUserIndex, MSG_NO_TIENES_ESA_CANTIDAD, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja, vbNullString)
        GoTo FinalizarComercio
    End If
    'Verificamos JUSTO ANTES del intercambio que tengan todo lo ofrecido (sumando stacks partidos)
    If Not HasOfferedItems(OtroUserIndex) Then
        'Msg1598= No tienes esa cantidad disponible para ofrecer.
        Call WriteLocaleMsg(OtroUserIndex, MSG_NO_TIENES_ESA_CANTIDAD_DISPONIBLE_OFRECER, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
        'Msg1599= El otro usuario no tiene esa cantidad disponible para ofrecer.
        Call WriteLocaleMsg(UserIndex, MSG_NO_OTRO_USUARIO_TIENE_ESA_CANTIDAD_DISPONIBLE_OFRECER, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
        GoTo FinalizarComercio
    End If
    If Not HasOfferedItems(UserIndex) Then
        Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_ESA_CANTIDAD_DISPONIBLE_OFRECER, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
        Call WriteLocaleMsg(OtroUserIndex, MSG_NO_OTRO_USUARIO_TIENE_ESA_CANTIDAD_DISPONIBLE_OFRECER, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
        GoTo FinalizarComercio
    End If
    'Ninguno puede terminar con mas oro que el maximo
    finalGold = UserList(UserIndex).Stats.GLD - UserList(UserIndex).ComUsu.Oro + UserList(OtroUserIndex).ComUsu.Oro
    otherFinalGold = UserList(OtroUserIndex).Stats.GLD - UserList(OtroUserIndex).ComUsu.Oro + UserList(UserIndex).ComUsu.Oro
    If finalGold > MAXORO Or otherFinalGold > MAXORO Then
        'Msg1998= No tienes suficiente lugar para agregar esa cantidad o item.
        Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_SUFICIENTE_LUGAR_AGREGAR_ESA_CANTIDAD, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja, vbNullString)
        Call WriteLocaleMsg(OtroUserIndex, MSG_NO_TIENES_SUFICIENTE_LUGAR_AGREGAR_ESA_CANTIDAD, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja, vbNullString)
        GoTo FinalizarComercio
    End If
    Call VigiaFuenteCon(UserIndex, "comercio_usuario", VigiaContraparte("con", OtroUserIndex))  ' E2 vigia (modVigia)
    Call VigiaFuenteCon(OtroUserIndex, "comercio_usuario", VigiaContraparte("con", UserIndex))  ' E2 vigia (modVigia)
    If UserList(UserIndex).ComUsu.Oro > 0 Or UserList(OtroUserIndex).ComUsu.Oro > 0 Then
        UserList(UserIndex).Stats.GLD = finalGold
        UserList(OtroUserIndex).Stats.GLD = otherFinalGold
        Call WriteUpdateUserStats(UserIndex)
        Call WriteUpdateUserStats(OtroUserIndex)
    End If
    'Primero se quita al que da y solo si se pudo quitar se entrega (evita duplicacion)
    For i = 1 To UBound(UserList(OtroUserIndex).ComUsu.itemsAenviar)
        objOfrecido = UserList(OtroUserIndex).ComUsu.itemsAenviar(i)
        If objOfrecido.ObjIndex > 0 Then
            If QuitarObjetos(objOfrecido.ObjIndex, objOfrecido.amount, OtroUserIndex, objOfrecido.elementalTags, "trade") Then
                If Not MeterItemEnInventario(UserIndex, objOfrecido) Then
                    Call TirarItemAlPiso(UserList(UserIndex).pos, objOfrecido)
                End If
                Call LogSafeCommerceTransfer(GetUserRealName(OtroUserIndex), GetUserRealName(UserIndex), objOfrecido.ObjIndex, objOfrecido.amount, objOfrecido.elementalTags)
            End If
        End If
    Next i
    For i = 1 To UBound(UserList(UserIndex).ComUsu.itemsAenviar)
        objOfrecido = UserList(UserIndex).ComUsu.itemsAenviar(i)
        If objOfrecido.ObjIndex > 0 Then
            If QuitarObjetos(objOfrecido.ObjIndex, objOfrecido.amount, UserIndex, objOfrecido.elementalTags, "trade") Then
                If Not MeterItemEnInventario(OtroUserIndex, objOfrecido) Then
                    Call TirarItemAlPiso(UserList(OtroUserIndex).pos, objOfrecido)
                End If
                Call LogSafeCommerceTransfer(GetUserRealName(UserIndex), GetUserRealName(OtroUserIndex), objOfrecido.ObjIndex, objOfrecido.amount, objOfrecido.elementalTags)
            End If
        End If
    Next i
    Call UpdateUserInv(True, UserIndex, 0)
    Call UpdateUserInv(True, OtroUserIndex, 0)
    'Msg2290=Comercio finalizado con exito.
    Call WriteLocaleMsg(UserIndex, MSG_COMERCIO_FINALIZADO_EXITO, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_SUBASTA)
    Call WriteLocaleMsg(OtroUserIndex, MSG_COMERCIO_FINALIZADO_EXITO, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_SUBASTA)
FinalizarComercio:
    Call FinComerciarUsu(UserIndex)
    Call FinComerciarUsu(OtroUserIndex)
    Exit Sub
AceptarComercioUsu_Err:
    Call TraceError(Err.Number, Err.Description, "mdlCOmercioConUsuario.AceptarComercioUsu", Erl)
End Sub
