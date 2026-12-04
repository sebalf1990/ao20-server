Attribute VB_Name = "modBanco"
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

Public Const BANK_OPEN_MAX_DISTANCE      As Long = 6
Public Const BANK_OPERATION_MAX_DISTANCE As Long = 10
Public Const MAX_LONG_VALUE              As Long = 2147483647

Sub IniciarDeposito(ByVal UserIndex As Integer)
    On Error GoTo ErrHandler
    If UserList(UserIndex).flags.Comerciando Then
        Exit Sub
    End If
    UserList(UserIndex).flags.Comerciando = True
    UserList(UserIndex).flags.UsingBank = True
    Call MoveLockedItemsToBank(UserIndex)
    Call UpdateBanUserInv(True, UserIndex, 0, "IniciarDeposito")
    Call WriteBankInit(UserIndex)
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "modBanco.IniciarDeposito", Erl)
End Sub

' Plan 2026-12-01-evento-navidad: si la cuenta bajo de nivel, los objetos de los espacios que ya no tiene no se ven ni
' se pueden usar. Al abrir la boveda pasan ahi. Es el mismo cambio que un deposito comun: solo memoria, y lo guarda el
' guardado normal. NO hacerlo al cargar el personaje ni escribir la base aparte: los guardados de la sesion anterior
' pueden seguir en vuelo, y una base adelantada al snapshot duplica el objeto si se lo retira antes de guardar.
' A diferencia del deposito manual, acepta objetos newbie (si no, quedarian bloqueados).
Private Sub MoveLockedItemsToBank(ByVal UserIndex As Integer)
    On Error GoTo MoveLockedItemsToBank_Err
    Dim invSlot      As Integer
    Dim bankSlot     As Integer
    Dim movedCount   As Integer
    Dim blockedCount As Integer
    Dim newAmount    As Integer
    Dim emptyItem    As t_UserOBJ
    Dim movedItem    As t_UserOBJ
    Dim auditText    As String

    If Not IsFeatureEnabled("locked_items_to_bank") Then Exit Sub
    With UserList(UserIndex)
        If .CurrentInventorySlots < MAX_USERINVENTORY_SLOTS Then Exit Sub
        For invSlot = .CurrentInventorySlots + 1 To MAX_INVENTORY_SLOTS
            If IsMovableLockedItem(UserIndex, invSlot) Then
                bankSlot = FindBankSlotForItem(UserIndex, .invent.Object(invSlot))
                If bankSlot = 0 Then
                    blockedCount = blockedCount + 1
                Else
                    ' Todas las cuentas van ANTES de tocar los objetos: un error en el medio no puede duplicar ni perder.
                    ' NroItems no se usa ni se ajusta aca: se desfasa con los depositos a una pila elegida y podria desbordar.
                    movedItem = .invent.Object(invSlot)
                    newAmount = CInt(CLng(.BancoInvent.Object(bankSlot).amount) + CLng(movedItem.amount))
                    If .BancoInvent.Object(bankSlot).ObjIndex = 0 Then
                        .BancoInvent.Object(bankSlot) = movedItem
                    Else
                        .BancoInvent.Object(bankSlot).amount = newAmount
                    End If
                    .invent.Object(invSlot) = emptyItem
                    movedCount = movedCount + 1
                    auditText = auditText & " " & invSlot & ":" & movedItem.ObjIndex & "x" & movedItem.amount & ">" & bankSlot
                End If
            End If
        Next invSlot

        ' Texto literal con el id dinamico: funciona con el cliente publicado (mismo caso que DeleteCancelNotice).
        If movedCount > 0 Then
            Call RecountItems(UserIndex)
            .flags.ModificoInventario = True
            .flags.ModificoInventarioBanco = True
            Call LogAudit("ESPACIOS_A_BOVEDA", "char_id=" & .Id & " account_id=" & .AccountID & " movidos_en_memoria=" & movedCount & _
                          " sin_lugar=" & blockedCount & " detalle(espacio:objeto x cantidad > boveda):" & auditText)
            Call WriteLocaleMsg(UserIndex, MSG_DYNAMIC_MESSAGE_BOX, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFOBOLD, _
                                "Pasamos a tu bóveda los objetos que estaban en espacios cerrados (" & movedCount & ").")
        End If
        If blockedCount > 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_DYNAMIC_MESSAGE_BOX, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFOBOLD, _
                                "Tu bóveda no tiene lugar para todo: quedan objetos en espacios cerrados (" & blockedCount & "). No se perdieron. Hacé lugar y volvé a abrirla.")
        End If
    End With
    Exit Sub
MoveLockedItemsToBank_Err:
    Call TraceError(Err.Number, Err.Description, "modBanco.MoveLockedItemsToBank char_id=" & UserList(UserIndex).Id & _
                    " movidos_en_memoria=" & movedCount & auditText, Erl)
End Sub

' Al entrar: avisa si hay objetos en espacios cerrados. No mueve nada.
Public Sub NotifyLockedItems(ByVal UserIndex As Integer)
    On Error GoTo NotifyLockedItems_Err
    Dim invSlot     As Integer
    Dim lockedCount As Integer
    If Not IsFeatureEnabled("locked_items_to_bank") Then Exit Sub
    For invSlot = UserList(UserIndex).CurrentInventorySlots + 1 To MAX_INVENTORY_SLOTS
        If IsMovableLockedItem(UserIndex, invSlot) Then lockedCount = lockedCount + 1
    Next invSlot
    If lockedCount > 0 Then
        Call WriteLocaleMsg(UserIndex, MSG_DYNAMIC_MESSAGE_BOX, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFOBOLD, _
                            "Tenés objetos en espacios cerrados del inventario (" & lockedCount & "). No se perdieron: abrí tu bóveda y pasan ahí.")
    End If
    Exit Sub
NotifyLockedItems_Err:
    Call TraceError(Err.Number, Err.Description, "modBanco.NotifyLockedItems", Erl)
End Sub

' NroItems de los dos lados = espacios realmente ocupados.
Private Sub RecountItems(ByVal UserIndex As Integer)
    Dim slotNumber As Integer
    Dim invCount   As Integer
    Dim bankCount  As Integer
    With UserList(UserIndex)
        For slotNumber = 1 To MAX_INVENTORY_SLOTS
            If .invent.Object(slotNumber).ObjIndex > 0 Then invCount = invCount + 1
        Next slotNumber
        For slotNumber = 1 To MAX_BANCOINVENTORY_SLOTS
            If .BancoInvent.Object(slotNumber).ObjIndex > 0 Then bankCount = bankCount + 1
        Next slotNumber
        .invent.NroItems = invCount
        .BancoInvent.NroItems = bankCount
    End With
End Sub

' Un objeto en uso no se mueve. El barco no usa Equipped y al entrar navegando se busca en todo el inventario:
' mientras navega no se mueve ninguno, tampoco si EquippedShipSlot quedo sin asignar.
Private Function IsMovableLockedItem(ByVal UserIndex As Integer, ByVal invSlot As Integer) As Boolean
    With UserList(UserIndex).invent
        If .Object(invSlot).ObjIndex < 1 Or .Object(invSlot).ObjIndex > UBound(ObjData) Then Exit Function
        If .Object(invSlot).amount < 1 Or .Object(invSlot).Equipped <> 0 Then Exit Function
        If UserList(UserIndex).flags.Navegando = 1 And ObjData(.Object(invSlot).ObjIndex).OBJType = e_OBJType.otShips Then Exit Function
        IsMovableLockedItem = (invSlot <> .EquippedShipSlot)
    End With
End Function

' Espacio de la boveda donde entra la pila entera: primero una igual con lugar, despues uno vacio. 0 = no entra.
Private Function FindBankSlotForItem(ByVal UserIndex As Integer, ByRef item As t_UserOBJ) As Integer
    Dim bankSlot As Integer
    Dim maxStack As Long
    maxStack = GetMaxInvOBJ()
    With UserList(UserIndex).BancoInvent
        For bankSlot = 1 To MAX_BANCOINVENTORY_SLOTS
            If .Object(bankSlot).ObjIndex = item.ObjIndex And .Object(bankSlot).ElementalTags = item.ElementalTags Then
                If CLng(.Object(bankSlot).amount) + CLng(item.amount) <= maxStack Then
                    FindBankSlotForItem = bankSlot
                    Exit Function
                End If
            End If
        Next bankSlot
        For bankSlot = 1 To MAX_BANCOINVENTORY_SLOTS
            If .Object(bankSlot).ObjIndex = 0 Then
                FindBankSlotForItem = bankSlot
                Exit Function
            End If
        Next bankSlot
    End With
End Function

Sub IniciarBanco(ByVal UserIndex As Integer)
    On Error GoTo IniciarBanco_Err
    Call WriteGoliathInit(UserIndex)
    Exit Sub
IniciarBanco_Err:
    Call TraceError(Err.Number, Err.Description, "modBanco.IniciarBanco", Erl)
End Sub

Public Function IsBankOperationAllowed(ByVal UserIndex As Integer) As Boolean
    On Error GoTo IsBankOperationAllowed_Err
    With UserList(UserIndex)
        If .flags.Muerto = 1 Then
            Call WriteLocaleMsg(UserIndex, MSG_MUERTO, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
            Exit Function
        End If
        If Not .flags.Comerciando Or Not .flags.UsingBank Then Exit Function
        If Not IsValidNpcRef(.flags.TargetNPC) Then
            Call CloseUserBank(UserIndex)
            Exit Function
        End If
        If NpcList(.flags.TargetNPC.ArrayIndex).npcType <> e_NPCType.Banquero Then
            Call CloseUserBank(UserIndex)
            Exit Function
        End If
        If Distancia(NpcList(.flags.TargetNPC.ArrayIndex).pos, .pos) > BANK_OPERATION_MAX_DISTANCE Then
            Call WriteLocaleMsg(UserIndex, MSG_SACERDOTE_PUEDE_CURARTE_DEBIDO_DEMASIADO_LEJOS, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_New_Naranja)
            Call CloseUserBank(UserIndex)
            Exit Function
        End If
    End With
    IsBankOperationAllowed = True
    Exit Function
IsBankOperationAllowed_Err:
    Call TraceError(Err.Number, Err.Description, "modBanco.IsBankOperationAllowed", Erl)
End Function

Public Sub CloseUserBank(ByVal UserIndex As Integer)
    On Error GoTo CloseUserBank_Err
    With UserList(UserIndex)
        If Not .flags.UsingBank Then Exit Sub
        .flags.UsingBank = False
        .flags.Comerciando = False
        Call WriteBankEnd(UserIndex)
    End With
    Exit Sub
CloseUserBank_Err:
    Call TraceError(Err.Number, Err.Description, "modBanco.CloseUserBank", Erl)
End Sub

Sub SendBanObj(UserIndex As Integer, Slot As Byte, Object As t_UserOBJ)
    On Error GoTo SendBanObj_Err
    UserList(UserIndex).BancoInvent.Object(Slot) = Object
    Call WriteChangeBankSlot(UserIndex, Slot)
    Exit Sub
SendBanObj_Err:
    Call TraceError(Err.Number, Err.Description, "modBanco.SendBanObj", Erl)
End Sub

Sub UpdateBanUserInv(ByVal UpdateAll As Boolean, ByVal UserIndex As Integer, ByVal Slot As Byte, caller As String)
    On Error GoTo UpdateBanUserInv_Err
    Dim NullObj As t_UserOBJ
    Dim LoopC   As Byte
    'Actualiza un solo slot
    If Not UpdateAll Then
        'Actualiza el inventario
        If Slot = 0 Then
            Exit Sub
        End If
        If UserList(UserIndex).BancoInvent.Object(Slot).ObjIndex > 0 Then
            Call SendBanObj(UserIndex, Slot, UserList(UserIndex).BancoInvent.Object(Slot))
        Else
            Call SendBanObj(UserIndex, Slot, NullObj)
        End If
    Else
        'Actualiza todos los slots
        For LoopC = 1 To MAX_BANCOINVENTORY_SLOTS
            'Actualiza el inventario
            If UserList(UserIndex).BancoInvent.Object(LoopC).ObjIndex > 0 Then
                Call SendBanObj(UserIndex, LoopC, UserList(UserIndex).BancoInvent.Object(LoopC))
            Else
                Call SendBanObj(UserIndex, LoopC, NullObj)
            End If
        Next LoopC
    End If
    Exit Sub
UpdateBanUserInv_Err:
    Call TraceError(Err.Number, Err.Description + " UI: " & UserIndex & " Slot:" & Slot, "modBanco.UpdateBanUserInv " & "userID: " & UserList(UserIndex).Id & " Slot: " & Slot & _
            " Caller: " & caller, Erl)
End Sub

Sub UserRetiraItem(ByVal UserIndex As Integer, ByVal i As Integer, ByVal Cantidad As Integer, ByVal slotdestino As Integer)
    On Error GoTo ErrHandler
    Call VigiaFuente(UserIndex, "banco")  ' E2 vigia (modVigia)
    If Cantidad < 1 Then Exit Sub
    If i < 1 Or i > MAX_BANCOINVENTORY_SLOTS Then Exit Sub
    If UserList(UserIndex).BancoInvent.Object(i).amount > 0 Then
        If Cantidad > UserList(UserIndex).BancoInvent.Object(i).amount Then Cantidad = UserList(UserIndex).BancoInvent.Object(i).amount
        'Agregamos el obj que compro al inventario
        slotdestino = UserReciveObj(UserIndex, CInt(i), Cantidad, slotdestino)
        If (slotdestino <> -1) Then
            'Actualizamos el inventario del usuario
            Call UpdateUserInv(False, UserIndex, slotdestino)
            'Actualizamos el banco
            Call UpdateBanUserInv(False, UserIndex, i, "UserRetiraItem")
        End If
    End If
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "modBanco.UsaRetiraItem")
End Sub

Function UserReciveObj(ByVal UserIndex As Integer, ByVal ObjIndex As Integer, ByVal Cantidad As Integer, ByVal slotdestino As Integer) As Long
    On Error GoTo UserReciveObj_Err
    Dim Slot As Integer
    Dim obji As Integer
    If UserList(UserIndex).BancoInvent.Object(ObjIndex).amount <= 0 Then Exit Function
    If (slotdestino > UserList(UserIndex).CurrentInventorySlots) Then ' Check exploit
        UserReciveObj = -1
        Exit Function
    End If
    obji = UserList(UserIndex).BancoInvent.Object(ObjIndex).ObjIndex
    Dim slotvalido As Boolean
    slotvalido = False
    If slotdestino <> 0 Then
        If UserList(UserIndex).invent.Object(slotdestino).ObjIndex = 0 Then
            slotvalido = True
        End If
        '¿Ya tiene un objeto de este tipo?
        If UserList(UserIndex).invent.Object(slotdestino).ObjIndex = obji And UserList(UserIndex).invent.Object(slotdestino).amount + Cantidad <= GetMaxInvOBJ() And UserList( _
                UserIndex).invent.Object(slotdestino).ElementalTags = UserList(UserIndex).BancoInvent.Object(ObjIndex).ElementalTags Then
            slotvalido = True
        End If
    End If
    If slotvalido = False Then
        '¿Ya tiene un objeto de este tipo?
        Slot = 1
        Do Until UserList(UserIndex).invent.Object(Slot).ObjIndex = obji And UserList(UserIndex).invent.Object(Slot).amount + Cantidad <= GetMaxInvOBJ() And UserList( _
                UserIndex).invent.Object(Slot).ElementalTags = UserList(UserIndex).BancoInvent.Object(ObjIndex).ElementalTags
            Slot = Slot + 1
            If Slot > UserList(UserIndex).CurrentInventorySlots Then
                Exit Do
            End If
        Loop
        'Sino se fija por un slot vacio
        If Slot > UserList(UserIndex).CurrentInventorySlots Then
            Slot = 1
            Do Until UserList(UserIndex).invent.Object(Slot).ObjIndex = 0
                Slot = Slot + 1
                If Slot > UserList(UserIndex).CurrentInventorySlots Then
                    Call WriteLocaleMsg(UserIndex, MSG_NO_PODES_TENER_MAS_OBJETOS, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja) 'Msg1600= No podés tener más objetos.
                    Exit Function
                End If
            Loop
        End If
    End If
    If slotvalido Then
        Slot = slotdestino
    End If
    'Mete el obj en el slot
    If UserList(UserIndex).invent.Object(Slot).amount + Cantidad <= GetMaxInvOBJ() Then
        'Menor que MAX_INV_OBJS
        If UserList(UserIndex).invent.Object(Slot).ObjIndex = 0 Then
            UserList(UserIndex).invent.NroItems = UserList(UserIndex).invent.NroItems + 1
        End If
        UserList(UserIndex).invent.Object(Slot).ObjIndex = obji
        UserList(UserIndex).invent.Object(Slot).amount = UserList(UserIndex).invent.Object(Slot).amount + Cantidad
        UserList(UserIndex).invent.Object(Slot).ElementalTags = UserList(UserIndex).BancoInvent.Object(ObjIndex).ElementalTags
        UserList(UserIndex).flags.ModificoInventario = True
        Call QuitarBancoInvItem(UserIndex, CByte(ObjIndex), Cantidad)
    Else
        Call WriteLocaleMsg(UserIndex, MSG_NO_PODES_TENER_MAS_OBJETOS, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja) 'Msg1600= No podés tener más objetos.
    End If
    UserReciveObj = Slot
    Exit Function
UserReciveObj_Err:
    Call TraceError(Err.Number, Err.Description, "modBanco.UserReciveObj", Erl)
End Function

Sub QuitarBancoInvItem(ByVal UserIndex As Integer, ByVal Slot As Byte, ByVal Cantidad As Integer)
    On Error GoTo QuitarBancoInvItem_Err
    Dim ObjIndex As Integer
    ObjIndex = UserList(UserIndex).BancoInvent.Object(Slot).ObjIndex
    'Quita un Obj
    UserList(UserIndex).BancoInvent.Object(Slot).amount = UserList(UserIndex).BancoInvent.Object(Slot).amount - Cantidad
    If UserList(UserIndex).BancoInvent.Object(Slot).amount <= 0 Then
        UserList(UserIndex).BancoInvent.NroItems = UserList(UserIndex).BancoInvent.NroItems - 1
        UserList(UserIndex).BancoInvent.Object(Slot).ObjIndex = 0
        UserList(UserIndex).BancoInvent.Object(Slot).amount = 0
        UserList(UserIndex).BancoInvent.Object(Slot).ElementalTags = 0
    End If
    UserList(UserIndex).flags.ModificoInventarioBanco = True
    Exit Sub
QuitarBancoInvItem_Err:
    Call TraceError(Err.Number, Err.Description, "modBanco.QuitarBancoInvItem", Erl)
End Sub

Sub UserDepositaItem(ByVal UserIndex As Integer, ByVal Slot As Integer, ByVal Cantidad As Integer, ByVal slotdestino As Integer)
    On Error GoTo ErrHandler
    Call VigiaFuente(UserIndex, "banco")  ' E2 vigia (modVigia)
    If Slot < 1 Or Slot > UserList(UserIndex).CurrentInventorySlots Then
        Exit Sub
    End If
    If UserList(UserIndex).invent.Object(Slot).amount > 0 And Cantidad > 0 Then
        If Cantidad > UserList(UserIndex).invent.Object(Slot).amount Then Cantidad = UserList(UserIndex).invent.Object(Slot).amount
        'Agregamos el obj que deposita al banco
        slotdestino = UserDejaObj(UserIndex, CInt(Slot), Cantidad, slotdestino)
        'Actualizamos el inventario del usuario
        Call UpdateUserInv(False, UserIndex, Slot)
        'Actualizamos el inventario del banco
        Call UpdateBanUserInv(False, UserIndex, slotdestino, "UserDepositaItem")
    End If
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "modBanco.UserDepositaItem")
End Sub

Function UserDejaObj(ByVal UserIndex As Integer, ByVal ObjIndex As Integer, ByVal Cantidad As Integer, ByVal slotdestino As Integer) As Long
    On Error GoTo UserDejaObj_Err
    Dim Slot As Integer
    Dim obji As Integer
    If Cantidad < 1 Then Exit Function
    If ObjIndex < 1 Or ObjIndex > UserList(UserIndex).CurrentInventorySlots Then Exit Function
    obji = UserList(UserIndex).invent.Object(ObjIndex).ObjIndex
    If obji < 1 Or obji > UBound(ObjData) Then Exit Function
    If slotdestino < 0 Or slotdestino > MAX_BANCOINVENTORY_SLOTS Then Exit Function
    If ObjData(obji).Newbie = 1 Then
        ' Msg1141=No puedes comerciar objetos newbie.
        Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_COMERCIAR_OBJETOS_NEWBIE, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja)
        Exit Function
    End If
    Dim slotvalido As Boolean
    slotvalido = False
    If slotdestino <> 0 Then
        If UserList(UserIndex).BancoInvent.Object(slotdestino).ObjIndex = 0 Then
            slotvalido = True
        End If
        If UserList(UserIndex).BancoInvent.Object(slotdestino).ObjIndex = obji And UserList(UserIndex).BancoInvent.Object(slotdestino).ElementalTags = UserList( _
                UserIndex).invent.Object(ObjIndex).ElementalTags And UserList(UserIndex).BancoInvent.Object(slotdestino).amount + Cantidad <= GetMaxInvOBJ() Then '¿Ya tiene un objeto de este tipo?
            slotvalido = True
        End If
    End If
    If slotvalido = False Then
        '¿Ya tiene un objeto de este tipo?
        Slot = 1
        Do Until UserList(UserIndex).BancoInvent.Object(Slot).ObjIndex = obji And UserList(UserIndex).BancoInvent.Object(Slot).ElementalTags = UserList(UserIndex).invent.Object( _
                ObjIndex).ElementalTags And UserList(UserIndex).BancoInvent.Object(Slot).amount + Cantidad <= GetMaxInvOBJ()
            Slot = Slot + 1
            If Slot > MAX_BANCOINVENTORY_SLOTS Then
                Exit Do
            End If
        Loop
        'Sino se fija por un slot vacio antes del slot devuelto
        If Slot > MAX_BANCOINVENTORY_SLOTS Then
            Slot = 1
            Do Until UserList(UserIndex).BancoInvent.Object(Slot).ObjIndex = 0
                Slot = Slot + 1
                If Slot > MAX_BANCOINVENTORY_SLOTS Then
                    Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_MAS_ESPACIO_BANCO, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja) 'Msg1601= No tienes más espacio en el banco.
                    Exit Function
                End If
            Loop
        End If
    End If
    If slotvalido Then
        Slot = slotdestino
    End If
    If Slot <= MAX_BANCOINVENTORY_SLOTS Then 'Slot valido
        'Mete el obj en el slot
        If UserList(UserIndex).BancoInvent.Object(Slot).amount + Cantidad <= GetMaxInvOBJ() Then
            'Menor que MAX_INV_OBJS
            If UserList(UserIndex).BancoInvent.Object(Slot).ObjIndex = 0 Then
                UserList(UserIndex).BancoInvent.NroItems = UserList(UserIndex).BancoInvent.NroItems + 1
            End If
            UserList(UserIndex).BancoInvent.Object(Slot).ObjIndex = obji
            UserList(UserIndex).BancoInvent.Object(Slot).amount = UserList(UserIndex).BancoInvent.Object(Slot).amount + Cantidad
            UserList(UserIndex).BancoInvent.Object(Slot).ElementalTags = UserList(UserIndex).invent.Object(ObjIndex).ElementalTags
            UserList(UserIndex).flags.ModificoInventarioBanco = True
            Call QuitarUserInvItem(UserIndex, CByte(ObjIndex), Cantidad, False, "banco", _
                MSG_NO_POISONED_ARROWS_EQUIPPED)
        Else
            Call WriteLocaleMsg(UserIndex, MSG_NO_BANCO_PUEDE_CARGAR_TANTOS_OBJETOS, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_New_Naranja) 'Msg1602= El banco no puede cargar tantos objetos.
        End If
    End If
    UserDejaObj = Slot
    Exit Function
UserDejaObj_Err:
    Call TraceError(Err.Number, Err.Description, "modBanco.UserDejaObj", Erl)
End Function

Sub SendUserBovedaTxt(ByVal sendIndex As Integer, ByVal UserIndex As Integer)
    On Error GoTo SendUserBovedaTxt_Err
    Dim j As Integer
    Call WriteConsoleMsg(sendIndex, UserList(UserIndex).name, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_SUBASTA)
    Call WriteLocaleMsg(sendIndex, MSG_BANK_ITEM_COUNT, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_SUBASTA, UserList(UserIndex).BancoInvent.NroItems) ' Msg1939= Tiene ¬1 objetos.
    For j = 1 To MAX_BANCOINVENTORY_SLOTS
        If UserList(UserIndex).BancoInvent.Object(j).ObjIndex > 0 Then
            Call WriteLocaleMsg(sendIndex, MSG_BANK_ITEM_ENTRY, e_TextChannel.TEXTCHANNEL_ECONOMY, e_FontTypeNames.FONTTYPE_SUBASTA, j & "¬" & ObjData(UserList(UserIndex).BancoInvent.Object(j).ObjIndex).name & "¬" & UserList( _
                    UserIndex).BancoInvent.Object(j).amount) ' Msg1940= Objeto ¬1 ¬2 Cantidad:¬3
        End If
    Next
    Exit Sub
SendUserBovedaTxt_Err:
    Call TraceError(Err.Number, Err.Description, "modBanco.SendUserBovedaTxt", Erl)
End Sub
