VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Services_LowLevelCodeService"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const CLASS_NAME As String = "Services_LowLevelCodeService"
Private Const MIN_EXPECTED_LEVEL As Long = 0
Private Const MAX_REASONABLE_LEVEL As Long = 100


' Calculates low-level codes for Bill of Materials hierarchy
' Uses iterative algorithm to determine the lowest level at which each component appears
Public Function Calculate(ByVal Bom As Object) As Object
    Const PROCEDURE_NAME As String = CLASS_NAME & ".Calculate"
    
    If Bom Is Nothing Then
        Logger.LogError "BOM parameter is Nothing.", PROCEDURE_NAME
        err.Raise ERR_NULL_OR_EMPTY_RESULT, PROCEDURE_NAME, "BOM cannot be Nothing."
    End If
    
    Logger.LogInfo "Calculating LowLevelCodes for " & Bom.Count & " products.", PROCEDURE_NAME
    
    Dim levelDict As Object
    Set levelDict = InitializeLowLevelCodes(Bom)
    
    Logger.LogDebug "Initialized " & levelDict.Count & " unique components/products.", PROCEDURE_NAME
    
    Dim iterations As Long
    iterations = CalculateLevelsIteratively(Bom, levelDict)
    
    ' Validate results
    ValidateResults levelDict, PROCEDURE_NAME
    
    Logger.LogInfo "LowLevelCode calculation completed in " & iterations & " iterations.", PROCEDURE_NAME
    LogStatistics levelDict, PROCEDURE_NAME
    
    Set Calculate = GetKeysSortedByValues(levelDict)
End Function

' Initialize all products and components with level 0
Public Function InitializeLowLevelCodes(ByRef Bom As Object) As Object
    Const PROCEDURE_NAME As String = CLASS_NAME & ".InitializeLowLevelCodes"
    
    Logger.LogDebug "Initializing low-level codes...", PROCEDURE_NAME
    
    Dim levelDict As Object
    Set levelDict = CreateObject("Scripting.Dictionary")
    
    Dim key As Variant
    Dim item As Variant
    Dim ProductId As String
    Dim componentId As String
    Dim productCount As Long
    Dim componentCount As Long
    
    productCount = 0
    componentCount = 0
    
    For Each key In Bom.Keys
        ProductId = CStr(key)
        
        If Len(Trim$(ProductId)) = 0 Then
            Logger.LogError "Empty or whitespace-only Product ID found.", PROCEDURE_NAME
            err.Raise ERR_NULL_OR_EMPTY_RESULT, PROCEDURE_NAME, "Invalid Product ID in BOM."
        End If
        
        ' Add product if not already present
        If Not levelDict.Exists(ProductId) Then
            AddToLevelDict levelDict, ProductId
            productCount = productCount + 1
        End If
        
        ' Process components
        If Not Bom(key).items Is Nothing Then
            For Each item In Bom(key).items
                If item.ComponentType = BomType_ManufacturingBillOfMaterials Then
                    componentId = item.componentId
                    
                    If Len(Trim$(componentId)) = 0 Then
                        Logger.LogWarn "Empty component ID found for product: " & ProductId, PROCEDURE_NAME
                    ElseIf Not levelDict.Exists(componentId) Then
                        AddToLevelDict levelDict, componentId
                        componentCount = componentCount + 1
                    End If
                End If
            Next item
        End If
    Next key
    
    Logger.LogInfo "Initialized " & productCount & " products and " & componentCount & " unique components.", PROCEDURE_NAME
    
    Set InitializeLowLevelCodes = levelDict
End Function

' Add item to dictionary if not exists, with level 0
Public Sub AddToLevelDict(ByRef dict As Object, ByVal Id As String)
    Const PROCEDURE_NAME As String = CLASS_NAME & ".AddToLevelDict"
    
    If Not dict.Exists(Id) Then
        dict(Id) = MIN_EXPECTED_LEVEL
        Logger.LogDebug "Added '" & Id & "' to level dictionary with level " & MIN_EXPECTED_LEVEL & ".", PROCEDURE_NAME
    End If
End Sub

' Iteratively update levels based on parent-child relationships
Public Function CalculateLevelsIteratively(ByRef Bom As Object, ByRef levelDict As Object) As Long
    Const PROCEDURE_NAME As String = CLASS_NAME & ".CalculateLevelsIteratively"
    
    Logger.LogInfo "Starting iterative level calculation...", PROCEDURE_NAME
    
    Dim changed As Boolean
    Dim iterations As Long
    Dim key As Variant
    Dim ProductId As String
    Dim parentLevel As Long
    Dim changesInIteration As Long
    Dim unchangedIterations As Long
    
    iterations = 0
    unchangedIterations = 0
    
    Do
        iterations = iterations + 1
        
        If iterations > MRP_LOWLEVELCODE_MAX_ITERATIONS Then
            Dim errorMsg As String
            errorMsg = "Maximum iterations (" & MRP_LOWLEVELCODE_MAX_ITERATIONS & _
                      ") reached. Possible circular reference in BOM."
            Logger.LogError errorMsg, PROCEDURE_NAME
            LogPotentialCircularReferences Bom, levelDict, PROCEDURE_NAME
            err.Raise ERR_MAX_LOOP_ITERATIONS, PROCEDURE_NAME, errorMsg
        End If
        
        ' Log progress every 10 iterations
        If iterations Mod 10 = 0 Then
            Logger.LogDebug "Iteration " & iterations & " in progress...", PROCEDURE_NAME
        End If
        
        changed = False
        changesInIteration = 0
        
        ' Process each product in BOM
        For Each key In Bom.Keys
            ProductId = CStr(key)
            
            If Not levelDict.Exists(ProductId) Then
                Logger.LogWarn "Product '" & ProductId & "' not found in level dictionary.", PROCEDURE_NAME
                GoTo NextProduct
            End If
            
            parentLevel = levelDict(ProductId)
            
            ' Update component levels
            If UpdateComponentLevels(Bom(key).items, levelDict, parentLevel, ProductId) Then
                changed = True
                changesInIteration = changesInIteration + 1
            End If
            
NextProduct:
        Next key
        
        If changed Then
            unchangedIterations = 0
            Logger.LogDebug "Iteration " & iterations & ": updated " & changesInIteration & " product(s).", PROCEDURE_NAME
        Else
            unchangedIterations = unchangedIterations + 1
        End If
        
    Loop While changed
    
    Logger.LogInfo "Level calculation converged after " & iterations & " iterations.", PROCEDURE_NAME
    
    CalculateLevelsIteratively = iterations
End Function

' Update levels for all components of a product
' Returns True if any level was changed
Public Function UpdateComponentLevels(ByVal items As Object, _
                                       ByRef levelDict As Object, _
                                       ByVal parentLevel As Long, _
                                       Optional ByVal parentId As String = "") As Boolean
    Const PROCEDURE_NAME As String = CLASS_NAME & ".UpdateComponentLevels"
    
    If items Is Nothing Then
        UpdateComponentLevels = False
        Exit Function
    End If
    
    Dim item As Variant
    Dim componentId As String
    Dim componentLevel As Long
    Dim levelChanged As Boolean
    Dim updatedCount As Long
    Dim newLevel As Long
    
    levelChanged = False
    updatedCount = 0
    newLevel = parentLevel + 1
    
    For Each item In items
        If item.ComponentType = BomType_ManufacturingBillOfMaterials Then
            componentId = item.componentId
            
            If Not levelDict.Exists(componentId) Then
                Logger.LogWarn "Component '" & componentId & "' not in level dictionary (parent: " & parentId & ").", PROCEDURE_NAME
                GoTo NextComponent
            End If
            
            componentLevel = levelDict(componentId)
            
            ' Component must be at least one level below its parent
            If componentLevel <= parentLevel Then
                levelDict(componentId) = newLevel
                levelChanged = True
                updatedCount = updatedCount + 1
                
                Logger.LogDebug "Updated '" & componentId & "' level: " & componentLevel & _
                         " -> " & newLevel & " (parent: '" & parentId & "', level: " & parentLevel & ")", _
                         PROCEDURE_NAME
            End If
        End If
        
NextComponent:
    Next item
    
    UpdateComponentLevels = levelChanged
End Function

' Validate calculation results
Private Sub ValidateResults(ByRef levelDict As Object, ByVal callerName As String)
    Dim key As Variant
    Dim level As Long
    Dim invalidCount As Long
    
    invalidCount = 0
    
    For Each key In levelDict.Keys
        level = levelDict(key)
        
        If level < MIN_EXPECTED_LEVEL Then
            Logger.LogWarn "Product '" & key & "' has negative level: " & level, callerName
            invalidCount = invalidCount + 1
        ElseIf level > MAX_REASONABLE_LEVEL Then
            Logger.LogWarn "Product '" & key & "' has unusually high level: " & level & _
                          " (possible deep BOM or circular reference)", callerName
            invalidCount = invalidCount + 1
        End If
    Next key
    
    If invalidCount > 0 Then
        Logger.LogWarn "Found " & invalidCount & " products with questionable levels.", callerName
    End If
End Sub

' Log summary statistics about calculated levels
Private Sub LogStatistics(ByRef levelDict As Object, ByVal callerName As String)
    If levelDict.Count = 0 Then Exit Sub
    
    Dim key As Variant
    Dim level As Long
    Dim minLevel As Long
    Dim maxLevel As Long
    Dim totalLevels As Long
    
    minLevel = 999999
    maxLevel = -1
    totalLevels = 0
    
    For Each key In levelDict.Keys
        level = levelDict(key)
        If level < minLevel Then minLevel = level
        If level > maxLevel Then maxLevel = level
        totalLevels = totalLevels + level
    Next key
    
    Logger.LogInfo "Level statistics: Min=" & minLevel & ", Max=" & maxLevel & _
                  ", Avg=" & format$(totalLevels / levelDict.Count, "0.0"), callerName
End Sub

' Log products that might be involved in circular references
Private Sub LogPotentialCircularReferences(ByRef Bom As Object, ByRef levelDict As Object, ByVal callerName As String)
    Dim key As Variant
    Dim level As Long
    Dim suspectCount As Long
    
    suspectCount = 0
    Logger.LogDebug "Products with highest levels (potential circular references):", callerName
    
    For Each key In levelDict.Keys
        level = levelDict(key)
        If level > 50 Then ' Arbitrary threshold
            Logger.LogDebug "  '" & key & "': level " & level, callerName
            suspectCount = suspectCount + 1
            If suspectCount >= 10 Then Exit For ' Limit output
        End If
    Next key
End Sub

