Attribute VB_Name = "Services_LowLevelCodeService"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private Const CLASS_NAME As String = "Services_LowLevelCodeService"


' Calculates low-level codes for Bill of Materials hierarchy
' Uses iterative algorithm to determine the lowest level at which each component appears
Public Function Calculate(ByVal Bom As Object) As Object
    Const PROCEDURE_NAME As String = CLASS_NAME & ".Calculate"
    
    Logger.LogInfo "Calculating LowLevelCodes.", PROCEDURE_NAME
    Logger.LogDebug "BOM contains " & Bom.Count & " products.", PROCEDURE_NAME
    
    Dim levelDict As Object
    Set levelDict = InitializeLowLevelCodes(Bom)
    
    Logger.LogDebug "Initialized " & levelDict.Count & " unique components/products.", PROCEDURE_NAME
    
    Dim iterations As Long
    iterations = CalculateLevelsIteratively(Bom, levelDict)
    
    Logger.LogInfo "LowLevelCode Calculation completed in " & iterations & " iterations.", PROCEDURE_NAME
    Logger.LogDebug "Final component count: " & levelDict.Count, PROCEDURE_NAME
    
    Set Calculate = GetKeysSortedByValues(levelDict)
    
    Logger.LogDebug "Results sorted and returned.", PROCEDURE_NAME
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
        
        ' Add product if not already present
        If Not levelDict.Exists(ProductId) Then
            AddToLevelDict levelDict, ProductId
            productCount = productCount + 1
        End If
        
        ' Process components
        If Not Bom(key).items Is Nothing Then
            Logger.LogDebug "Processing components for product: " & ProductId, PROCEDURE_NAME
            
            For Each item In Bom(key).items
                If item.ComponentType = BomType_ManufacturingBillOfMaterials Then
                    componentId = item.componentId
                    
                    If Not levelDict.Exists(componentId) Then
                        AddToLevelDict levelDict, componentId
                        componentCount = componentCount + 1
                    End If
                End If
            Next item
        Else
            Logger.LogDebug "Product " & ProductId & " has no components.", PROCEDURE_NAME
        End If
    Next key
    
    Logger.LogInfo "Initialized " & productCount & " products and " & componentCount & " unique components.", PROCEDURE_NAME
    Logger.LogDebug "Total unique items in level dictionary: " & levelDict.Count, PROCEDURE_NAME
    
    Set InitializeLowLevelCodes = levelDict
End Function

' Add item to dictionary if not exists, with level 0
Public Sub AddToLevelDict(ByRef dict As Object, ByVal Id As String)
    Const PROCEDURE_NAME As String = CLASS_NAME & ".AddToLevelDict"
    
    If Not dict.Exists(Id) Then
        dict(Id) = 0
        Logger.LogDebug "Added '" & Id & "' to level dictionary with level 0.", PROCEDURE_NAME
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
    
    iterations = 0
    
    Do
        ' Guard against infinite loops
        iterations = iterations + 1
        
        Logger.LogDebug "Starting iteration " & iterations & "...", PROCEDURE_NAME
        
        If iterations > MRP_LOWLEVELCODE_MAX_ITERATIONS Then
            Dim errorMsg As String
            errorMsg = "Maximum loop iterations reached (possible infinite loop or circular reference)"
            Logger.LogError errorMsg, PROCEDURE_NAME
            err.Raise ERR_MAX_LOOP_ITERATIONS, PROCEDURE_NAME, errorMsg
        End If
        
        changed = False
        changesInIteration = 0
        
        ' Process each product in BOM
        For Each key In Bom.Keys
            ProductId = CStr(key)
            
            ' Validate product ID
            If Len(ProductId) = 0 Then
                Logger.LogError "Empty Product ID found in Bill of Materials.", PROCEDURE_NAME
                err.Raise ERR_NULL_OR_EMPTY_RESULT, PROCEDURE_NAME, "Empty Product ID found."
            End If
            
            parentLevel = levelDict(ProductId)
            
            ' Update component levels
            If UpdateComponentLevels(Bom(key).items, levelDict, parentLevel, ProductId) Then
                changed = True
                changesInIteration = changesInIteration + 1
            End If
        Next key
        
'        If changed Then
'            Logger.LogDebug "Iteration " & iterations & " completed. Changes made to " & changesInIteration & " products.", PROCEDURE_NAME
'        Else
'            Logger.LogDebug "Iteration " & iterations & " completed. No changes made - convergence reached.", PROCEDURE_NAME
'        End If
        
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
    
    levelChanged = False
    updatedCount = 0
    
    For Each item In items
        If item.ComponentType = BomType_ManufacturingBillOfMaterials Then
            componentId = item.componentId
            componentLevel = levelDict(componentId)
            
            ' Component must be at least one level below its parent
            If componentLevel <= parentLevel Then
                levelDict(componentId) = parentLevel + 1
                levelChanged = True
                updatedCount = updatedCount + 1
                
                If Len(parentId) > 0 Then
                    Logger.LogDebug "Updated component '" & componentId & "' level from " & componentLevel & _
                             " to " & (parentLevel + 1) & " (parent: " & parentId & ", level: " & parentLevel & ")", _
                             PROCEDURE_NAME
                Else
                    Logger.LogDebug "Updated component '" & componentId & "' level from " & componentLevel & _
                             " to " & (parentLevel + 1) & " (parent level: " & parentLevel & ")", _
                             PROCEDURE_NAME
                End If
            End If
        End If
    Next item
    
    If updatedCount > 0 And Len(parentId) > 0 Then
        Logger.LogDebug "Updated " & updatedCount & " component(s) for parent '" & parentId & "'.", PROCEDURE_NAME
    End If
    
    UpdateComponentLevels = levelChanged
End Function

