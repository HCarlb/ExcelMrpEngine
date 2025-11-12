Attribute VB_Name = "Tests_Main"
Option Explicit

Public Sub Run_Tests()

    Set Logger = New Services_FakeLoggerService
    
    ' Tests DemandFactory
    Dim test_df As New Tests_DemandFactory
    test_df.DemandFactory_GenerateDemand_OneComponentDemand_Test
    
    ' Tests for OrderFactory
    Dim test_of As New Tests_OrderFactory
    test_of.OrderFactory_GenerateOrder_MAKELotSizeL4L_Test
    test_of.OrderFactory_GenerateOrder_MAKELotSizeFOQ_Test
    test_of.OrderFactory_GenerateOrder_MAKELotSizeL4LScraping_Test
    test_of.OrderFactory_GenerateOrder_MAKELotSizeL4LSafetyTimeAndLeadTime_Test
    test_of.OrderFactory_CalculateRequiredOrderCount_Test
    'test_of.OrderFactory_CalculateRemainingDemand_Test
    test_of.OrderFactory_AdjustedDemand_Scrapping_Test
    
    'MsgBox Logger.GetMessages, vbOKOnly + vbInformation, "Test results"
    Debug.Print Logger.GetMessages
    Set Logger = Nothing
    
End Sub

' Common Test Functions
Public Sub AssertTrue(result As Boolean)
    If result = False Then Err.Raise ERR_TEST_ASSERT_ERROR, "ERR_TEST_ASSERT_ERROR", "Test Failed"
End Sub

Public Sub AssertDouble(expected As Double, eval As Double)
    If Not expected = eval Then Err.Raise ERR_TEST_ASSERT_ERROR, "ERR_TEST_ASSERT_ERROR", "Test Failed"
End Sub

Public Sub AssertInt(expected As Integer, eval As Integer)
    If Not expected = eval Then Err.Raise ERR_TEST_ASSERT_ERROR, "ERR_TEST_ASSERT_ERROR", "Test Failed"
End Sub

