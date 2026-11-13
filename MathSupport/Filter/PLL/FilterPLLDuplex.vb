Public Class FilterDuplexPLL
	Inherits FilterPLL
	Implements IFilterRun
	Implements IFilterSecondDerivative


	Private MyFilterSecondPLL As FilterPLL

	Public Sub New(ByVal FilterRate As Double, Optional DampingFactor As Double = 1.0, Optional BufferCapacity As Integer = 0)
		MyBase.New(FilterRate, DampingFactor, BufferCapacity)
		MyFilterSecondPLL = New FilterPLL(FilterRate, DampingFactor, BufferCapacity)
	End Sub

	Public Overloads Function FilterRun(Value As Double) As Double
		MyFilterSecondPLL.FilterRun(MyBase.FilterRun(Value))
		Return MyBase.FilterRun(Value)
	End Function


	Public ReadOnly Property AsIFilterSecondDerivative As IFilterSecondDerivative Implements IFilterSecondDerivative.AsIFilterSecondDerivative
		Get
			Return Me
		End Get
	End Property

	Private ReadOnly Property IFilterSecondDerivative_FilterError As Double Implements IFilterSecondDerivative.FilterError
		Get
			Return MyFilterSecondPLL.FilterError
		End Get
	End Property

	Private ReadOnly Property IFilterSecondDerivative_FilterBandPassLast As Double Implements IFilterSecondDerivative.FilterBandPassLast
		Get
			Return MyFilterSecondPLL.FilterBandPassLast
		End Get
	End Property

	Private ReadOnly Property IFilterSecondDerivative_FilterLogTrendLast As Double Implements IFilterSecondDerivative.FilterLogTrendLast
		Get
			Return MyFilterSecondPLL.FilterLogTrendLast
		End Get
	End Property

	Private ReadOnly Property IFilterSecondDerivative_FilterLinearTrendLast As Double Implements IFilterSecondDerivative.FilterLinearTrendLast
		Get
			Return MyFilterSecondPLL.FilterLinearTrendLast
		End Get
	End Property

	Private ReadOnly Property IFilterSecondDerivative_FilterLast As Double Implements IFilterSecondDerivative.FilterLast
		Get
			Return MyFilterSecondPLL.FilterLast
		End Get
	End Property
End Class

