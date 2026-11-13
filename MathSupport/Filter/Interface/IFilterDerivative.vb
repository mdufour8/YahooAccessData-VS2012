Public Interface IFilterDerivative
	ReadOnly Property AsIFilterDerivative As IFilterDerivative
	ReadOnly Property FilterLast As Double
	ReadOnly Property FilterError As Double
	ReadOnly Property FilterBandPassLast As Double
	ReadOnly Property FilterLogTrendLast As Double
	ReadOnly Property FilterLogTrendYearlyLast As Double
	ReadOnly Property FilterLinearTrendLast As Double
End Interface

Public Interface IFilterSecondDerivative
	ReadOnly Property AsIFilterSecondDerivative As IFilterSecondDerivative

	ReadOnly Property FilterLast As Double
	ReadOnly Property FilterError As Double
	ReadOnly Property FilterBandPassLast As Double
	ReadOnly Property FilterLogTrendLast As Double

	ReadOnly Property FilterLogTrendYearlyLast As Double
	ReadOnly Property FilterLinearTrendLast As Double
End Interface
