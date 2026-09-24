"""
Calculation Engine Interface.

Separates business calculation logic from document rendering.
Actual calculation rules, distribution formulas, margins, and cost splits
will be implemented here once provided by the user.
"""

from abc import ABC, abstractmethod
from typing import Tuple, List
from src.core.models import ProcurementRequest, QuotationData, EstimateData


class BaseCalculationEngine(ABC):
    """
    Abstract calculation strategy.
    
    When calculation rules are provided:
    1. Input: ProcurementRequest (user items, total estimated cost, category)
    2. Output: (Three QuotationData objects, One EstimateData object)
    """

    @abstractmethod
    def calculate_quotations_and_estimate(
        self, request: ProcurementRequest
    ) -> Tuple[List[QuotationData], EstimateData]:
        """
        Execute calculation logic according to user-defined procurement rules.
        Must return 3 quotation datasets and 1 estimate dataset.
        """
        raise NotImplementedError("Calculation formulas will be implemented once rules are provided.")
