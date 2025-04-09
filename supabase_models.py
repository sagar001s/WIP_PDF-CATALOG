from pydantic import BaseModel, Field
from typing import List, Dict, Optional
from datetime import datetime

class ProductBase(BaseModel):
    """Base model for product data validation"""
    id: str = Field(..., description="Unique product identifier")
    name: str = Field(..., max_length=100)
    description: Optional[str] = Field(None, max_length=500)
    price: str = Field("Price not available")
    cost: float = Field(0.0, ge=0)
    images: List[str] = Field(default_factory=list)
    link: Optional[str] = None
    attributes: Dict[str, List[str]] = Field(default_factory=dict)
    categories: List[str] = Field(default_factory=list)
    last_updated: Optional[datetime] = None

class ProductCreate(ProductBase):
    """Model for product creation validation"""
    pass

class ProductUpdate(BaseModel):
    """Model for product update validation"""
    name: Optional[str] = Field(None, max_length=100)
    description: Optional[str] = Field(None, max_length=500)
    price: Optional[str] = Field(None)
    cost: Optional[float] = Field(None, ge=0)
    images: Optional[List[str]] = Field(None)
    attributes: Optional[Dict[str, List[str]]] = Field(None)
    categories: Optional[List[str]] = Field(None)

class ProductImage(BaseModel):
    """Model for product image validation"""
    id: str
    product_id: str
    url: str
    is_primary: bool = False
