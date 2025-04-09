import os
from supabase import create_client, Client
from typing import Optional, Dict, List
from dotenv import load_dotenv
from supabase_models import ProductBase, ProductCreate, ProductUpdate, ProductImage
from pydantic import ValidationError
from datetime import datetime

load_dotenv()

class SupabaseHandler:
    def __init__(self):
        self.url: str = os.getenv("SUPABASE_URL")
        self.key: str = os.getenv("SUPABASE_KEY")
        self.client: Client = create_client(self.url, self.key)
        
    def get_product(self, product_id: str) -> Optional[ProductBase]:
        """
        Get a single product by ID from Supabase.

        Args:
            product_id: The ID of the product to retrieve

        Returns:
            ProductBase: Validated product data if found, None otherwise

        Raises:
            ValidationError: If the data from Supabase doesn't match the expected schema
        """
        try:
            response = self.client.table('products')\
                .select('*')\
                .eq('id', product_id)\
                .execute()
            
            if not response.data:
                return None
                
            return ProductBase(**response.data[0])
        except ValidationError as ve:
            print(f"Data validation error for product {product_id}: {ve}")
            return None
        except Exception as e:
            print(f"Error getting product: {e}")
            return None

    def get_all_products(self) -> List[Dict]:
        """Get all products"""
        try:
            response = self.client.table('products')\
                .select('*')\
                .execute()
            return response.data
        except Exception as e:
            print(f"Error getting products: {e}")
            return []

    def create_product(self, product_data: Dict) -> Optional[ProductBase]:
        """
        Create a new product in Supabase.

        Args:
            product_data: Dictionary containing product data

        Returns:
            ProductBase: The created product with validated data

        Raises:
            ValidationError: If input data doesn't match ProductCreate schema
        """
        try:
            if 'last_updated' not in product_data or product_data['last_updated'] is None:
                product_data['last_updated'] = datetime.utcnow()
            validated_data = ProductCreate(**product_data)
            import json as pyjson
            response = self.client.table('products')\
                .insert(pyjson.loads(validated_data.json()))\
                .execute()
                
            if not response.data:
                return None
                
            return ProductBase(**response.data[0])
        except ValidationError as ve:
            print(f"Invalid product data: {ve}")
            return None
        except Exception as e:
            print(f"Error creating product: {e}")
            return None

    def update_product(self, product_id: str, update_data: Dict) -> Optional[ProductBase]:
        """
        Update an existing product in Supabase.

        Args:
            product_id: The ID of the product to update
            update_data: Dictionary containing fields to update

        Returns:
            ProductBase: The updated product with validated data

        Raises:
            ValidationError: If update data doesn't match ProductUpdate schema
        """
        try:
            validated_data = ProductUpdate(**update_data).dict(exclude_unset=True)
            response = self.client.table('products')\
                .update(validated_data)\
                .eq('id', product_id)\
                .execute()
                
            if not response.data:
                return None
                
            return ProductBase(**response.data[0])
        except ValidationError as ve:
            print(f"Invalid update data: {ve}")
            return None
        except Exception as e:
            print(f"Error updating product: {e}")
            return None

    def delete_product(self, product_id: str) -> bool:
        """Delete a product"""
        try:
            response = self.client.table('products')\
                .delete()\
                .eq('id', product_id)\
                .execute()
            return True
        except Exception as e:
            print(f"Error deleting product: {e}")
            return False

    def get_product_images(self, product_id: str) -> List[ProductImage]:
        """
        Get all images for a product from Supabase.

        Args:
            product_id: The ID of the product whose images to retrieve

        Returns:
            List[ProductImage]: List of validated product images

        Raises:
            ValidationError: If image data doesn't match schema
        """
        try:
            response = self.client.table('product_images')\
                .select('*')\
                .eq('product_id', product_id)\
                .execute()
                
            return [ProductImage(**img) for img in response.data]
        except ValidationError as ve:
            print(f"Invalid image data: {ve}")
            return []
        except Exception as e:
            print(f"Error getting product images: {e}")
            return []
