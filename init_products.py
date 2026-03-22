from app import app, db, Product

SAMPLE_PRODUCTS = [
    {
        "code": "NUOC_SUOI",
        "name_vi": "Nước suối",
        "name_en": "Water",
        "price": 2000,
        "volume": "350ml",
        "image_path": "/static/drinks/nuoc_suoi.png",
        "stock": 999,
        "display_order": 1,
    },
    {
        "code": "TRA_XANH",
        "name_vi": "Trà xanh",
        "name_en": "Green tea",
        "price": 4000,
        "volume": "350ml",
        "image_path": "/static/drinks/tra_xanh.png",
        "stock": 999,
        "display_order": 2,
    },
    {
        "code": "NUOC_CAM",
        "name_vi": "Nước cam",
        "name_en": "Orange juice",
        "price": 5000,
        "volume": "250ml",
        "image_path": "/static/drinks/nuoc_cam.png",
        "stock": 999,
        "display_order": 3,
    },
    {
        "code": "SODA",
        "name_vi": "Soda",
        "name_en": "Soda",
        "price": 4000,
        "volume": "200ml",
        "image_path": "/static/drinks/soda.png",
        "stock": 999,
        "display_order": 4,
    },
    {
        "code": "CA_PHE",
        "name_vi": "Cà phê lon",
        "name_en": "Coffee can",
        "price": 5000,
        "volume": "235ml",
        "image_path": "/static/drinks/cafe.png",
        "stock": 999,
        "display_order": 5,
    },
    {
        "code": "NUOC_TANG_LUC",
        "name_vi": "Nước tăng lực",
        "name_en": "Energy drink",
        "price": 4500,
        "volume": "250ml",
        "image_path": "/static/drinks/nuoc_tang_luc.png",
        "stock": 999,
        "display_order": 6,
    },
]


def init_products():
    with app.app_context():
        db.create_all()
                
        for product_data in SAMPLE_PRODUCTS:
            existing = Product.query.filter_by(code=product_data["code"]).first()
            if existing:
                continue
            
            product = Product(**product_data)
            db.session.add(product)
        
        db.session.commit()
        print(f"\n Hoàn thành! Đã khởi tạo {len(SAMPLE_PRODUCTS)} products.")


if __name__ == "__main__":
    init_products()

