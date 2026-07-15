from app import app, db, OtherHardware

with app.app_context():
    # 创建新表
    db.create_all()
    print("Tables created successfully!")
