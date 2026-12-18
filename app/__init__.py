import os
from pathlib import Path
from flask import Flask
from flask_sqlalchemy import SQLAlchemy

BASE_DIR = Path(__file__).resolve().parent.parent

db = SQLAlchemy()


def create_app() -> Flask:
    app = Flask(__name__, template_folder=str(BASE_DIR / "templates"),
                static_folder=str(BASE_DIR / "static"))

    app.config["SECRET_KEY"] = "jjbaby-secret-2026"
    default_uri = f"sqlite:///{BASE_DIR / 'data' / 'conversion.db'}"
    app.config["SQLALCHEMY_DATABASE_URI"] = os.environ.get("DATABASE_URL", default_uri)
    app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
    app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB

    db.init_app(app)

    from app.routes import bp
    app.register_blueprint(bp)

    with app.app_context():
        db.create_all()
        from app.models import UnifiedProduct
        for sku, name, price in (
            ("E01120003", "寶寶副食品-榖咕手指餅乾-紅藜米餅", 139),
            ("E01120019", "順適益生菌(30入)", 1199),
            ("E01120021", "滴雞精(三入)-盒", 474),
            ("E01120022", "捷捷滴雞精-七入", 1106),
        ):
            if not UnifiedProduct.query.filter_by(channel="寶寶粥官網", sku=sku).first():
                db.session.add(UnifiedProduct(
                    channel="寶寶粥官網", sku=sku, name=name, quantity=1, pack_size=1,
                    unit_price=price, pack_price=price, checkout_price=price,
                ))
        if not UnifiedProduct.query.filter_by(channel="寶寶粥官網", sku="E51010023").first():
            db.session.add(UnifiedProduct(
                channel="寶寶粥官網", sku="E51010023",
                name="【郭老師】高蛋白養生系列｜膠原蟲草萃雞湯250g",
                quantity=1, pack_size=1, unit_price=320, pack_price=320, checkout_price=320,
            ))
            db.session.commit()
        for channel in ("樂齡PDF", "樂齡官網"):
            if not UnifiedProduct.query.filter_by(channel=channel, sku="D50700002").first():
                db.session.add(UnifiedProduct(
                    channel=channel, sku="D50700002", name="3-4蘋果洋蔥水",
                    quantity=1, pack_size=2, unit_price=199, pack_price=99.5, checkout_price=99.5,
                ))
        for channel in ("寶寶粥官網", "樂齡官網"):
            if not UnifiedProduct.query.filter_by(channel=channel, sku="E99000016").first():
                db.session.add(UnifiedProduct(
                    channel=channel, sku="E99000016", name="白沙屯行李吊牌", quantity=1, pack_size=1,
                    unit_price=0, pack_price=0, checkout_price=0,
                ))
        for channel, sku, name in (
            ("樂齡官網", "E99000015", "護身符(黃色)"),
            ("寶寶粥官網", "E99000017", "護身符(粉)"),
        ):
            charm = UnifiedProduct.query.filter_by(channel=channel, sku=sku).first()
            if charm is None and channel == "寶寶粥官網":
                charm = UnifiedProduct.query.filter_by(channel=channel, sku="E99000015", name="護身符").first()
            if charm is None:
                charm = UnifiedProduct(channel=channel, sku=sku, name=name)
                db.session.add(charm)
            charm.sku, charm.name = sku, name
            charm.quantity = charm.pack_size = 1
            charm.unit_price = charm.pack_price = charm.checkout_price = 0
        previous_promo = UnifiedProduct.query.filter_by(
            channel="寶寶粥官網", sku="E01120003",
            name="促銷品--紅藜米餅(保存期限: 2027/2/27)", checkout_price=109,
        ).first()
        if previous_promo:
            previous_promo.name = "寶寶副食品-榖咕手指餅乾-紅藜米餅"
            previous_promo.unit_price = previous_promo.pack_price = previous_promo.checkout_price = 139
        if not UnifiedProduct.query.filter_by(channel="蝦皮", sku="D1070002").first():
            db.session.add(UnifiedProduct(
                channel="蝦皮", sku="D1070002", name="3-4蘋果洋蔥水", quantity=1, pack_size=2,
                unit_price=199, pack_price=99.5, checkout_price=99.5,
            ))
        db.session.commit()

    return app
