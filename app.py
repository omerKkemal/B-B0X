from flask import Flask,Blueprint
import os
import importlib

# b-box core application(or blue prints)
from core.public_view import public_view
from core.view import view
from utility.json_crd import redData
from utility.setting import Setting

# Initialize settings
config = Setting()
config.setting_var()

# registoring blue prints
app = Flask(__name__)

# secret key for session management
app.secret_key = config.SECRAT_KEY  # Use the secure key generated in Setting

app.register_blueprint(public_view)
app.register_blueprint(view)

try:
    bluePrint_dir = os.path.join(os.path.dirname(__file__), config.EXTENTION)
    for module in sorted(os.listdir(bluePrint_dir)):
        full_path = os.path.join(bluePrint_dir,module)
        if (
                module.endswith('.py')
                and not module.startswith('_')
                and os.path.isfile(full_path)
            ):
            mod_name = module[:-3]
            modules = importlib.import_module(f"{config.EXTENTION}.{mod_name}")

            for attr_name in dir(modules):
                attr = getattr(modules,attr_name)
                if isinstance(attr,Blueprint):
                    app.register_blueprint(attr)
except Exception as e:
    print(str(e))
    exit(0)
if __name__ == '__main__':
    app.run(debug=True)