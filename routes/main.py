from flask import Blueprint
from core import *

bp = Blueprint('main', __name__)

@bp.route('/')
def index():
    return render_template('home.html')



@bp.route('/split')
def split_page():
    return render_template('index.html', tool_mode='split')



@bp.route('/merge')
def merge_page():
    return render_template('index.html', tool_mode='merge')
