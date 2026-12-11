from flask import Blueprint, jsonify, request, render_template, redirect, url_for, session

view = Blueprint('view', __name__)

@view.route('/dashboard', methods=['GET'])
def index():
    return "dashboard"