from flask import Blueprint, jsonify, request, render_template, redirect, url_for, session

public_view = Blueprint('public_view', __name__)

@public_view.route('/', methods=['GET'])
def index():
    return "index route"