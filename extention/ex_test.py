from flask import Blueprint, jsonify, request, render_template, redirect, url_for, session

hellowWorld = Blueprint('hellowWorld', __name__)

@hellowWorld.route('/hellowWorld', methods=['GET'])
def index():
    return "Hellow World"