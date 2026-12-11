from sqlalchemy import Column, Integer, String, DateTime, ForeignKey, DateTime
from sqlalchemy.orm import relationship
from sqlalchemy.ext.declarative import declarative_base

Base = declarative_base()

class User(Base):
    __tablename__ = 'users'

    id = Column(Integer, primary_key=True)
    username = Column(String, unique=True, nullable=False)
    email = Column(String, unique=True, nullable=False)
    created_at = Column(DateTime, nullable=False)

    posts = relationship('Post', back_populates='author')
    def __init__(self, username, email, created_at):
        self.username = username
        self.email = email
        self.created_at = created_at
    def __repr__(self):
        return f"<User(username='{self.username}', email='{self.email}', created_at='{self.created_at}')>"
class Blueprint(Base):
    __tablename__ = 'blueprints'

    id = Column(Integer, primary_key=True)
    user_id = Column(Integer, ForeignKey('users.id'), nullable=False)
    name = Column(String, unique=True, nullable=False)
    description = Column(String, nullable=True)
    created_at = Column(DateTime, nullable=False)

    posts = relationship('Post', back_populates='blueprint')
    def __init__(self, name, description, created_at, user_id):
        self.name = name
        self.user_id = user_id
        self.description = description
        self.created_at = created_at
    def __repr__(self):
        return f"<Blueprint(name='{self.name}', description='{self.description}', created_at='{self.created_at}', user_id='{self.user_id}')>"

