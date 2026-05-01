from sqlalchemy import Column, Integer, String, DateTime, ForeignKey, Boolean, Text
from sqlalchemy.orm import relationship
import datetime
from .database import Base

class User(Base):
    __tablename__ = "users"
    id = Column(Integer, primary_key=True, index=True)
    email = Column(String, unique=True, index=True, nullable=False)
    password = Column(String, nullable=False)
    role = Column(String, default="doctor")
    status = Column(String, default="online")

class Doctor(Base):
    __tablename__ = "doctors"
    id = Column(Integer, primary_key=True, index=True)
    full_name = Column(String, nullable=False)
    specialization = Column(String, nullable=False)
    phone = Column(String)
    email = Column(String)
    experience = Column(Integer)
    status = Column(String, default="Активен")
    office_number = Column(String, nullable=True)
    is_archived = Column(Boolean, default=False) # Для мягкого удаления

    appointments = relationship("Appointment", back_populates="doctor", cascade="all,delete")
    prescriptions = relationship("Prescription", back_populates="doctor", cascade="all,delete")

class Patient(Base):
    __tablename__ = "patients"
    id = Column(Integer, primary_key=True, index=True)
    full_name = Column(String, nullable=False)
    age = Column(Integer)
    phone = Column(String)
    email = Column(String)
    condition = Column(String)
    priority = Column(String, default="Обычный")
    is_archived = Column(Boolean, default=False)

    appointments = relationship("Appointment", back_populates="patient", cascade="all,delete")
    prescriptions = relationship("Prescription", back_populates="patient", cascade="all,delete")

class Appointment(Base):
    __tablename__ = "appointments"
    id = Column(Integer, primary_key=True, index=True)
    doctor_id = Column(Integer, ForeignKey("doctors.id", ondelete="CASCADE"))
    patient_id = Column(Integer, ForeignKey("patients.id", ondelete="CASCADE"))
    date = Column(DateTime, default=datetime.datetime.utcnow)
    status = Column(String, default="Запланировано")
    is_archived = Column(Boolean, default=False)

    doctor = relationship("Doctor", back_populates="appointments")
    patient = relationship("Patient", back_populates="appointments")

class Medication(Base):
    __tablename__ = "medications"
    id = Column(Integer, primary_key=True, index=True)
    name = Column(String, nullable=False)
    manufacturer = Column(String)
    dosage = Column(String)
    form = Column(String)
    price = Column(Integer)
    stock_quantity = Column(Integer, default=0)
    description = Column(Text)
    is_archived = Column(Boolean, default=False)

class Prescription(Base):
    __tablename__ = "prescriptions"
    id = Column(Integer, primary_key=True, index=True)
    patient_id = Column(Integer, ForeignKey("patients.id", ondelete="CASCADE"), nullable=False)
    doctor_id = Column(Integer, ForeignKey("doctors.id", ondelete="CASCADE"), nullable=False)
    medication_id = Column(Integer, ForeignKey("medications.id", ondelete="SET NULL"), nullable=True)
    issue_date = Column(DateTime, default=datetime.datetime.utcnow)
    validity_days = Column(Integer, default=30)
    dosage_instructions = Column(Text)
    status = Column(String, default="Активен")
    is_archived = Column(Boolean, default=False)

    patient = relationship("Patient", back_populates="prescriptions")
    doctor = relationship("Doctor", back_populates="prescriptions")
    medication = relationship("Medication")