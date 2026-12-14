import psycopg2


def get_connection():

    return psycopg2.connect(
        host="localhost",
        port="5432",
        database="Workflow_Management_Test",
        user="postgres",
        password="123"
    )