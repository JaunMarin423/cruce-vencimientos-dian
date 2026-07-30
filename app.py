import os
import tempfile
from flask import Flask, render_template, request, send_file, jsonify
from procesador import procesar

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024
app.config['UPLOAD_FOLDER'] = tempfile.mkdtemp()
app.secret_key = os.urandom(24)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/procesar', methods=['POST'])
def procesar_archivos():
    if 'contribuyentes' not in request.files or 'calendario' not in request.files:
        return jsonify({'error': 'Debes subir ambos archivos'}), 400

    archivo_c = request.files['contribuyentes']
    archivo_cal = request.files['calendario']

    if archivo_c.filename == '' or archivo_cal.filename == '':
        return jsonify({'error': 'Selecciona ambos archivos'}), 400

    try:
        ruta_c = os.path.join(app.config['UPLOAD_FOLDER'], 'contribuyentes.xlsx')
        ruta_cal = os.path.join(app.config['UPLOAD_FOLDER'], 'calendario.xlsx')
        ruta_salida = os.path.join(app.config['UPLOAD_FOLDER'], 'resultado.xlsx')

        archivo_c.save(ruta_c)
        archivo_cal.save(ruta_cal)

        resultado = procesar(ruta_c, ruta_cal, ruta_salida)

        return jsonify({
            'success': True,
            'total': resultado['total'],
            'con_fecha': resultado['con_fecha'],
            'sin_fecha': len(resultado['sin_fecha']),
            'descarga': '/descargar'
        })

    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/descargar')
def descargar():
    ruta = os.path.join(app.config['UPLOAD_FOLDER'], 'resultado.xlsx')
    if os.path.exists(ruta):
        return send_file(ruta, as_attachment=True, download_name='Contribuyentes_con_fechas.xlsx')
    return jsonify({'error': 'Archivo no encontrado'}), 404

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
