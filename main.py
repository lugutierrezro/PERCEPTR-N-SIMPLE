from src.perceptron import Perceptron
from src.dataset import training_data

def main():
    model = Perceptron()
    print("Entrenando el Perceptrón...")
    model.train(training_data, epochs=20)
    
    print(f"Pesos finales: {model.weights}")
    print(f"Sesgo (bias) final: {model.bias}")
    
    # Probar predicción para una entrada no vista
    test_input = [9, 1]
    prediction = model.predict(test_input)
    print(f"Predicción para entrada {test_input}: {prediction} (Aprobado: {'Sí' if prediction == 1 else 'No'})")

if __name__ == "__main__":
    main()
