const int buzzerPin = 8;
const unsigned long beepDuration = 400;
unsigned long beepStarted = 0;
bool beeping = false;

void setup() {
  pinMode(buzzerPin, OUTPUT);
  Serial.begin(9600);
}

void stopBuzzer() {
  noTone(buzzerPin);
  digitalWrite(buzzerPin, LOW);
  beeping = false;
}

void loop() {
  while (Serial.available() > 0) {
    const int command = Serial.read();
    if (command == '1') {
      tone(buzzerPin, 1200);
      beepStarted = millis();
      beeping = true;
    }
    if (command == '0') stopBuzzer();
  }

  if (beeping && millis() - beepStarted >= beepDuration) stopBuzzer();
}
