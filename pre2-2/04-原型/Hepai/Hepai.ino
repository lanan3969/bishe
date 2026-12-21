// Hepai. Arduino Uno R3. 115200 baud. Default: built-in LED only.
// D9 is ONLY a logic signal for a suitable external driver. Never wire a motor to GPIO.
const bool USE_DRIVER = false;
const byte DRIVER_PIN = 9;
unsigned long began, demoStart;
bool active=false, demo=false;
byte stepNo=0;
const unsigned int whenMs[6]={0,160,550,710,1440,2540};
void output(bool on){
  active=on;
  if(on) began=millis();
  digitalWrite(LED_BUILTIN, on ? HIGH : LOW);
  if(USE_DRIVER) digitalWrite(DRIVER_PIN,on ? HIGH : LOW);
}
void setup(){
  pinMode(LED_BUILTIN,OUTPUT);
  if(USE_DRIVER) pinMode(DRIVER_PIN,OUTPUT);
  output(false);
  Serial.begin(115200);
}
void loop(){
  while(Serial.available()){
    char ch=Serial.read();
    if(ch=='0'||ch=='1'||ch=='2'||ch=='d'){
      demo=false;
      if(ch=='d'){output(false);demo=true;demoStart=millis();stepNo=0;}
      else output(ch!='0');
    }
  }
  if(demo && stepNo<6 && millis()-demoStart>=whenMs[stepNo]){
    output(stepNo%2==0);stepNo++;
    if(stepNo==6) demo=false;
  }
  if(active && millis()-began>=2100UL) output(false);
}
