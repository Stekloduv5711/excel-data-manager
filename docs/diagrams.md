@startuml
left to right direction
actor "Пользователь" as u
rectangle "Excel Data Manager" {
  usecase "Загрузить Excel" as UC1
  usecase "Слияние файлов" as UC2
  usecase "Разрешить конфликты" as UC3
  usecase "Редактировать таблицу" as UC4
  usecase "Поиск дублей" as UC5
  usecase "Просмотр истории" as UC6
  usecase "Отмена действия" as UC7
}
u --> UC1
u --> UC2
UC2 .> UC3 : extends
u --> UC4
u --> UC5
u --> UC6
u --> UC7
@enduml