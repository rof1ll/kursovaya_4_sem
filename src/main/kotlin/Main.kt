import java.io.File
import java.util.Locale

enum class VehicleType(val title: String) {
    LIGHT_TOW_TRUCK("Легкий эвакуатор"),
    PLATFORM("Эвакуатор-платформа"),
    MANIPULATOR("Эвакуатор-манипулятор"),
    HEAVY_DUTY("Тяжелый эвакуатор")
}

enum class VehicleStatus(val title: String) {
    AVAILABLE("Свободна"),
    BUSY("Занята"),
    MAINTENANCE("На обслуживании")
}

data class EvacuationVehicle(
    val id: Int,
    var plateNumber: String,
    var model: String,
    var type: VehicleType,
    var capacityTons: Double,
    var status: VehicleStatus,
    var baseLocation: String
)

data class Tariff(
    val id: Int,
    var name: String,
    var vehicleType: VehicleType,
    var basePrice: Double,
    var pricePerKm: Double,
    var loadingPrice: Double,
    var active: Boolean
) {
    fun calculate(distanceKm: Double): Double = basePrice + pricePerKm * distanceKm + loadingPrice
}

object Csv {
    fun parseLine(line: String): List<String> {
        val result = mutableListOf<String>()
        val current = StringBuilder()
        var inQuotes = false
        var i = 0
        while (i < line.length) {
            val ch = line[i]
            when {
                ch == '"' && inQuotes && i + 1 < line.length && line[i + 1] == '"' -> {
                    current.append('"')
                    i++
                }
                ch == '"' -> inQuotes = !inQuotes
                ch == ',' && !inQuotes -> {
                    result.add(current.toString())
                    current.clear()
                }
                else -> current.append(ch)
            }
            i++
        }
        result.add(current.toString())
        return result
    }

    fun line(values: List<Any>): String = values.joinToString(",") { escape(it.toString()) }

    private fun escape(value: String): String {
        val mustQuote = value.any { it == ',' || it == '"' || it == '\n' || it == '\r' }
        val escaped = value.replace("\"", "\"\"")
        return if (mustQuote) "\"$escaped\"" else escaped
    }
}

class VehicleRepository(private val file: File) {
    val items: MutableList<EvacuationVehicle> = mutableListOf()

    fun load() {
        items.clear()
        if (!file.exists()) {
            println("Файл техники ${file.path} не найден. Создан пустой список.")
            return
        }
        file.readLines(Charsets.UTF_8).drop(1).filter { it.isNotBlank() }.forEachIndexed { index, line ->
            try {
                val p = Csv.parseLine(line)
                items += EvacuationVehicle(
                    id = p[0].toInt(),
                    plateNumber = p[1],
                    model = p[2],
                    type = VehicleType.valueOf(p[3]),
                    capacityTons = p[4].toDouble(),
                    status = VehicleStatus.valueOf(p[5]),
                    baseLocation = p[6]
                )
            } catch (ex: Exception) {
                println("Строка техники ${index + 2} пропущена: ${ex.message}")
            }
        }
    }

    fun save() {
        file.parentFile?.mkdirs()
        val rows = mutableListOf("id,plateNumber,model,type,capacityTons,status,baseLocation")
        rows += items.map {
            Csv.line(listOf(it.id, it.plateNumber, it.model, it.type.name, it.capacityTons, it.status.name, it.baseLocation))
        }
        file.writeText(rows.joinToString(System.lineSeparator()), Charsets.UTF_8)
    }

    fun nextId(): Int = (items.maxOfOrNull { it.id } ?: 0) + 1
}

class TariffRepository(private val file: File) {
    val items: MutableList<Tariff> = mutableListOf()

    fun load() {
        items.clear()
        if (!file.exists()) {
            println("Файл тарифов ${file.path} не найден. Создан пустой список.")
            return
        }
        file.readLines(Charsets.UTF_8).drop(1).filter { it.isNotBlank() }.forEachIndexed { index, line ->
            try {
                val p = Csv.parseLine(line)
                items += Tariff(
                    id = p[0].toInt(),
                    name = p[1],
                    vehicleType = VehicleType.valueOf(p[2]),
                    basePrice = p[3].toDouble(),
                    pricePerKm = p[4].toDouble(),
                    loadingPrice = p[5].toDouble(),
                    active = p[6].toBooleanStrict()
                )
            } catch (ex: Exception) {
                println("Строка тарифа ${index + 2} пропущена: ${ex.message}")
            }
        }
    }

    fun save() {
        file.parentFile?.mkdirs()
        val rows = mutableListOf("id,name,vehicleType,basePrice,pricePerKm,loadingPrice,active")
        rows += items.map {
            Csv.line(listOf(it.id, it.name, it.vehicleType.name, it.basePrice, it.pricePerKm, it.loadingPrice, it.active))
        }
        file.writeText(rows.joinToString(System.lineSeparator()), Charsets.UTF_8)
    }

    fun nextId(): Int = (items.maxOfOrNull { it.id } ?: 0) + 1
}

object Input {
    fun text(prompt: String, allowBlank: Boolean = false): String {
        while (true) {
            print(prompt)
            val value = readlnOrNull()?.trim().orEmpty()
            if (allowBlank || value.isNotBlank()) return value
            println("Значение не может быть пустым.")
        }
    }

    fun int(prompt: String): Int {
        while (true) {
            val value = text(prompt)
            val parsed = value.toIntOrNull()
            if (parsed != null) return parsed
            println("Введите целое число.")
        }
    }

    fun double(prompt: String, min: Double = 0.0): Double {
        while (true) {
            val value = text(prompt).replace(',', '.')
            val parsed = value.toDoubleOrNull()
            if (parsed != null && parsed >= min) return parsed
            println("Введите число не меньше $min.")
        }
    }

    fun bool(prompt: String): Boolean {
        while (true) {
            when (text("$prompt (да/нет): ").lowercase(Locale.getDefault())) {
                "да", "д", "yes", "y", "true", "1" -> return true
                "нет", "н", "no", "n", "false", "0" -> return false
                else -> println("Введите да или нет.")
            }
        }
    }

    fun vehicleType(prompt: String): VehicleType {
        while (true) {
            println(prompt)
            VehicleType.entries.forEachIndexed { index, type -> println("${index + 1}. ${type.title} (${type.name})") }
            val index = int("Выберите тип: ") - 1
            if (index in VehicleType.entries.indices) return VehicleType.entries[index]
            println("Некорректный номер типа.")
        }
    }

    fun status(prompt: String): VehicleStatus {
        while (true) {
            println(prompt)
            VehicleStatus.entries.forEachIndexed { index, status -> println("${index + 1}. ${status.title} (${status.name})") }
            val index = int("Выберите статус: ") - 1
            if (index in VehicleStatus.entries.indices) return VehicleStatus.entries[index]
            println("Некорректный номер статуса.")
        }
    }
}

class EvacuationApp(
    private val vehicles: VehicleRepository,
    private val tariffs: TariffRepository
) {
    fun run() {
        vehicles.load()
        tariffs.load()
        println("Система учета эвакуационной техники запущена.")
        while (true) {
            printMainMenu()
            when (Input.text("Выберите пункт: ")) {
                "1" -> vehicleMenu()
                "2" -> tariffMenu()
                "3" -> calculateCost()
                "4" -> showStatistics()
                "5" -> saveAll()
                "0" -> {
                    saveAll()
                    println("Работа завершена.")
                    return
                }
                else -> println("Некорректный пункт меню.")
            }
        }
    }

    private fun printMainMenu() {
        println()
        println("Главное меню")
        println("1. Учет эвакуационной техники")
        println("2. Учет тарифов")
        println("3. Расчет стоимости эвакуации")
        println("4. Статистика")
        println("5. Сохранить данные")
        println("0. Выход")
    }

    private fun vehicleMenu() {
        while (true) {
            println()
            println("Техника")
            println("1. Показать всю технику")
            println("2. Добавить технику")
            println("3. Редактировать технику")
            println("4. Удалить технику")
            println("5. Поиск техники")
            println("6. Сортировка техники")
            println("0. Назад")
            when (Input.text("Выберите пункт: ")) {
                "1" -> printVehicles(vehicles.items)
                "2" -> addVehicle()
                "3" -> editVehicle()
                "4" -> deleteVehicle()
                "5" -> searchVehicles()
                "6" -> sortVehicles()
                "0" -> return
                else -> println("Некорректный пункт меню.")
            }
        }
    }

    private fun tariffMenu() {
        while (true) {
            println()
            println("Тарифы")
            println("1. Показать все тарифы")
            println("2. Добавить тариф")
            println("3. Редактировать тариф")
            println("4. Удалить тариф")
            println("5. Поиск тарифов")
            println("6. Сортировка тарифов")
            println("0. Назад")
            when (Input.text("Выберите пункт: ")) {
                "1" -> printTariffs(tariffs.items)
                "2" -> addTariff()
                "3" -> editTariff()
                "4" -> deleteTariff()
                "5" -> searchTariffs()
                "6" -> sortTariffs()
                "0" -> return
                else -> println("Некорректный пункт меню.")
            }
        }
    }

    private fun addVehicle() {
        val vehicle = EvacuationVehicle(
            id = vehicles.nextId(),
            plateNumber = Input.text("Госномер: "),
            model = Input.text("Модель: "),
            type = Input.vehicleType("Тип техники"),
            capacityTons = Input.double("Грузоподъемность, т: ", min = 0.1),
            status = Input.status("Статус"),
            baseLocation = Input.text("База размещения: ")
        )
        vehicles.items += vehicle
        println("Техника добавлена с id=${vehicle.id}.")
    }

    private fun editVehicle() {
        val vehicle = findVehicleById() ?: return
        println("Нажмите Enter, чтобы оставить текущее значение.")
        val plate = Input.text("Госномер [${vehicle.plateNumber}]: ", allowBlank = true)
        if (plate.isNotBlank()) vehicle.plateNumber = plate
        val model = Input.text("Модель [${vehicle.model}]: ", allowBlank = true)
        if (model.isNotBlank()) vehicle.model = model
        if (Input.bool("Изменить тип техники?")) vehicle.type = Input.vehicleType("Новый тип")
        val capacity = Input.text("Грузоподъемность [${vehicle.capacityTons}]: ", allowBlank = true)
        if (capacity.isNotBlank()) vehicle.capacityTons = capacity.replace(',', '.').toDoubleOrNull() ?: vehicle.capacityTons
        if (Input.bool("Изменить статус?")) vehicle.status = Input.status("Новый статус")
        val base = Input.text("База [${vehicle.baseLocation}]: ", allowBlank = true)
        if (base.isNotBlank()) vehicle.baseLocation = base
        println("Данные техники обновлены.")
    }

    private fun deleteVehicle() {
        val vehicle = findVehicleById() ?: return
        if (Input.bool("Удалить технику ${vehicle.plateNumber}?")) {
            vehicles.items.remove(vehicle)
            println("Техника удалена.")
        } else {
            println("Удаление отменено.")
        }
    }

    private fun searchVehicles() {
        println("1. По госномеру")
        println("2. По типу")
        println("3. По статусу")
        val result = when (Input.text("Выберите критерий: ")) {
            "1" -> {
                val query = Input.text("Введите часть госномера: ").lowercase(Locale.getDefault())
                vehicles.items.filter { it.plateNumber.lowercase(Locale.getDefault()).contains(query) }
            }
            "2" -> {
                val type = Input.vehicleType("Тип техники")
                vehicles.items.filter { it.type == type }
            }
            "3" -> {
                val status = Input.status("Статус")
                vehicles.items.filter { it.status == status }
            }
            else -> {
                println("Некорректный критерий.")
                emptyList()
            }
        }
        printVehicles(result)
    }

    private fun sortVehicles() {
        println("1. По модели")
        println("2. По возрастанию грузоподъемности")
        println("3. По убыванию грузоподъемности")
        val result = when (Input.text("Выберите сортировку: ")) {
            "1" -> vehicles.items.sortedBy { it.model.lowercase(Locale.getDefault()) }
            "2" -> vehicles.items.sortedBy { it.capacityTons }
            "3" -> vehicles.items.sortedByDescending { it.capacityTons }
            else -> {
                println("Некорректная сортировка.")
                emptyList()
            }
        }
        printVehicles(result)
    }

    private fun addTariff() {
        val tariff = Tariff(
            id = tariffs.nextId(),
            name = Input.text("Название тарифа: "),
            vehicleType = Input.vehicleType("Тип техники для тарифа"),
            basePrice = Input.double("Базовая стоимость: "),
            pricePerKm = Input.double("Цена за км: "),
            loadingPrice = Input.double("Стоимость погрузки: "),
            active = Input.bool("Тариф активен?")
        )
        tariffs.items += tariff
        println("Тариф добавлен с id=${tariff.id}.")
    }

    private fun editTariff() {
        val tariff = findTariffById() ?: return
        println("Нажмите Enter, чтобы оставить текущее значение.")
        val name = Input.text("Название [${tariff.name}]: ", allowBlank = true)
        if (name.isNotBlank()) tariff.name = name
        if (Input.bool("Изменить тип техники?")) tariff.vehicleType = Input.vehicleType("Новый тип")
        val basePrice = Input.text("Базовая стоимость [${tariff.basePrice}]: ", allowBlank = true)
        if (basePrice.isNotBlank()) tariff.basePrice = basePrice.replace(',', '.').toDoubleOrNull() ?: tariff.basePrice
        val pricePerKm = Input.text("Цена за км [${tariff.pricePerKm}]: ", allowBlank = true)
        if (pricePerKm.isNotBlank()) tariff.pricePerKm = pricePerKm.replace(',', '.').toDoubleOrNull() ?: tariff.pricePerKm
        val loadingPrice = Input.text("Стоимость погрузки [${tariff.loadingPrice}]: ", allowBlank = true)
        if (loadingPrice.isNotBlank()) tariff.loadingPrice = loadingPrice.replace(',', '.').toDoubleOrNull() ?: tariff.loadingPrice
        if (Input.bool("Изменить активность?")) tariff.active = Input.bool("Тариф активен?")
        println("Данные тарифа обновлены.")
    }

    private fun deleteTariff() {
        val tariff = findTariffById() ?: return
        if (Input.bool("Удалить тариф ${tariff.name}?")) {
            tariffs.items.remove(tariff)
            println("Тариф удален.")
        } else {
            println("Удаление отменено.")
        }
    }

    private fun searchTariffs() {
        println("1. По типу техники")
        println("2. По активности")
        val result = when (Input.text("Выберите критерий: ")) {
            "1" -> {
                val type = Input.vehicleType("Тип техники")
                tariffs.items.filter { it.vehicleType == type }
            }
            "2" -> {
                val active = Input.bool("Искать активные тарифы?")
                tariffs.items.filter { it.active == active }
            }
            else -> {
                println("Некорректный критерий.")
                emptyList()
            }
        }
        printTariffs(result)
    }

    private fun sortTariffs() {
        println("1. По базовой стоимости")
        println("2. По цене за км")
        val result = when (Input.text("Выберите сортировку: ")) {
            "1" -> tariffs.items.sortedBy { it.basePrice }
            "2" -> tariffs.items.sortedBy { it.pricePerKm }
            else -> {
                println("Некорректная сортировка.")
                emptyList()
            }
        }
        printTariffs(result)
    }

    private fun calculateCost() {
        printTariffs(tariffs.items.filter { it.active })
        val id = Input.int("Введите id тарифа: ")
        val tariff = tariffs.items.find { it.id == id && it.active }
        if (tariff == null) {
            println("Активный тариф с id=$id не найден.")
            return
        }
        val distance = Input.double("Расстояние перевозки, км: ")
        println("Стоимость эвакуации: %.2f руб.".format(Locale.US, tariff.calculate(distance)))
    }

    private fun showStatistics() {
        println()
        println("Статистика")
        println("Всего единиц техники: ${vehicles.items.size}")
        println("Свободной техники: ${vehicles.items.count { it.status == VehicleStatus.AVAILABLE }}")
        println("Техники на обслуживании: ${vehicles.items.count { it.status == VehicleStatus.MAINTENANCE }}")
        val averageCapacity = vehicles.items.map { it.capacityTons }.averageOrZero()
        println("Средняя грузоподъемность: %.2f т".format(Locale.US, averageCapacity))
        val maxCapacityVehicle = vehicles.items.maxByOrNull { it.capacityTons }
        println("Максимальная грузоподъемность: ${maxCapacityVehicle?.capacityTons ?: 0.0} т")
        println("Всего тарифов: ${tariffs.items.size}")
        println("Активных тарифов: ${tariffs.items.count { it.active }}")
        println("Средняя цена за км: %.2f руб.".format(Locale.US, tariffs.items.map { it.pricePerKm }.averageOrZero()))
    }

    private fun saveAll() {
        vehicles.save()
        tariffs.save()
        println("Данные сохранены.")
    }

    private fun findVehicleById(): EvacuationVehicle? {
        val id = Input.int("Введите id техники: ")
        val vehicle = vehicles.items.find { it.id == id }
        if (vehicle == null) println("Техника с id=$id не найдена.")
        return vehicle
    }

    private fun findTariffById(): Tariff? {
        val id = Input.int("Введите id тарифа: ")
        val tariff = tariffs.items.find { it.id == id }
        if (tariff == null) println("Тариф с id=$id не найден.")
        return tariff
    }

    private fun printVehicles(list: List<EvacuationVehicle>) {
        if (list.isEmpty()) {
            println("Список техники пуст.")
            return
        }
        println("%-4s %-10s %-20s %-22s %-8s %-18s %-18s".format("ID", "Госномер", "Модель", "Тип", "Тонн", "Статус", "База"))
        list.forEach {
            println(
                "%-4d %-10s %-20s %-22s %-8.1f %-18s %-18s".format(
                    it.id,
                    it.plateNumber,
                    it.model.take(20),
                    it.type.title.take(22),
                    it.capacityTons,
                    it.status.title,
                    it.baseLocation.take(18)
                )
            )
        }
    }

    private fun printTariffs(list: List<Tariff>) {
        if (list.isEmpty()) {
            println("Список тарифов пуст.")
            return
        }
        println("%-4s %-28s %-22s %-10s %-10s %-10s %-8s".format("ID", "Название", "Тип техники", "База", "Руб/км", "Погрузка", "Активен"))
        list.forEach {
            println(
                "%-4d %-28s %-22s %-10.2f %-10.2f %-10.2f %-8s".format(
                    it.id,
                    it.name.take(28),
                    it.vehicleType.title.take(22),
                    it.basePrice,
                    it.pricePerKm,
                    it.loadingPrice,
                    if (it.active) "да" else "нет"
                )
            )
        }
    }
}

private fun List<Double>.averageOrZero(): Double = if (isEmpty()) 0.0 else average()

fun main() {
    val vehiclesFile = File("data/vehicles.csv")
    val tariffsFile = File("data/tariffs.csv")
    EvacuationApp(
        vehicles = VehicleRepository(vehiclesFile),
        tariffs = TariffRepository(tariffsFile)
    ).run()
}

