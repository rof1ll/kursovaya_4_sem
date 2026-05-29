plugins {
    kotlin("jvm") version "2.1.21"
    application
}

group = "coursework"
version = "1.0"

kotlin {
    jvmToolchain(17)
}

application {
    mainClass.set("MainKt")
}

