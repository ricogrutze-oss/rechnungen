plugins {
    id("com.android.application")
    id("org.jetbrains.kotlin.android")
}

val buildNr = (System.getenv("GITHUB_RUN_NUMBER") ?: "1").toInt()

android {
    namespace = "de.rico.belege"
    compileSdk = 35

    defaultConfig {
        applicationId = "de.rico.belege"
        minSdk = 29
        targetSdk = 34
        versionCode = buildNr
        versionName = "1.0.$buildNr"
    }

    // Fester Schlüssel im Repo, damit sich jede neue Version über die alte installieren lässt.
    signingConfigs {
        create("fixed") {
            storeFile = file("../keystore/belege.jks")
            storePassword = "belege-app"
            keyAlias = "belege"
            keyPassword = "belege-app"
        }
    }

    buildTypes {
        getByName("release") {
            isMinifyEnabled = false
            signingConfig = signingConfigs.getByName("fixed")
        }
        getByName("debug") {
            signingConfig = signingConfigs.getByName("fixed")
        }
    }

    compileOptions {
        sourceCompatibility = JavaVersion.VERSION_17
        targetCompatibility = JavaVersion.VERSION_17
    }
    kotlinOptions {
        jvmTarget = "17"
    }
    lint {
        abortOnError = false
        checkReleaseBuilds = false
    }
}

dependencies {
    // Google-Dokumentenscanner (Kantenerkennung, Zuschnitt, Entzerrung – wie in Google Drive)
    implementation("com.google.android.gms:play-services-mlkit-document-scanner:16.0.0")
    // FileProvider für die Update-Installation
    implementation("androidx.core:core:1.13.1")
}
