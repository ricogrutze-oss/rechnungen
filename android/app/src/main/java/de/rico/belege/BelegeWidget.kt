package de.rico.belege

import android.app.PendingIntent
import android.appwidget.AppWidgetManager
import android.appwidget.AppWidgetProvider
import android.content.ComponentName
import android.content.Context
import android.content.Intent
import android.widget.RemoteViews
import org.json.JSONObject

/** Startbildschirm-Widget: Ausgaben des Monats + Schnellzugriff Scannen/Suchen. Daten liefert die App. */
class BelegeWidget : AppWidgetProvider() {

    override fun onUpdate(context: Context, manager: AppWidgetManager, ids: IntArray) {
        ids.forEach { zeichnen(context, manager, it) }
    }

    companion object {
        const val ACTION_SCAN = "de.rico.belege.SCAN"
        const val ACTION_SUCHE = "de.rico.belege.SUCHE"
        private const val PREFS = "widget"

        fun speichern(context: Context, json: String) {
            context.getSharedPreferences(PREFS, Context.MODE_PRIVATE).edit().putString("daten", json).apply()
            val m = AppWidgetManager.getInstance(context)
            m.getAppWidgetIds(ComponentName(context, BelegeWidget::class.java)).forEach { zeichnen(context, m, it) }
        }

        private fun oeffnen(context: Context, action: String?, code: Int): PendingIntent {
            val i = Intent(context, MainActivity::class.java).apply {
                if (action != null) this.action = action
                flags = Intent.FLAG_ACTIVITY_NEW_TASK or Intent.FLAG_ACTIVITY_SINGLE_TOP
            }
            return PendingIntent.getActivity(context, code, i, PendingIntent.FLAG_UPDATE_CURRENT or PendingIntent.FLAG_IMMUTABLE)
        }

        fun zeichnen(context: Context, manager: AppWidgetManager, id: Int) {
            val v = RemoteViews(context.packageName, R.layout.widget_belege)
            val raw = context.getSharedPreferences(PREFS, Context.MODE_PRIVATE).getString("daten", null)
            if (raw != null) {
                try {
                    val j = JSONObject(raw)
                    v.setTextViewText(R.id.w_titel, j.optString("titel", "Belege"))
                    v.setTextViewText(R.id.w_summe, j.optString("summe", "– €"))
                    v.setTextViewText(R.id.w_zeile, j.optString("zeile", ""))
                } catch (e: Exception) { }
            }
            v.setOnClickPendingIntent(R.id.w_open, oeffnen(context, null, 1))
            v.setOnClickPendingIntent(R.id.w_scan, oeffnen(context, ACTION_SCAN, 2))
            v.setOnClickPendingIntent(R.id.w_suche, oeffnen(context, ACTION_SUCHE, 3))
            manager.updateAppWidget(id, v)
        }
    }
}
