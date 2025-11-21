package com.example.mobile_handson_assignment.data

import androidx.room.Entity
import androidx.room.PrimaryKey
@Entity(tableName = "flashcards")
data class Flashcard(

    @PrimaryKey(autoGenerate = true)
    val id: Int = 0,

    // The question text for the flashcard.
    val question: String,

    // The answer text for the flashcard.
    val answer: String,

    // The category to which the flashcard belongs.
    val category: String
)
