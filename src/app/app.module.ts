import { BrowserModule } from '@angular/platform-browser';
import { NgModule } from '@angular/core';
import { IgxExcelModule } from 'igniteui-angular-excel';
import { AppComponent } from './app.component';
import { LoaderComponent } from './loader/loader.component';

@NgModule({
  declarations: [
    AppComponent,
    LoaderComponent
  ],
  imports: [
    BrowserModule,
    IgxExcelModule
  ],
  providers: [],
  bootstrap: [AppComponent]
})
export class AppModule { }
